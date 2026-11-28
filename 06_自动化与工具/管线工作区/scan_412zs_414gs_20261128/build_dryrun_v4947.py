# -*- coding: utf-8 -*-
"""v4.9.47 dry-run 构建器：412 正式公告对齐富化 + 414 公示新增行（只读底表，绝不写库）。

产出 audit-output/v4947_dryrun_412zs_414gs.json：
  meta          工作簿 sha / 输入源 sha / 计划摘要
  new_rows[]    414 公示新增行（45 列按名映射；销量/工况/购置税等列按口径留空）
  enrich[]      412 既有行只补空格（购置税36批·正式：续航/容量 + 是否减免购置税=是）
  ledger[]      变更记录追加行
  qc_issues[]   质量守卫拦截与待核留痕
  cross_batch[] 车船税93批 跨批条目（不入 414，登记待 413 正式公告）

数值守卫（底表实证口径）：干净数字 → 数值；a/b 纯数多值 → 原样 '/' 文本；
含 ± 或括号标注（工况标注除外）→ 拒写留痕（底表 0 个 ± 格，先例一致）。
"""
import hashlib
import json
import re
import sys
from datetime import datetime
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
WB = HERE.parent / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
OUT_DIR = HERE.parent / "audit-output"

SHEET_MAIN = "NEV公告参数汇总"
SRC_414 = "414批公示（工信部公示详情页＋车船税目录第九十三批拟发布清单）"
PUR_LABEL = "购置税目录第三十六批（412公告附件3·正式）"
BATCH_NEW = 414

MUST_EMPTY = ("是否减免购置税", "细分市场", "电池能量密度(Wh/kg)", "百公里电耗(kWh/100km)",
              "测试循环", "CLTC续航(km)", "WLTC续航(km)", "续航工况证据",
              "月销量(辆)", "销量数据月份", "销量更新日期", "车系ID")
NEV_STATUS = "未匹配-命名待锚定"

SUPPLIER_KW = ("公司", "能源", "动力", "电池", "时代", "科技", "集团", "锂业", "新能")
COMPANY_RE = re.compile(r"[^\s,，;；.。:：/／]+?(?:公司|厂)")
SEG_LABEL = "储能装置生产企业"
SEG_END_RE = re.compile(r"[。;；]|[,，.](?=\s*(?!(?:总成|单体)\s*[:：])[^,，;；。.:：]{0,14}[:：])")
ITEM_SPLIT_RE = re.compile(r"[/／,，、;；]+")
ITEM_MARK_PREFIX_RE = re.compile(r"^(总成|单体)\s*[:：]\s*")
ITEM_MARK_SUFFIX_RE = re.compile(r"\s*[（(]\s*(总成|单体)\s*[)）]\s*$")
COND_RE = re.compile(r"[（(]\s*(?:CLTC|WLTC|NEDC|WLTP)\s*[)）]")
NUM_MULTI_RE = re.compile(r"^\s*-?\d+(?:\.\d+)?\s*(?:[/]\s*-?\d+(?:\.\d+)?\s*)+$")
NUM_PART_RE = re.compile(r"-?\d+(?:\.\d+)?")

QC = []
CROSS_BATCH = []


def log(*a):
    print(" ".join(str(x) for x in a))


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def clean_str(v):
    if v is None:
        return None
    s = str(v).strip()
    return s or None


def norm_model(m):
    return re.sub(r"\s+", "", str(m or "")).upper()


def norm_val(v):
    """工况标注剥离 + 纯数字转数值。返回 (值, 是否剥离)。"""
    if v is None or isinstance(v, (int, float, bool)):
        return v, False
    s = str(v)
    s2 = COND_RE.sub("", s).strip()
    stripped = s2 != s.strip()
    if not s2:
        return None, stripped
    if re.fullmatch(r"-?\d+", s2):
        return int(s2), stripped
    if re.fullmatch(r"-?\d+\.\d+", s2):
        return float(s2), stripped
    return s2, stripped


def guarded_num(v, model, field, qc_type="数值格式拒写"):
    """干净数字 / a-b 纯数多值 → 数值或 '/' 文本；其余 → 拒写留痕。"""
    if v is None:
        return None
    nv, stripped = norm_val(v)
    if stripped:
        QC.append({"批次": None, "产品型号": model, "字段": field, "原始值": v,
                   "问题": f"工况标注已剥离 → {nv!r}"})
    s = nv
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return s
    txt = str(s).strip()
    if not txt or txt in ("-", "—"):
        return None
    if NUM_MULTI_RE.match(txt):
        return "/".join(NUM_PART_RE.findall(txt))
    if re.fullmatch(r"-?\d+", txt):
        return int(txt)
    if re.fullmatch(r"-?\d+\.\d+", txt):
        return float(txt)
    QC.append({"批次": None, "产品型号": model, "字段": field, "原始值": v,
               "问题": f"{qc_type}（含 ±/括号标注等非主流格式，底表 0 先例），拒写留痕"})
    return None


def guard_supplier(v):
    s = clean_str(v)
    if s is None:
        return None, None
    if len(s) < 3 or not any(k in s for k in SUPPLIER_KW):
        return None, s
    return s, None


# 供应商段内噪声标记（414 公示详情页实测）：首个命中即硬切段
SUPPLIER_NOISE = (
    "该车型可选装", "该车型", "该车配备", "该车可选装", "选装", "允许外接充电", "允许外接",
    "VIN", "EDR", "防抱死", "ABS", "驱动电机额定", "驱动电机峰值", "前轴搭载", "后轴搭载",
    "电机额定功率", "电机峰值功率", "发动机净功率", "准拖挂车", "电池冷却", "储能装置种类",
    "储能装置的种类", "驱动电机", "发动机", "电机控制器",
)


def cut_supplier_seg(seg: str):
    """在首个噪声标记或「.数字/.中文标签」处硬切供应商段。"""
    cut = len(seg)
    for marker in SUPPLIER_NOISE:
        i = seg.find(marker)
        if 0 < i < cut:
            cut = i
    m = re.search(r"[.。]\s*\d", seg)
    if m and 0 < m.start() < cut:
        cut = m.start()
    return seg[:cut].strip()


def is_company_like(s: str) -> bool:
    """供应商名硬校验：无噪声字符、以 公司/厂 结尾、长度合理。"""
    if not s or len(s) < 6 or len(s) > 40:
        return False
    if re.search(r"[.。;；,，]|型号|选装|功率|装置|记录|系统生产|生产厂家|额定|峰值|EDR|ABS|ETC|kW", s):
        return False
    return bool(s.endswith(("有限公司", "有限责任公司", "股份公司", "公司", "厂")))


def parse_battery_suppliers(raw):
    """三种原文形态（414 实测）：
      A 组合式「储能装置单体/总成生产企业:名1,名2.」→ 无标记 → nomark（默认电芯，QC 留痕）
      B 简单式「储能装置生产企业:名1(单体),名2(总成)」→ 按标记归位
      C 分离式「单体生产企业:名1,名2;总成生产企业:名3;」→ 两段分别归位
    硬断言：解析出的企业名必须是所截段落的子串。"""
    if not raw:
        return [], [], [], None, None

    def items_from(seg, force=None):
        """force=None：无标记 → nomark；force='cell'/'pack'：无标记 → 对应桶（标记仍优先）。"""
        cell, pack, nomark = [], [], []
        for item in ITEM_SPLIT_RE.split(seg):
            it = item.strip()
            if not it:
                continue
            marker = None
            mp = ITEM_MARK_PREFIX_RE.match(it)
            if mp:
                marker = mp.group(1)
                it = it[mp.end():].strip()
            ms = ITEM_MARK_SUFFIX_RE.search(it)
            if ms:
                marker = marker or ms.group(1)
                it = it[:ms.start()].strip()
            if not it:
                continue
            if it not in seg:
                return None, None, None, f"解析出的企业名「{it}」不在原文段落内（疑似吃字/错位）"
            if marker == "单体":
                bucket = cell
            elif marker == "总成":
                bucket = pack
            else:
                bucket = {"cell": cell, "pack": pack}.get(force, nomark)
            if it not in bucket:
                bucket.append(it)
        return cell, pack, nomark, None

    # D 斜杠合并表头「储能装置的种类/单体生产企业/总成生产企业:值1/值2/值3」
    #   值按表头位置对齐：含 种类 时 v1=类型、v2=单体、v3=总成；两值则 v1=单体、v2=总成
    di = raw.find("单体生产企业/总成生产企业")
    if di >= 0:
        seg_start = max(raw.rfind(",", 0, di), raw.rfind("，", 0, di),
                        raw.rfind("。", 0, di), raw.rfind(".", 0, di))
        head = raw[seg_start + 1:di + len("单体生产企业/总成生产企业")]
        rest_d = raw[di + len("单体生产企业/总成生产企业"):]
        m = re.match(r"\s*[:：为]\s*", rest_d)
        if not m:
            return [], [], [], None, "「单体生产企业/总成生产企业」后缺冒号/为"
        rest_d = rest_d[m.end():]
        em = SEG_END_RE.search(rest_d)
        seg = cut_supplier_seg((rest_d[:em.start()] if em else rest_d).strip())
        vals = [x.strip() for x in seg.split("/")]
        if "种类" in head and len(vals) >= 3:
            cell_names, pack_names = [vals[1]], [vals[2]]
            seg_show = "/".join(vals[:3])
        elif len(vals) >= 2:
            cell_names, pack_names = [vals[0]], [vals[1]]
            seg_show = "/".join(vals[:2])
        else:
            return [], [], [], seg, f"斜杠合并表头值不足：{seg!r}"
        for v in cell_names + pack_names:
            if v and v not in seg:
                return [], [], [], seg, f"解析出的企业名「{v}」不在原文段落内（疑似吃字/错位）"
        return [v for v in cell_names if v], [v for v in pack_names if v], [], seg_show, None

    # C 分离式（优先：标签更具体；分隔符支持「:」「：」「为」）
    mi = raw.find("单体生产企业")
    zi = raw.find("总成生产企业")
    if mi >= 0:
        rest_c = raw[mi + len("单体生产企业"):]
        m = re.match(r"\s*[:：为]\s*", rest_c)
        if not m:
            return [], [], [], None, "「单体生产企业」后缺冒号/为"
        rest_c = rest_c[m.end():]
        zi_rel = rest_c.find("总成生产企业")
        seg_cell = rest_c[:zi_rel] if zi_rel >= 0 else rest_c
        em = SEG_END_RE.search(seg_cell)
        seg_cell = (seg_cell[:em.start()] if em else seg_cell).strip()
        seg_cell = cut_supplier_seg(seg_cell)
        rest_z = rest_c[zi_rel + len("总成生产企业"):] if zi_rel >= 0 else None
        seg_pack = ""
        if rest_z is not None:
            m2 = re.match(r"\s*[:：为]\s*", rest_z)
            rest_z2 = rest_z[m2.end():] if m2 else rest_z
            em2 = SEG_END_RE.search(rest_z2)
            seg_pack = (rest_z2[:em2.start()] if em2 else rest_z2).strip()
        seg_pack = cut_supplier_seg(seg_pack) if seg_pack else seg_pack
        c1, p1, n1, err = items_from(seg_cell, force="cell")
        if err:
            return [], [], [], seg_cell, err
        c2, p2, n2, err2 = items_from(seg_pack, force="pack") if seg_pack else ([], [], [], None)
        if err2:
            return [], [], [], seg_pack, err2
        return c1 + c2, p1 + p2, n1 + n2, seg_cell + (";" + seg_pack if seg_pack else ""), None

    # A 组合式
    ai = raw.find("储能装置单体/总成生产企业")
    if ai >= 0:
        rest_a = raw[ai + len("储能装置单体/总成生产企业"):]
        m = re.match(r"\s*[:：为]\s*", rest_a)
        if not m:
            return [], [], [], None, "「储能装置单体/总成生产企业」后缺冒号"
        rest_a = rest_a[m.end():]
        em = SEG_END_RE.search(rest_a)
        seg = cut_supplier_seg((rest_a[:em.start()] if em else rest_a).strip())
        c, p, n, err = items_from(seg)
        if err:
            return [], [], [], seg, err
        return c, p, n, seg, None

    # B 简单式
    i = raw.find(SEG_LABEL)
    if i < 0:
        return [], [], [], None, None
    j = i + len(SEG_LABEL)
    m = re.match(r"\s*[:：为]\s*", raw[j:])
    if not m:
        return [], [], [], None, f"「{SEG_LABEL}」后缺冒号/为"
    rest = raw[j + m.end():]
    em = SEG_END_RE.search(rest)
    seg = cut_supplier_seg((rest[:em.start()] if em else rest).strip())
    c, p, n, err = items_from(seg)
    if err:
        return [], [], [], seg, err
    return c, p, n, seg, None


def clean_bat_type(v):
    s = clean_str(v)
    if s is None:
        return None, None
    parts = re.split(r"[.。]\s*(?=储能装置)", s, maxsplit=1)
    if len(parts) > 1:
        return parts[0].strip(), parts[1].strip()
    return s, None


def comp_join(mc, key):
    if not isinstance(mc, list):
        return None
    vals = []
    for it in mc:
        if isinstance(it, dict):
            v = clean_str(it.get(key))
            if v and v != "-":
                vals.append(v)
    return "/".join(vals) if vals else None


def comp_one(mc, key):
    if not isinstance(mc, list) or not mc:
        return None
    v = clean_str(mc[0].get(key)) if isinstance(mc[0], dict) else None
    return None if (v is None or v == "-") else v


def power_type(fuel):
    s = fuel or ""
    if "纯电动" in s and "混合" not in s:
        return "BEV"
    if "混合动力" in s:
        return "PHEV"
    return None


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    wb_sha = sha256(WB)
    wb = openpyxl.load_workbook(WB, read_only=True, data_only=True)
    ws = wb[SHEET_MAIN]
    header = [str(c.value).strip() if c.value else None for c in next(ws.iter_rows(min_row=1, max_row=1))]
    hdr = [h for h in header if h]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    cols = {h: i for i, h in enumerate(hdr)}
    log(f"[i] 工作簿 sha256={wb_sha[:12]}… 主表 {len(rows)} 行 × {len(hdr)} 列")
    for need in ("批次", "产品型号", "数据来源", "动力类型", "是否减免购置税"):
        if need not in cols:
            sys.exit(f"[FATAL] 缺列 {need}")

    existing = {}
    for r in rows:
        b = r[cols["批次"]]
        m = norm_model(r[cols["产品型号"]])
        existing.setdefault((b, m), 0)
        existing[(b, m)] += 1

    # ---------- A. 412 富化（购置税36批） ----------
    pur = json.load(open(DATA / "purchase_412.json", encoding="utf-8"))
    pur_idx = {norm_model(p["产品型号"]): p for p in pur}
    enrich, ledger = [], []
    fill_range = fill_cap = fill_tax = 0
    for r in rows:
        if r[cols["批次"]] != 412:
            continue
        model_raw = str(r[cols["产品型号"]]).strip()
        p = pur_idx.get(norm_model(model_raw))
        if p is None:
            continue
        cells = {}
        for bcol, pcol in (("纯电续航里程(km)", "纯电续航里程(km)"),
                           ("电池容量(kWh)", "电池容量(kWh)")):
            if r[cols[bcol]] in (None, ""):
                v = guarded_num(p.get(pcol), model_raw, bcol)
                if v is not None:
                    cells[bcol] = v
        if r[cols["是否减免购置税"]] in (None, ""):
            cells["是否减免购置税"] = "是"
        if not cells:
            continue
        pt = r[cols["动力类型"]]
        for cname, v in cells.items():
            enrich.append({"批次": 412, "产品型号": model_raw, "动力类型": pt, "cells": {cname: v},
                           "source": PUR_LABEL})
            ledger.append([None, 412, model_raw, pt, cname,
                           "官方目录补全（412正式公告·购置税36批）", "(空)", v,
                           f"{PUR_LABEL}；只补空不覆盖；模型={p.get('通用名称') or ''}"])
            if cname == "纯电续航里程(km)":
                fill_range += 1
            elif cname == "电池容量(kWh)":
                fill_cap += 1
            else:
                fill_tax += 1
    log(f"[A] 412 enrich 计划：续航 {fill_range} 格 / 容量 {fill_cap} 格 / 减免购置税 {fill_tax} 格")

    # ---------- B. 414 新增行 ----------
    det = json.load(open(DATA / "details_414.json", encoding="utf-8"))
    passenger = [d for d in det if d.get("详情页URL")]
    tax_only = [d for d in det if not d.get("详情页URL")]
    log(f"[B] 414 详情记录 {len(det)}（乘用车 {len(passenger)} + 税目录跨批 {len(tax_only)}）")
    for d in tax_only:
        CROSS_BATCH.append({
            "产品型号": d.get("产品型号"), "通用名称": d.get("通用名称"),
            "企业名称": d.get("企业名称"), "来源清单": d.get("来源清单"),
            "在底表": bool(existing.get((None, norm_model(d.get("产品型号"))))) or
                     any(k[1] == norm_model(d.get("产品型号")) for k in existing),
            "处置": "不入 414（公示清单未含该型号，跨批条目）；待 413 正式公告归因",
        })
    in_table = [c for c in CROSS_BATCH if c["在底表"]]
    log(f"[B] 跨批条目 {len(CROSS_BATCH)} 条（其中已在底表 {len(in_table)} 条，无需动作）")

    new_rows, new_ledger = [], []
    seen_new = set()
    for d in passenger:
        model_raw = str(d["产品型号"]).strip()
        nm = norm_model(model_raw)
        if nm in seen_new:
            sys.exit(f"[FATAL] 414 计划内型号重复：{model_raw}")
        seen_new.add(nm)
        if any(k[1] == nm for k in existing):
            QC.append({"产品型号": model_raw, "字段": "产品型号", "原始值": None,
                       "问题": "与底表既有型号重复（跨批同码），已跳过不入新增行"})
            continue

        fuel = clean_str(d.get("燃料种类"))
        pt = power_type(fuel)
        if pt is None:
            sys.exit(f"[FATAL] {model_raw} 燃料种类无法判定动力类型：{fuel!r}")
        generic = clean_str(d.get("产品名称"))      # 查询列「产品名称」列即通用名称（标题列）
        prod_name = clean_str(d.get("标题"))
        brand = clean_str(d.get("产品商标"))
        url = clean_str(d.get("详情页URL"))
        ent = clean_str(d.get("企业名称"))
        raw_other = clean_str(d.get("公示详情原始其它"))

        front = guarded_num(d.get("前电机峰值功率_kW"), model_raw, "前电机功率/扭矩")
        rear = guarded_num(d.get("后电机峰值功率_kW"), model_raw, "后电机功率/扭矩")
        total = guarded_num(d.get("电机总功率_kW"), model_raw, "电机总功率/扭矩")
        if isinstance(front, (int, float)) and isinstance(rear, (int, float)) and isinstance(total, (int, float)):
            if abs((front + rear) - total) > 0.01:
                QC.append({"批次": BATCH_NEW, "产品型号": model_raw, "字段": "电机总功率/扭矩",
                           "原始值": total, "问题": f"前 {front} + 后 {rear} = {front + rear} ≠ 总 {total}，按详情页原值写入，待核"})
        mc_ = d.get("电机组件_公示详情")
        motor_model = comp_join(mc_, "型号")
        motor_maker = comp_join(mc_, "生产企业")
        if total is not None and motor_model is None:
            QC.append({"批次": BATCH_NEW, "产品型号": model_raw, "字段": "电机组件_公示详情",
                       "原始值": None, "问题": "电机功率有值但电机组件为空：电机型号/生产企业无法映射，留空"})

        bat_type, bat_tail = clean_bat_type(d.get("电池类型_公示其它"))
        if bat_tail:
            QC.append({"批次": BATCH_NEW, "产品型号": model_raw, "字段": "电池类型",
                       "原始值": d.get("电池类型_公示其它"),
                       "问题": f"解析值混入「.{bat_tail}」供应商尾巴，已截取类型部分「{bat_type}」写入"})
        cell_list, pack_list, nomark_list, sup_seg, sup_err = parse_battery_suppliers(raw_other)
        if sup_err is not None:
            sys.stderr.write(f"[FATAL] {model_raw} 供应商解析失败：{sup_err}\n原文：{raw_other}\n")
            raise SystemExit(2)
        for nm2 in nomark_list:
            QC.append({"批次": BATCH_NEW, "产品型号": model_raw, "字段": "电芯供应商", "原始值": nm2,
                       "问题": "详情原文该企业名未带 (单体)/(总成) 标记，按默认归入电芯供应商，待人工确认",
                       "详情原文": sup_seg})
        cell_final, pack_final = [], []
        for bucket, out in ((cell_list + nomark_list, cell_final), (pack_list, pack_final)):
            for nm2 in bucket:
                if not is_company_like(nm2):
                    QC.append({"批次": BATCH_NEW, "产品型号": model_raw, "字段": "供应商", "原始值": nm2,
                               "问题": "未通过公司名硬校验（噪声尾巴/非公司名形态），留空", "详情原文": sup_seg})
                    continue
                ok, bad = guard_supplier(nm2)
                if ok is None:
                    QC.append({"批次": BATCH_NEW, "产品型号": model_raw, "字段": "供应商", "原始值": bad,
                               "问题": "企业名未通过关键词守卫，留空", "详情原文": sup_seg})
                elif nm2 not in out:
                    out.append(nm2)
        cell_ok = "/".join(cell_final) if cell_final else None
        pack_ok = "/".join(pack_final) if pack_final else None

        row = {
            "批次": BATCH_NEW,
            "产品型号": model_raw,
            "产品商标": brand,
            "企业名称": ent,
            "车型名称": generic,
            "产品名称": prod_name,
            "通用名称": generic,
            "产品类型": prod_name,
            "动力类型": pt,
            "整备质量(kg)": guarded_num(d.get("整备质量(kg)"), model_raw, "整备质量(kg)"),
            "轴距(mm)": guarded_num(d.get("轴距(mm)"), model_raw, "轴距(mm)"),
            "电池类型": bat_type,
            "前电机功率/扭矩": front,
            "电机总功率/扭矩": total,
            "后电机功率/扭矩": rear,
            "电机生产企业": motor_maker,
            "电机型号": motor_model,
            "数据来源": SRC_414,
            "车长(mm)": guarded_num(d.get("车长(mm)"), model_raw, "车长(mm)"),
            "电芯供应商": cell_ok,
            "电池包供应商": pack_ok,
            "官方参数页URL": url,
        }
        # 税目录93批（仅公示草稿）：merge_records 已把命中行的税值并入 d
        #（详情页本身无 续航/容量/油耗/排量 字段，命中即来自税目录93批）
        rv = guarded_num(d.get("纯电续航里程(km)"), model_raw, "纯电续航里程(km)")
        cv = guarded_num(d.get("电池容量(kWh)"), model_raw, "电池容量(kWh)")
        ov = guarded_num(d.get("综合油耗(L/100km)"), model_raw, "综合油耗(L/100km)")
        eng_range = guarded_num(d.get("发动机排量(mL)"), model_raw, "发动机排量(mL)")
        eng_comp = guarded_num(comp_one(d.get("发动机组件_公示详情"), "排量"), model_raw, "发动机排量(mL)")
        if rv is not None:
            row["纯电续航里程(km)"] = rv
        if cv is not None:
            row["电池容量(kWh)"] = cv
        if ov is not None:
            row["综合油耗(L/100km)"] = ov
        row["发动机排量(mL)"] = eng_range if eng_range is not None else eng_comp
        row["发动机功率(kW)"] = guarded_num(comp_one(d.get("发动机组件_公示详情"), "功率"), model_raw, "发动机功率(kW)")
        row["发动机生产企业"] = comp_one(d.get("发动机组件_公示详情"), "生产企业")
        row["发动机型号"] = comp_one(d.get("发动机组件_公示详情"), "型号")

        if pt == "PHEV":
            names = " ".join(x for x in (row.get("车型名称"), row.get("产品名称"), row.get("通用名称")) if x)
            if "增程" in names:
                row["是否增程(EREV)"] = 1

        # 口径：必须留空的列
        for k in MUST_EMPTY:
            if row.get(k) not in (None, ""):
                sys.exit(f"[FATAL] {model_raw} 试图写口径留空列 {k}={row.get(k)!r}")
        new_rows.append({c: row[c] for c in row if row[c] not in (None, "")})
        new_ledger.append([None, BATCH_NEW, model_raw, prod_name, "整行", "公告新增行（414公示）", "(新)", None,
                           f"{SRC_414}；企业={ent or ''}；通用={generic or ''}；"
                           f"销量三列/车系ID留空、销量覆盖状态暂置「{NEV_STATUS}」待销量管线复跑；"
                           f"购置税36批未覆盖（下一期目录随 414 正式公告发布）"])
    log(f"[B] 414 新增行计划：{len(new_rows)} 行（税目录稀疏字段命中以字段级为准）")

    # ---------- 自检 ----------
    if len(new_rows) != len(passenger) - len([1 for q in QC if q.get("问题", "").startswith("与底表既有型号重复")]):
        log("[!] 新增行数与乘用车记录数不一致（重复跳过）")
    batches = {r["批次"] for r in new_rows}
    if batches != {414}:
        sys.exit(f"[FATAL] 新增行批次异常：{batches}")

    out = {
        "meta": {
            "version": "v4.9.47",
            "built_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "workbook_sha256": wb_sha,
            "workbook_rows": len(rows),
            "workbook_columns": len(hdr),
            "inputs": {
                "details_414.json": sha256(DATA / "details_414.json"),
                "purchase_412.json": sha256(DATA / "purchase_412.json"),
                "tax_412_final.json": sha256(DATA / "tax_412_final.json"),
                "rows_412_official_families.json": sha256(DATA / "rows_412_official_families.json"),
            },
            "sources": {
                "412正式公告页": "https://www.miit-eidc.org.cn/art/2026/11/17/art_1691_12928.html (2026-11-17)",
                "414公示通知页": "https://www.miit.gov.cn/jgsj/zbys/qcgy/art/2026/art_7ee2faf2c63440f0966cbd85e21d5229.html (2026-11-25)",
                "414公示查询列pageId": "a017cc7eae9e4e829806c5c92238aa5f",
                "413缺口": "公示构件已下线（通知页/查询列/详情页 404），待 413 正式公告入库",
            },
            "plan_summary": {
                "new_rows_414": len(new_rows),
                "enrich_412_cells": len(enrich),
                "fill_range": fill_range, "fill_capacity": fill_cap, "fill_purchase_tax": fill_tax,
                "cross_batch_tax93": len(CROSS_BATCH),
            },
        },
        "new_rows": new_rows,
        "enrich": enrich,
        "ledger": ledger + new_ledger,
        "qc_issues": QC,
        "cross_batch": CROSS_BATCH,
    }
    OUT_DIR.mkdir(exist_ok=True)
    out_path = OUT_DIR / "v4947_dryrun_412zs_414gs.json"
    out_path.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    log(f"[+] dry-run → {out_path}")
    log(f"    new_rows={len(new_rows)} enrich={len(enrich)} ledger={len(out['ledger'])} qc={len(QC)}")


if __name__ == "__main__":
    main()
