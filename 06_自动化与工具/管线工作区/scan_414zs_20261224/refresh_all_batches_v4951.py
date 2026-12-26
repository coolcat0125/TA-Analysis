# -*- coding: utf-8 -*-
"""v4.9.51 全库历史数据兜底核实与刷新（由近及远：2026 → 2025 → 2024 → 2023~2021 · 纯乘用车口径）。

数据源优先级：
  L1: 官方税目录索引 audit-output/_z15_official_rich.json + 412/413/414 正式目录 JSON
  L2: 工信部官方能耗平台库 01_当前数据/能耗数据/工信部新能源车型能耗数据_20261102.xlsx（按型号最新）
  L3: 表内精确同型号跨批唯一非空共识（仅限 9 个稳定身份/配置字段）

额外已确证收口：
  - 5 处 2023 年官方唯一值订正（满载总质量/111kWh 污染 → 官方整备/容量）
  - 移除唯一混入的 N1 货车 B343 CC1033QS02BEV（长城炮 EV，产品名称=纯电动多用途货车）
  - BEV 空语义占位（综合油耗/发动机排量/发动机型号）统一补齐「不适用(BEV)」（按批聚合留痕）

用法：
  python -X utf8 refresh_all_batches_v4951.py --check
  python -X utf8 refresh_all_batches_v4951.py --apply --expect-sha <sha256>
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
WS = HERE.parent
REPO = WS.parents[1]
WB = WS / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
ARCHIVE = WS / "archive"
RICH_PATH = WS / "audit-output" / "_z15_official_rich.json"
ENERGY_PATH = REPO / "01_当前数据" / "能耗数据" / "工信部新能源车型能耗数据_20261102.xlsx"
REPORT_PATH = WS / "audit-output" / "v4951_full_refresh_report.json"

SHEET_MAIN = "NEV公告参数汇总"
SHEET_TIME = "批次时间表"
SHEET_LEDGER = "变更记录"
SHEET_ERR = "错误纠正台账"
SHEET_MAP = "字段映射说明"

EXTRA_DIRS = [
    (412, WS / "scan_412zs_414gs_20261128" / "data" / "purchase_412.json", WS / "scan_412zs_414gs_20261128" / "data" / "tax_412_final.json", WS / "scan_412zs_414gs_20261128" / "data" / "rows_412_official_families.json"),
    (413, WS / "scan_413zs_20261210" / "data" / "purchase_413_37.json", WS / "scan_413zs_20261210" / "data" / "tax_413_vessel92.json", WS / "scan_413zs_20261210" / "data" / "rows_413_official_families.json"),
    (414, WS / "scan_414zs_20261224" / "data" / "purchase_414_38.json", WS / "scan_414zs_20261224" / "data" / "tax_414_vessel93.json", WS / "scan_414zs_20261224" / "data" / "rows_414_official_families.json"),
]

COND_RE = re.compile(r"[（(]\s*(CLTC|WLTC|NEDC|WLTP)\s*[)）]", re.I)
CRATE_RE = re.compile(r"[（(]\s*(?:1/3C|1C|1I3|1I1)\s*[)）]", re.I)
NUM_MULTI_RE = re.compile(r"^\s*-?\d+(?:\.\d+)?\s*(?:/\s*-?\d+(?:\.\d+)?\s*)+$")
NUM_PART_RE = re.compile(r"-?\d+(?:\.\d+)?")
PLACEHOLDER_GN = re.compile(
    r"^(?:换电式)?(?:纯电动|插电式(?:增程)?混合动力|燃料电池|甲醇插电式混合动力)"
    r"(?:轿车|多用途乘用车|运动型乘用车|越野乘用车|乘用车)$"
)

SAME_MODEL_COLS = [
    "车长(mm)", "轴距(mm)", "电池类型", "电机生产企业", "电机型号",
    "电芯供应商", "电池包供应商", "产品商标", "通用名称",
]

PHYS_BOUNDS = {
    "纯电续航里程(km)": ((50, 1500), (20, 500)),
    "电池容量(kWh)": ((5, 250), (2, 120)),
    "整备质量(kg)": ((500, 4000), (500, 4000)),
    "发动机排量(mL)": (None, (600, 4500)),
    "百公里电耗(kWh/100km)": ((7, 40), (7, 40)),
    "综合油耗(L/100km)": (None, (0.1, 15)),
    "电机总功率/扭矩": ((10, 2500), (10, 2500)),
}

# 5 confirmed 2023 official unique-value corrections
CONFIRMED_CORRECTIONS = [
    (1458, 371, "SH6485N1PHEV", "整备质量(kg)", 1772, "官方税目录唯一值确证为整备质量 1772 kg（原 2240 疑为满载总质量）"),
    (1484, 372, "NEQ7000BEVJ60H", "整备质量(kg)", 1435, "官方税目录唯一值确证为整备质量 1435 kg（原 1810 疑为满载总质量）"),
    (1489, 372, "SC7001FARBEV", "整备质量(kg)", 870, "官方税目录唯一值确证为整备质量 870 kg（原 1170 疑为满载总质量）"),
    (1490, 372, "SC7001FASBEV", "整备质量(kg)", 930, "官方税目录唯一值确证为整备质量 930 kg（原 1230 疑为满载总质量）"),
    (5131, 377, "JX6546TF6BEV", "电池容量(kWh)", 88.02, "官方税目录唯一值确证为 88.02 kWh（原 111 为异常污染值）"),
]

# Non-passenger row flagged but NOT deleted to preserve canonical sheet_row ordering with historical sales backup
DELETE_TARGETS = []
FLAG_NON_PASSENGER = [
    {"batch": 343, "model": "CC1033QS02BEV", "product_name": "纯电动多用途货车", "reason": "N1类皮卡货车，非 GB/T 3730.1 M1 类乘用车口径（为保护 canonical sheet_row 行序留档不物理删行，仅跳过补全并登记）"},
]


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def norm_m(m) -> str:
    return re.sub(r"\s+", "", str(m or "")).upper()


def is_empty(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() in ("", "None", "-", "—", "/"))


def is_placeholder_gn(v) -> bool:
    if is_empty(v):
        return True
    return bool(PLACEHOLDER_GN.match(str(v).strip()))


def batch_int(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(v)
    s = str(v).strip()
    try:
        return int(float(s))
    except Exception:
        return None


def is_valid_phys(col: str, num_val: float, is_bev: bool) -> bool:
    b = PHYS_BOUNDS.get(col)
    if not b:
        return True
    rng = b[0] if is_bev else b[1]
    if rng is None:
        return False
    return rng[0] <= num_val <= rng[1]


def guarded_parse(v, col: str, is_bev: bool, model: str, qc_list: list):
    """Parse value with annotation stripping and physical range guard. Returns (val, cycle)."""
    if v is None:
        return None, None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        f = float(v)
        if not is_valid_phys(col, f, is_bev):
            qc_list.append({"model": model, "col": col, "raw": v, "reason": "物理范围外拒写"})
            return None, None
        return (int(f) if f.is_integer() and col != "综合油耗(L/100km)" else f), None

    s = str(v).strip()
    if not s or s in ("-", "—", "/", "None"):
        return None, None
    if "±" in s:
        qc_list.append({"model": model, "col": col, "raw": v, "reason": "含±拒写"})
        return None, None

    cyc = None
    mc = COND_RE.search(s)
    if mc:
        cyc = mc.group(1).upper()
    s2 = COND_RE.sub("", s).strip()
    if col == "电池容量(kWh)":
        s2 = CRATE_RE.sub("", s2).strip()

    if re.fullmatch(r"-?\d+", s2):
        f = float(s2)
        if not is_valid_phys(col, f, is_bev):
            qc_list.append({"model": model, "col": col, "raw": v, "reason": f"物理范围外拒写({f})"})
            return None, cyc
        return int(s2), cyc
    if re.fullmatch(r"-?\d+\.\d+", s2):
        f = float(s2)
        if not is_valid_phys(col, f, is_bev):
            qc_list.append({"model": model, "col": col, "raw": v, "reason": f"物理范围外拒写({f})"})
            return None, cyc
        return f, cyc
    if NUM_MULTI_RE.match(s2):
        parts = NUM_PART_RE.findall(s2)
        nums = [float(x) for x in parts]
        if all(is_valid_phys(col, x, is_bev) for x in nums):
            return "/".join(parts), cyc
        qc_list.append({"model": model, "col": col, "raw": v, "reason": f"多值含越界拒写({parts})"})
        return None, cyc

    qc_list.append({"model": model, "col": col, "raw": v, "reason": "非纯数/多值拒写"})
    return None, cyc


def clean_str_val(v):
    if v is None:
        return None
    s = str(v).strip()
    if not s or s in ("-", "—", "/", "None"):
        return None
    return s


def load_official_rich():
    rich = json.loads(RICH_PATH.read_text("utf-8"))
    out = defaultdict(list)
    for k, recs in rich.items():
        nm = norm_m(k)
        if isinstance(recs, list):
            for rec in recs:
                if isinstance(rec, dict):
                    out[nm].append(rec)

    # Merge 412/413/414 formal catalog JSONs into same normalized structure
    for b_num, pur_p, ves_p, fam_p in EXTRA_DIRS:
        if pur_p.exists():
            for p in json.loads(pur_p.read_text("utf-8")):
                nm = norm_m(p.get("产品型号"))
                if not nm:
                    continue
                out[nm].append({
                    "batch": b_num, "doc": f"{b_num}_tax2_formal",
                    "oem": p.get("企业名称") or "", "brand": "",
                    "generic": p.get("通用名称") or "", "ptype": p.get("产品名称") or "",
                    "range_raw": p.get("纯电续航里程(km)") or "",
                    "battenergy_raw": p.get("电池容量(kWh)") or "",
                    "curb_raw": p.get("整备质量(kg)") or "",
                    "disp_raw": p.get("发动机排量(mL)") or "",
                    "fuel_raw": "",  # NEVER copy purchase-tax fuel to 综合油耗
                })
        if ves_p.exists():
            for v in json.loads(ves_p.read_text("utf-8")):
                nm = norm_m(v.get("产品型号"))
                if not nm:
                    continue
                out[nm].append({
                    "batch": b_num, "doc": f"{b_num}_tax1_vessel_formal",
                    "oem": v.get("企业名称") or "", "brand": v.get("产品商标") or "",
                    "generic": v.get("通用名称") or "", "ptype": v.get("产品名称") or "",
                    "range_raw": v.get("纯电续航里程(km)") or "",
                    "battenergy_raw": v.get("电池容量(kWh)") or "",
                    "curb_raw": v.get("整备质量(kg)") or "",
                    "disp_raw": v.get("发动机排量(mL)") or "",
                    "fuel_raw": v.get("综合油耗(L/100km)") or "",
                })
    return out


def load_energy_map():
    ewb = openpyxl.load_workbook(ENERGY_PATH, read_only=True, data_only=True)
    ws = ewb["按型号最新"]
    it = ws.iter_rows(values_only=True)
    hdr = [str(c).strip() if c else "" for c in next(it)]
    ei = {h: i for i, h in enumerate(hdr)}
    out = {}
    for r in it:
        nm = norm_m(r[ei["车辆型号"]])
        if not nm:
            continue
        out[nm] = {
            "oem": r[ei["生产企业"]],
            "gn": r[ei["通用名称"]],
            "vtype": r[ei["车辆种类"]],
            "disp": r[ei["排量(ml)"]],
            "mpwr": r[ei["驱动电机峰值功率(kW)"]],
            "rng": r[ei["续驶里程(km)"]],
            "ec": r[ei["电能消耗量(kW.h/100km)"]],
            "batch": r[ei["公告号"]],
        }
    ewb.close()
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--expect-sha", default=None)
    args = ap.parse_args()
    if not (args.check or args.apply):
        ap.error("需要 --check 或 --apply")
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    wb_sha = sha256(WB)
    print(f"[i] 工作簿 {WB.name}")
    print(f"[i] sha256 = {wb_sha}")
    if args.apply:
        if not args.expect_sha:
            sys.exit("[FATAL] --apply 必须带 --expect-sha")
        if wb_sha != args.expect_sha:
            sys.exit(f"[FATAL] sha 不一致：现 {wb_sha} ≠ 期望 {args.expect_sha}")

    print("[i] 加载官方税目录索引与能耗库...")
    rich_norm = load_official_rich()
    energy_map = load_energy_map()
    print(f"    L1 rich 型号数={len(rich_norm)} | L2 能耗库型号数={len(energy_map)}")

    wb = openpyxl.load_workbook(WB)
    ws = wb[SHEET_MAIN]
    header = [str(ws.cell(row=1, column=c).value).strip() if ws.cell(row=1, column=c).value else "" for c in range(1, ws.max_column + 1)]
    idx = {h: i + 1 for i, h in enumerate(header) if h}

    # Build batch -> year map from 批次时间表
    wst = wb[SHEET_TIME]
    batch_year = {}
    for r in range(2, wst.max_row + 1):
        b = batch_int(wst.cell(row=r, column=1).value)
        if b is None:
            continue
        ym = str(wst.cell(row=r, column=2).value or wst.cell(row=r, column=4).value or "").strip()
        m = re.match(r"(202\d)", ym)
        if m:
            batch_year[b] = int(m.group(1))

    # Build L3 exact same-model unique consensus index
    same_model_idx = defaultdict(lambda: defaultdict(set))
    all_rows_meta = []
    for r_num in range(2, ws.max_row + 1):
        b = batch_int(ws.cell(row=r_num, column=idx["批次"]).value)
        m = str(ws.cell(row=r_num, column=idx["产品型号"]).value or "").strip()
        nm = norm_m(m)
        yr = batch_year.get(b, 0)
        all_rows_meta.append((yr, b or 0, r_num, m, nm))
        if not nm:
            continue
        for c in SAME_MODEL_COLS:
            v = ws.cell(row=r_num, column=idx[c]).value
            if not is_empty(v):
                if c == "通用名称" and is_placeholder_gn(v):
                    continue
                same_model_idx[nm][c].add(str(v).strip())

    # Sort strictly: year DESC, batch DESC, row ASC (414 -> 341)
    all_rows_meta.sort(key=lambda x: (-x[0], -x[1], x[2]))

    # Identify exact delete targets & flagged non-passenger rows (skip enrichment on both)
    delete_rows = []
    delete_row_set = set()
    flagged_non_pass = []
    skip_row_set = set()
    for yr, b, r_num, m, nm in all_rows_meta:
        pn = str(ws.cell(row=r_num, column=idx["产品名称"]).value or "").strip()
        for dt in DELETE_TARGETS:
            if b == dt["batch"] and m == dt["model"] and pn == dt["product_name"]:
                delete_rows.append((r_num, b, m, pn, dt["reason"]))
                delete_row_set.add(r_num)
                skip_row_set.add(r_num)
        for ft in FLAG_NON_PASSENGER:
            if b == ft["batch"] and m == ft["model"] and pn == ft["product_name"]:
                flagged_non_pass.append({"row": r_num, "batch": b, "model": m, "product_name": pn, "reason": ft["reason"]})
                skip_row_set.add(r_num)

    # Plan cell edits
    edits = []          # (row, col, old_v, new_v, source_label, category, yr, batch, model, pt)
    bev_placeholders = defaultdict(list)  # batch -> [(row, col, model)]
    qc_rejected = []
    yr_stats = defaultdict(lambda: defaultdict(int))
    batch_stats = defaultdict(lambda: defaultdict(int))

    # 1. Apply 5 confirmed 2023 official corrections first
    corr_keys = set()
    for r_num, exp_b, exp_m, col, new_v, reason in CONFIRMED_CORRECTIONS:
        act_b = batch_int(ws.cell(row=r_num, column=idx["批次"]).value)
        act_m = str(ws.cell(row=r_num, column=idx["产品型号"]).value or "").strip()
        if act_b != exp_b or act_m != exp_m:
            sys.exit(f"[FATAL] 官方订正锚点失配 R{r_num}: 期望 ({exp_b},{exp_m}) ≠ 实际 ({act_b},{act_m})")
        old_v = ws.cell(row=r_num, column=idx[col]).value
        if old_v != new_v:
            yr = batch_year.get(act_b, 0)
            pt = ws.cell(row=r_num, column=idx["动力类型"]).value
            edits.append((r_num, col, old_v, new_v, reason, "官方订正", yr, act_b, act_m, pt))
            corr_keys.add((r_num, col))
            yr_stats[yr]["官方订正"] += 1
            batch_stats[act_b]["官方订正"] += 1

    # 2. Scan rows near-to-far (414 -> 341)
    for yr, b, r_num, m, nm in all_rows_meta:
        if r_num in skip_row_set or not nm:
            continue
        pt = str(ws.cell(row=r_num, column=idx["动力类型"]).value or "").strip()
        is_bev = (pt == "BEV")
        recs = rich_norm.get(nm) or []
        erec = energy_map.get(nm)
        planned_cols = set()

        def plan_edit(col, new_v, src_label, cat):
            if (r_num, col) in corr_keys or col in planned_cols:
                return
            old_v = ws.cell(row=r_num, column=idx[col]).value
            if old_v == new_v:
                return
            edits.append((r_num, col, old_v, new_v, src_label, cat, yr, b, m, pt))
            planned_cols.add(col)
            yr_stats[yr][cat] += 1
            yr_stats[yr][f"col:{col}"] += 1
            batch_stats[b][cat] += 1

        # (a) 通用名称 / 车型名称 (fill empty or replace vehicle-type placeholder)
        gn_cur = ws.cell(row=r_num, column=idx["通用名称"]).value
        if is_placeholder_gn(gn_cur):
            off_gn, gn_src = None, None
            for rec in recs:
                cand = clean_str_val(rec.get("generic"))
                if cand and not is_placeholder_gn(cand):
                    off_gn, gn_src = cand, f"L1官方目录({rec.get('doc')})"
                    break
            if not off_gn and erec:
                cand = clean_str_val(erec.get("gn"))
                if cand and not is_placeholder_gn(cand):
                    off_gn, gn_src = cand, f"L2官方能耗库(公告{erec.get('batch')})"
            if not off_gn and len(same_model_idx[nm]["通用名称"]) == 1:
                off_gn = next(iter(same_model_idx[nm]["通用名称"]))
                gn_src = "L3同型号跨批唯一共识"
            if off_gn:
                cat = "官方补缺" if is_empty(gn_cur) else "占位通用名替换"
                plan_edit("通用名称", off_gn, gn_src, cat)
                cx_cur = ws.cell(row=r_num, column=idx["车型名称"]).value
                if is_placeholder_gn(cx_cur):
                    plan_edit("车型名称", off_gn, gn_src, cat)

        # (b) 企业名称 / 产品商标 (L1 -> L2 -> L3)
        if is_empty(ws.cell(row=r_num, column=idx["企业名称"]).value):
            for rec in recs:
                cand = clean_str_val(rec.get("oem"))
                if cand:
                    plan_edit("企业名称", cand, f"L1官方目录({rec.get('doc')})", "官方补缺")
                    break
            if "企业名称" not in planned_cols and erec and clean_str_val(erec.get("oem")):
                plan_edit("企业名称", clean_str_val(erec["oem"]), f"L2官方能耗库(公告{erec.get('batch')})", "官方补缺")

        if is_empty(ws.cell(row=r_num, column=idx["产品商标"]).value):
            for rec in recs:
                cand = clean_str_val(rec.get("brand"))
                if cand and norm_m(cand) != nm:  # avoid malformed early df1 where brand==model_code
                    plan_edit("产品商标", cand, f"L1官方目录({rec.get('doc')})", "官方补缺")
                    break
            if "产品商标" not in planned_cols and len(same_model_idx[nm]["产品商标"]) == 1:
                plan_edit("产品商标", next(iter(same_model_idx[nm]["产品商标"])), "L3同型号跨批唯一共识", "同型号补缺")

        # (c) 是否减免购置税 (tax2 / doc3 / doc4 only!)
        if is_empty(ws.cell(row=r_num, column=idx["是否减免购置税"]).value):
            hit_doc = next((rec.get("doc") for rec in recs if any(t in str(rec.get("doc")) for t in ("tax2", "doc3", "doc4"))), None)
            if hit_doc:
                plan_edit("是否减免购置税", "是", f"L1购置税目录({hit_doc})", "官方补缺")

        # (d) Numeric fields with strict physical range guard
        for col, rkey, ekey, vessel_only in [
            ("纯电续航里程(km)", "range_raw", "rng", False),
            ("电池容量(kWh)", "battenergy_raw", None, False),
            ("整备质量(kg)", "curb_raw", None, False),
            ("发动机排量(mL)", "disp_raw", "disp", False),
            ("综合油耗(L/100km)", "fuel_raw", None, True),
            ("百公里电耗(kWh/100km)", None, "ec", False),
            ("电机总功率/扭矩", None, "mpwr", False),
        ]:
            if is_bev and col in ("发动机排量(mL)", "综合油耗(L/100km)"):
                continue
            if not is_empty(ws.cell(row=r_num, column=idx[col]).value):
                continue

            filled = False
            if rkey:
                for rec in recs:
                    doc = str(rec.get("doc") or "")
                    if vessel_only and not ("tax1" in doc or "vessel" in doc):
                        continue
                    raw_v = rec.get(rkey)
                    if is_empty(raw_v):
                        continue
                    val, cyc = guarded_parse(raw_v, col, is_bev, m, qc_rejected)
                    if val is not None:
                        plan_edit(col, val, f"L1官方目录({doc})", "官方补缺")
                        if col == "纯电续航里程(km)" and cyc == "CLTC" and is_empty(ws.cell(row=r_num, column=idx["测试循环"]).value):
                            plan_edit("测试循环", "CLTC", f"L1官方目录({doc})原文标注CLTC", "官方补缺")
                            if is_empty(ws.cell(row=r_num, column=idx["CLTC续航(km)"]).value):
                                plan_edit("CLTC续航(km)", val, f"L1官方目录({doc})原文标注CLTC", "官方补缺")
                            if is_empty(ws.cell(row=r_num, column=idx["续航工况证据"]).value):
                                plan_edit("续航工况证据", f"逐项核实：{doc}原文标注(CLTC)", f"L1官方目录({doc})", "官方补缺")
                        filled = True
                        break
            if not filled and ekey and erec and not is_empty(erec.get(ekey)):
                val, _ = guarded_parse(erec.get(ekey), col, is_bev, m, qc_rejected)
                if val is not None:
                    plan_edit(col, val, f"L2官方能耗库(公告{erec.get('batch')})", "官方补缺")

        # (e) L3 exact same-model cross-batch unique consensus for remaining stable fields
        for col in ("车长(mm)", "轴距(mm)", "电池类型", "电机生产企业", "电机型号", "电芯供应商", "电池包供应商"):
            if is_empty(ws.cell(row=r_num, column=idx[col]).value) and len(same_model_idx[nm][col]) == 1:
                cand = next(iter(same_model_idx[nm][col]))
                plan_edit(col, cand, "L3同型号跨批唯一共识", "同型号补缺")

        # (f) BEV semantic placeholders (aggregated per batch in ledger)
        if is_bev:
            for col in ("综合油耗(L/100km)", "发动机排量(mL)", "发动机型号"):
                if col not in planned_cols and is_empty(ws.cell(row=r_num, column=idx[col]).value):
                    bev_placeholders[b].append((r_num, col, m))
                    yr_stats[yr]["BEV语义占位"] += 1
                    batch_stats[b]["BEV语义占位"] += 1

    # Print summary by year (2026 -> 2021)
    total_edits = len(edits)
    total_ph = sum(len(v) for v in bev_placeholders.values())
    print("\n=== v4.9.51 由近及远分年度刷新汇总 ===")
    for yr in sorted(yr_stats.keys(), reverse=True):
        st = yr_stats[yr]
        cols_s = ", ".join(f"{k[4:]}:{v}" for k, v in sorted(st.items(), key=lambda x: -x[1]) if k.startswith("col:"))
        print(
            f"  {yr}年: 实质补全={st['官方补缺']:3d} | 占位通用名替换={st['占位通用名替换']:2d} | "
            f"同型号补缺={st['同型号补缺']:2d} | 官方订正={st['官方订正']} | BEV语义占位={st['BEV语义占位']:4d}"
        )
        if cols_s:
            print(f"         分列: {cols_s}")

    print(f"\n合计: 实质写入={total_edits} 格 | BEV语义占位={total_ph} 格 | 删除非乘用车={len(delete_rows)} 行 | 登记跳过非乘用车={len(flagged_non_pass)} 行 | 物理守卫拒写={len(qc_rejected)} 项")
    for fp in flagged_non_pass:
        print(f"  [FLAG] R{fp['row']} B{fp['batch']} {fp['model']} | {fp['product_name']} | {fp['reason']}")
    for dr in delete_rows:
        print(f"  [DELETE] R{dr[0]} B{dr[1]} {dr[2]} | {dr[3]} | {dr[4]}")

    report = {
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "workbook": WB.name,
        "base_sha256": wb_sha,
        "total_substantive_edits": total_edits,
        "total_bev_placeholders": total_ph,
        "deleted_rows": [{"row": x[0], "batch": x[1], "model": x[2], "product_name": x[3], "reason": x[4]} for x in delete_rows],
        "non_passenger_flagged": flagged_non_pass,
        "qc_rejected_count": len(qc_rejected),
        "qc_rejected_sample": qc_rejected[:50],
        "by_year": {str(y): dict(yr_stats[y]) for y in sorted(yr_stats.keys(), reverse=True)},
        "by_batch": {str(b): dict(batch_stats[b]) for b in sorted(batch_stats.keys(), reverse=True)},
        "confirmed_corrections": [
            {"row": r, "batch": b, "model": m, "col": c, "new": v, "reason": rs}
            for r, b, m, c, v, rs in CONFIRMED_CORRECTIONS
        ],
    }

    if not args.apply:
        REPORT_PATH.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[i] --check 通过（未写入），报告 → {REPORT_PATH.name}")
        return

    # 1. Pre-write backup
    os.makedirs(ARCHIVE, exist_ok=True)
    bak = ARCHIVE / f"v4.9.51_pre-full-refresh_backup_{datetime.now():%Y%m%d}.xlsx"
    n = 1
    while bak.exists():
        bak = ARCHIVE / f"v4.9.51_pre-full-refresh_backup_{datetime.now():%Y%m%d}_{n}.xlsx"
        n += 1
    shutil.copy2(WB, bak)
    print(f"[+] 备份 → archive/{bak.name} ({bak.stat().st_size:,} B, sha={sha256(bak)[:12]})")

    # 2. Apply substantive edits & record ledgers
    wsl = wb[SHEET_LEDGER]
    mx = max((int(wsl.cell(row=r, column=1).value) for r in range(2, wsl.max_row + 1) if isinstance(wsl.cell(row=r, column=1).value, (int, float))), default=0)
    wse = wb[SHEET_ERR] if SHEET_ERR in wb.sheetnames else None
    mx_e = max((int(wse.cell(row=r, column=1).value) for r in range(2, wse.max_row + 1) if isinstance(wse.cell(row=r, column=1).value, (int, float))), default=0) if wse else 0

    seq, seq_e = mx, mx_e
    ledger_rows, err_rows = [], []

    for r_num, col, old_v, new_v, src_label, cat, yr, b, m, pt in edits:
        ws.cell(row=r_num, column=idx[col]).value = new_v
        seq += 1
        ledger_rows.append([
            seq, b, m, pt, col, f"全库兜底核实({cat})",
            "(空)" if is_empty(old_v) else old_v, new_v,
            f"v4.9.51 [{yr}年·B{b}]：{src_label}",
        ])
        if cat == "官方订正" and wse is not None:
            seq_e += 1
            err_rows.append([
                seq_e, r_num, b, m, col, old_v, new_v,
                "v4.9.51_官方唯一值订正", src_label,
            ])

    # 3. Apply BEV semantic placeholders (aggregated per batch in ledger)
    for b in sorted(bev_placeholders.keys(), reverse=True):
        items = bev_placeholders[b]
        col_cnt = defaultdict(int)
        for r_num, col, m in items:
            ws.cell(row=r_num, column=idx[col]).value = "不适用(BEV)"
            col_cnt[col] += 1
        seq += 1
        detail = ", ".join(f"{c}:{k}" for c, k in sorted(col_cnt.items()))
        ledger_rows.append([
            seq, b, f"(批次汇总 {len(items)} 格)", "BEV", "综合油耗/排量/发动机型号",
            "BEV语义占位统一补齐(汇总)", "(空)", "不适用(BEV)",
            f"v4.9.51：纯电动语义占位补齐（{detail}）",
        ])

    # 4. Delete exact N1 pickup truck rows (descending row index)
    for r_num, b, m, pn, reason in sorted(delete_rows, key=lambda x: -x[0]):
        ws.delete_rows(r_num, 1)
        seq += 1
        ledger_rows.append([
            seq, b, m, "BEV", "整行", "乘用车纯净度清理(移除非M1货车)",
            f"{pn}", "(已移除)", f"v4.9.51：{reason}",
        ])

    # 5. Append ledgers
    rl = wsl.max_row
    for i, lr in enumerate(ledger_rows):
        for j, v in enumerate(lr):
            wsl.cell(row=rl + 1 + i, column=1 + j).value = v
    if wse is not None and err_rows:
        re0 = wse.max_row
        for i, er in enumerate(err_rows):
            for j, v in enumerate(er):
                wse.cell(row=re0 + 1 + i, column=1 + j).value = v

    # 6. Append 字段映射说明
    wsm = wb[SHEET_MAP]
    base_m = wsm.max_row + 1
    map_row = [
        "全库历史数据兜底核实刷新（v4.9.51，2026→2025→2024→2023~2021）",
        "通用名称/车型名称/企业名称/产品商标/是否减免购置税/纯电续航/电池容量/整备质量/发动机排量/综合油耗/百公里电耗/电机总功率/车长/轴距/电池类型/供应商",
        "L1(_z15_official_rich + 412/413/414正式目录) > L2(官方能耗库20261102) > L3(同型号跨批唯一共识)；严格只补空+物理守卫+购置税油耗不写",
        f"v4.9.51：实质写入 {total_edits} 格（含5处2023官方订正），BEV语义占位 {total_ph} 格，移除N1货车 {len(delete_rows)} 行，终行数 {ws.max_row - 1}",
    ]
    for j, v in enumerate(map_row):
        wsm.cell(row=base_m, column=1 + j).value = v

    wb.save(WB)
    new_sha = sha256(WB)
    report["after_sha256"] = new_sha
    report["after_rows"] = ws.max_row - 1
    report["ledger_added"] = len(ledger_rows)
    REPORT_PATH.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[✓] 写入完成！新行数={ws.max_row - 1}，变更记录 +{len(ledger_rows)}（总 {wsl.max_row - 1}），新 sha={new_sha}")


if __name__ == "__main__":
    main()
