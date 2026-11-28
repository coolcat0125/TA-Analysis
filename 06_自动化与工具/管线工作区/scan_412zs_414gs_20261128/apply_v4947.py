# -*- coding: utf-8 -*-
"""v4.9.47 apply：412 正式对齐富化 + 414 公示新增行 → 权威底表。

机制沿用 cr17_011（按列名映射 / 只补空 / SHA 守卫 / 落盘前备份 / 台账·时间表·映射说明联动）。

用法：
  py -3.12 -X utf8 -I apply_v4947.py --check
  py -3.12 -X utf8 -I apply_v4947.py --apply --expect-sha <sha256>
"""
import argparse
import copy
import hashlib
import json
import os
import shutil
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import PatternFill

HERE = Path(__file__).resolve().parent
WB = HERE.parent / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
DRYRUN = HERE.parent / "audit-output" / "v4947_dryrun_412zs_414gs.json"
ARCHIVE = HERE.parent / "archive"

SHEET_MAIN = "NEV公告参数汇总"
SHEET_LEDGER = "变更记录"
SHEET_TIME = "批次时间表"
SHEET_MAP = "字段映射说明"

FILL_NEW = PatternFill("solid", start_color="00C6EFCE")     # 绿＝补充/官方渠道核实补充
FILL_ER = PatternFill("solid", start_color="00DDEBF7")      # 浅蓝＝增程标记

MUST_EMPTY = ("是否减免购置税", "细分市场", "电池能量密度(Wh/kg)", "百公里电耗(kWh/100km)",
              "测试循环", "CLTC续航(km)", "WLTC续航(km)", "续航工况证据",
              "月销量(辆)", "销量数据月份", "销量更新日期", "车系ID")
NEV_STATUS = "未匹配-命名待锚定"

LOG = []


def log(*a):
    line = " ".join(str(x) for x in a)
    LOG.append(line)
    print(line)


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def is_empty(v):
    return v is None or (isinstance(v, str) and v.strip() in ("", "None"))


def batch_norm(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(v)
    s = str(v).strip()
    if s.isdigit():
        return int(s)
    try:
        return int(float(s))
    except Exception:
        return s


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--expect-sha", default=None)
    ap.add_argument("--no-backup", action="store_true")
    args = ap.parse_args()
    if not (args.apply or args.check):
        ap.error("需要 --check 或 --apply")
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    dry = json.load(open(DRYRUN, encoding="utf-8"))
    meta = dry["meta"]
    new_rows, enrich, ledger = dry["new_rows"], dry["enrich"], dry["ledger"]
    wb_sha = sha256(WB)
    log(f"[i] 工作簿 {WB.name}")
    log(f"[i] sha256 = {wb_sha}")
    log(f"[i] dry-run rows={len(new_rows)} enrich={len(enrich)} ledger={len(ledger)} "
        f"qc={len(dry.get('qc_issues', []))}（dry-run 基线 sha={meta.get('workbook_sha256', '?')[:12]}…）")

    if args.apply:
        if not args.expect_sha:
            sys.exit("[FATAL] --apply 必须带 --expect-sha")
        if wb_sha != args.expect_sha:
            sys.exit(f"[FATAL] 工作簿已被并发修改：现 {wb_sha} ≠ 期望 {args.expect_sha}。重新对齐后重跑。")

    wb = openpyxl.load_workbook(WB)
    ws = wb[SHEET_MAIN]
    header = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    idx = {str(h).strip(): i + 1 for i, h in enumerate(header) if h}
    ncol = ws.max_column
    log(f"[i] 主表 {ws.max_row - 1} 数据行 × {ncol} 列")

    existing = {}
    for r in range(2, ws.max_row + 1):
        b = batch_norm(ws.cell(row=r, column=idx["批次"]).value)
        m = str(ws.cell(row=r, column=idx["产品型号"]).value or "").strip()
        existing.setdefault((b, m), []).append(r)

    # ---- 计划校验 ----
    plan_new = []
    for row in new_rows:
        keys = set(row) - set(idx)
        if keys:
            sys.exit(f"[FATAL] dry-run 未知列名：{sorted(keys)}")
        for k in MUST_EMPTY:
            if k in row and not is_empty(row[k]):
                sys.exit(f"[FATAL] {row.get('产品型号')} 试图写口径留空列 {k}")
        if is_empty(row.get("数据来源")):
            sys.exit(f"[FATAL] 新增行缺数据来源：{row.get('产品型号')}")
        cn, gn = row.get("车型名称"), row.get("通用名称")
        if not is_empty(cn) and not is_empty(gn) and str(cn) != str(gn):
            sys.exit(f"[FATAL] 车型名称≠通用名称：{row.get('产品型号')}")
        b = batch_norm(row.get("批次"))
        m = str(row.get("产品型号")).strip()
        if (b, m) in existing:
            log(f"[!] 已存在（幂等跳过）：批次{b} {m}")
            continue
        plan_new.append(row)

    plan_enrich = []
    for e in enrich:
        b = batch_norm(e["批次"])
        m = str(e["产品型号"]).strip()
        hits = existing.get((b, m))
        if not hits:
            sys.exit(f"[FATAL] 富化目标不存在：批次{b} {m}")
        r = hits[0]
        for cname, val in e["cells"].items():
            if cname not in idx:
                sys.exit(f"[FATAL] 富化列未知：{cname}")
            cur = ws.cell(row=r, column=idx[cname]).value
            if not is_empty(cur):
                log(f"[!] 富化目标非空，跳过：批次{b} {m} {cname} 现值={cur!r}")
                continue
            plan_enrich.append((r, cname, val, b, m, e.get("动力类型")))
    log(f"[i] 计划：新增行 {len(plan_new)} / 富化格 {len(plan_enrich)}（原始 {len(enrich)} 条）")

    # 台账序号
    wsl = wb[SHEET_LEDGER]
    mx = 0
    for r in range(2, wsl.max_row + 1):
        v = wsl.cell(row=r, column=1).value
        if isinstance(v, (int, float)):
            mx = max(mx, int(v))
    log(f"[i] 变更记录 {wsl.max_row - 1} 行，最大序号 {mx}")

    if not args.apply:
        log("[i] --check 通过（未写入）。")
        return

    # ---- 备份 ----
    os.makedirs(ARCHIVE, exist_ok=True)
    bak = ARCHIVE / f"v4.9.47_pre-412zs414gs_backup_{datetime.now():%Y%m%d}.xlsx"
    n = 1
    while bak.exists():
        bak = ARCHIVE / f"v4.9.47_pre-412zs414gs_backup_{datetime.now():%Y%m%d}_{n}.xlsx"
        n += 1
    shutil.copy2(WB, bak)
    log(f"[+] 备份 → archive/{bak.name} ({bak.stat().st_size} B, sha={sha256(bak)[:12]})")

    # ---- 写新增行 ----
    r0 = ws.max_row
    seq = mx
    ledger_rows = []
    for i, row in enumerate(plan_new):
        r = r0 + 1 + i
        for cname, val in row.items():
            cell = ws.cell(row=r, column=idx[cname])
            cell.value = val
            cell.fill = copy.copy(FILL_ER if (cname == "是否增程(EREV)" and str(val) == "1") else FILL_NEW)
        if NEV_STATUS and "销量覆盖状态" in idx:
            ws.cell(row=r, column=idx["销量覆盖状态"]).value = NEV_STATUS
        for c in range(1, ncol + 1):
            if ws.cell(row=r, column=c).fill.fill_type is None:
                ws.cell(row=r, column=c).fill = copy.copy(FILL_NEW)
        seq += 1
        b = batch_norm(row.get("批次"))
        ledger_rows.append([seq, b, row.get("产品型号"), row.get("产品名称"), "整行", "公告新增行（414公示）",
                            "(新)", None, f"{row.get('数据来源')}；企业={row.get('企业名称') or ''}；"
                            f"通用={row.get('通用名称') or ''}；销量三列/车系ID留空、销量覆盖状态暂置「{NEV_STATUS}」"])

    # ---- 写富化格 ----
    for (r, cname, val, b, m, pt) in plan_enrich:
        cell = ws.cell(row=r, column=idx[cname])
        cell.value = val
        cell.fill = copy.copy(FILL_NEW)
        seq += 1
        ledger_rows.append([seq, b, m, pt, cname, "官方目录补全（412正式公告·购置税36批）", "(空)", val,
                            "购置税目录第三十六批（412公告附件3·正式）；只补空不覆盖"])

    # ---- 写台账 ----
    rl = wsl.max_row
    for i, lr in enumerate(ledger_rows):
        for j, v in enumerate(lr):
            wsl.cell(row=rl + 1 + i, column=1 + j).value = v

    # ---- 批次时间表：412 原位更新 + 413 缺口登记 + 414 追加 ----
    wst = wb[SHEET_TIME]
    updated_412 = 0
    for r in range(2, wst.max_row + 1):
        if batch_norm(wst.cell(row=r, column=1).value) == 412:
            wst.cell(row=r, column=2).value = "2026-11"
            wst.cell(row=r, column=3).value = "2026-11-17"
            wst.cell(row=r, column=6).value = "官方精确日期(公告)"
            old = str(wst.cell(row=r, column=7).value or "")
            wst.cell(row=r, column=7).value = (
                old + "；2026-11-28 正式公告对齐：公告日期 2026-11-17（EIDC 公告发布页），"
                "58 行公示占位经正式公告 doc1 型号族核对零除名")
            updated_412 += 1
    log(f"[i] 批次时间表：412 行原位更新 {updated_412} 行")
    add_time = [
        [413, None, None, "2026-11", "2026-11-04", "缺口登记（官方公示构件已下线）",
         "413 公示 2026-11-04~11-10（EIDC 通知页后下线，查询列/详情页随之 404）；"
         "车船税93批草稿含 7 条非 414 清单型号推定属本批，待 413 正式公告（预计 2026-12 中旬）入库；"
         "本批乘用车行暂缺，非口径空缺"],
        [414, None, None, "2026-11", "2026-11-25", "公示期官方(2026-11-25~12-01)·公告日期待定",
         "工信部第414批公示 2026-11-25（miit.gov.cn/jgsj/zbys/qcgy 通知页）；查询列 pageId a017cc7e…；"
         "119 行乘用车已入库（公示口径）"],
    ]
    for tr in add_time:
        base = wst.max_row + 1
        for j, v in enumerate(tr):
            wst.cell(row=base, column=1 + j).value = v

    # ---- 字段映射说明 ----
    wsm = wb[SHEET_MAP]
    add_map = [
        ["414批公示（工信部公示详情页＋车船税目录第九十三批拟发布清单）",
         "批次/产品型号/产品商标/企业名称/通用名称/产品名称/产品类型/动力类型/整备/轴距/续航/容量/油耗/电池类型/电机/发动机/车长/电芯·电池包供应商/官方参数页URL",
         "公示查询列列表＋详情页同名字段（车船税93批草稿补 续航/容量/油耗/排量）",
         "v4.9.47：414 批 119 行公示口径入库。稀疏字段仅税目录命中行填写（20/119）；"
         "数值守卫：±/括号标注值拒写（底表 0 先例）；供应商段三形态解析+公司名硬校验；"
         "购置税目录未覆盖公示批，是否减免购置税留空待 414 正式公告"],
        ["购置税目录第三十六批（412公告附件3·正式）",
         "纯电续航里程/电池容量/是否减免购置税",
         "目录逐型号行（含工况标注剥离）",
         "v4.9.47：412 正式公告对齐——58 行公示占位经正式 doc1 型号族核对零除名；只补空 "
         "续航 35 + 容量 32 + 减免购置税 51（409/410 先例口径）；车船税91正式 vs 公示稿逐值一致零订正"],
    ]
    for mr in add_map:
        base = wsm.max_row + 1
        for j, v in enumerate(mr):
            wsm.cell(row=base, column=1 + j).value = v

    wb.save(WB)
    log(f"[+] 保存 → {WB.name}（新 sha {sha256(WB)[:12]}…）")

    # ---- 写后自检 ----
    wb2 = openpyxl.load_workbook(WB, read_only=True, data_only=True)
    ws2 = wb2[SHEET_MAIN]
    n_after = ws2.max_row - 1
    cnt414 = 0
    for r in ws2.iter_rows(min_row=2, values_only=True):
        if batch_norm(r[idx["批次"] - 1]) == 414:
            cnt414 += 1
    ws3 = wb2[SHEET_LEDGER]
    mx2 = 0
    for r in ws3.iter_rows(min_row=2, values_only=True):
        v = r[0]
        if isinstance(v, (int, float)):
            mx2 = max(mx2, int(v))
    log(f"[✓] 写后自检：主表 {n_after} 数据行（写前 {ws.max_row - 1}，净增 {n_after - (ws.max_row - 1)}）；"
        f"414 行 {cnt414}；变更记录最大序号 {mx2}")
    wb2.close()


if __name__ == "__main__":
    main()
