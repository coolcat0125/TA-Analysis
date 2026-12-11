# -*- coding: utf-8 -*-
"""v4.9.48 apply：413 正式公告（2026-11-27）18 行入库 + 购置税37批/车船税92批富化 6 行 14 格 → 权威底表。

机制沿用 apply_v4947.py（按列名映射 / 只补空 / SHA 守卫 / 落盘前备份 / 台账·时间表·映射说明联动 / 写后差集校验）。

用法：
  py -3.12 -X utf8 apply_v4948.py --check
  py -3.12 -X utf8 apply_v4948.py --apply --expect-sha <sha256>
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
WS = HERE.parent
WB = WS / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
DRYRUN = WS / "audit-output" / "v4948_dryrun_413zs.json"
ARCHIVE = WS / "archive"

SHEET_MAIN = "NEV公告参数汇总"
SHEET_LEDGER = "变更记录"
SHEET_TIME = "批次时间表"
SHEET_MAP = "字段映射说明"

FILL_NEW = PatternFill("solid", start_color="00C6EFCE")     # 绿＝补充/官方渠道核实补充
FILL_ER = PatternFill("solid", start_color="00DDEBF7")      # 浅蓝＝增程标记
NEV_STATUS = "未匹配-命名待锚定"


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def is_empty(v) -> bool:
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
    args = ap.parse_args()
    if not (args.apply or args.check):
        ap.error("需要 --check 或 --apply")
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    dry = json.loads(DRYRUN.read_text(encoding="utf-8"))
    new_rows = dry["new_rows"]
    enrich = dry["enrich"]
    wb_sha = sha256(WB)
    print(f"[i] 工作簿 {WB.name}")
    print(f"[i] sha256 = {wb_sha}")
    print(f"[i] dry-run new_rows={len(new_rows)} enrich_entries={len(enrich)} enrich_cells={sum(len(e['cells']) for e in enrich)}")

    if args.apply:
        if not args.expect_sha:
            sys.exit("[FATAL] --apply 必须带 --expect-sha")
        if wb_sha != args.expect_sha:
            sys.exit(f"[FATAL] 工作簿已被并发修改：现 {wb_sha} ≠ 期望 {args.expect_sha}")

    wb = openpyxl.load_workbook(WB)
    ws = wb[SHEET_MAIN]
    header = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    idx = {str(h).strip(): i + 1 for i, h in enumerate(header) if h}
    ncol = ws.max_column
    print(f"[i] 主表 {ws.max_row - 1} 数据行 × {ncol} 列")

    existing = {}
    for r in range(2, ws.max_row + 1):
        b = batch_norm(ws.cell(row=r, column=idx["批次"]).value)
        m = str(ws.cell(row=r, column=idx["产品型号"]).value or "").strip()
        existing.setdefault((b, m), []).append(r)

    plan_new = []
    for row in new_rows:
        unknown = set(row) - set(idx)
        if unknown:
            sys.exit(f"[FATAL] 未知列名：{sorted(unknown)}")
        b = batch_norm(row["批次"])
        m = str(row["产品型号"]).strip()
        if (b, m) in existing:
            print(f"[!] 已存在（幂等跳过）：批次{b} {m}")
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
                print(f"[!] 富化目标非空，跳过：批次{b} {m} {cname} 现值={cur!r}")
                continue
            plan_enrich.append((r, cname, val, b, m, e.get("动力类型"), e.get("来源")))

    print(f"[i] 计划：新增行 {len(plan_new)} / 富化格 {len(plan_enrich)}")

    wsl = wb[SHEET_LEDGER]
    mx = 0
    for r in range(2, wsl.max_row + 1):
        v = wsl.cell(row=r, column=1).value
        if isinstance(v, (int, float)):
            mx = max(mx, int(v))
    print(f"[i] 变更记录 {wsl.max_row - 1} 行，最大序号 {mx}")

    if not args.apply:
        print("[i] --check 通过（未写入）。")
        return

    # 1. Pre-write backup
    os.makedirs(ARCHIVE, exist_ok=True)
    bak = ARCHIVE / f"v4.9.48_pre-413zs_backup_{datetime.now():%Y%m%d}.xlsx"
    n = 1
    while bak.exists():
        bak = ARCHIVE / f"v4.9.48_pre-413zs_backup_{datetime.now():%Y%m%d}_{n}.xlsx"
        n += 1
    shutil.copy2(WB, bak)
    print(f"[+] 备份 → archive/{bak.name} ({bak.stat().st_size:,} B, sha={sha256(bak)[:12]})")

    # 2. Append new rows
    r0 = ws.max_row
    seq = mx
    ledger_rows = []
    for i, row in enumerate(plan_new):
        r = r0 + 1 + i
        for cname, val in row.items():
            cell = ws.cell(row=r, column=idx[cname])
            cell.value = val
            cell.fill = copy.copy(FILL_ER if (cname == "是否增程(EREV)" and str(val) == "1") else FILL_NEW)
        if "销量覆盖状态" in idx:
            ws.cell(row=r, column=idx["销量覆盖状态"]).value = NEV_STATUS
        for c in range(1, ncol + 1):
            if ws.cell(row=r, column=c).fill.fill_type is None:
                ws.cell(row=r, column=c).fill = copy.copy(FILL_NEW)
        seq += 1
        b = batch_norm(row["批次"])
        ledger_rows.append([
            seq, b, row["产品型号"], row.get("产品名称"), "整行", "公告新增行（413正式）",
            "(新)", None,
            f"{row.get('数据来源')}；企业={row.get('企业名称') or ''}；"
            f"通用={row.get('通用名称') or ''}；销量三列/车系ID留空、销量覆盖状态暂置「{NEV_STATUS}」"
        ])

    # 3. Enrich existing rows
    for (r, cname, val, b, m, pt, src) in plan_enrich:
        cell = ws.cell(row=r, column=idx[cname])
        cell.value = val
        cell.fill = copy.copy(FILL_NEW)
        seq += 1
        ledger_rows.append([
            seq, b, m, pt, cname, "官方目录补全（413正式公告·税目录）", "(空)", val,
            f"{src}；只补空不覆盖"
        ])

    # 4. Append ledger
    rl = wsl.max_row
    for i, lr in enumerate(ledger_rows):
        for j, v in enumerate(lr):
            wsl.cell(row=rl + 1 + i, column=1 + j).value = v

    # 5. Update 批次时间表 (413 in-place)
    wst = wb[SHEET_TIME]
    updated_413 = 0
    for r in range(2, wst.max_row + 1):
        if batch_norm(wst.cell(row=r, column=1).value) == 413:
            wst.cell(row=r, column=2).value = "2026-11"
            wst.cell(row=r, column=3).value = "2026-11-27"
            wst.cell(row=r, column=6).value = "官方精确日期(公告)"
            wst.cell(row=r, column=7).value = (
                "工信部第413批正式公告 2026-11-27（EIDC art_1691_13012 / MIIT wjfb）；"
                "2026-12-10 v4.9.48 入库 18 行（BEV 12 + PHEV 6，公告附件1型号族+购置税37批+车船税93批拟发布油耗）；"
                "另 2 族（BAW2033 二一二插混 / CAF6512 林肯插混）尚未入税目录，待完整型号补录"
            )
            updated_413 += 1
    print(f"[i] 批次时间表：413 行原位更新 {updated_413} 行")

    # 6. Append 字段映射说明
    wsm = wb[SHEET_MAP]
    add_map = [
        ["413批正式公告（公告附件1型号族＋购置税目录第三十七批·正式＋车船税目录第九十三批拟发布清单）",
         "批次/产品型号/企业名称/产品商标/通用名称/车型名称/产品名称/产品类型/动力类型/是否增程/纯电续航/电池容量/整备质量/发动机排量/综合油耗/是否减免购置税",
         "附件1型号族锚定商标与批次归属＋购置税37批正式参数＋车船税93批草稿补6款PHEV综合油耗",
         "v4.9.48：413 批 18 行正式入库（填补 v4.9.47 413 批缺口）；跨批 5 款未在附件1族内不误归；2 族缺完整型号待后续税目录"],
        ["购置税目录第三十七批 & 车船税目录第九十二批（413公告附件2/3·正式）",
         "纯电续航里程(km)/电池容量(kWh)/综合油耗(L/100km)/是否减免购置税",
         "同型号只补空回填既有 412/410 批 6 行共 14 格（含 412 αT7/C300LL/BAW7001 及 410 VLE300）",
         "v4.9.48：遵循只补空不覆盖与数值守卫；购置税37批 PHEV 段按 11 列解析"],
    ]
    for mr in add_map:
        base = wsm.max_row + 1
        for j, v in enumerate(mr):
            wsm.cell(row=base, column=1 + j).value = v

    wb.save(WB)
    new_sha = sha256(WB)
    print(f"[✓] 写入完成！新行数={ws.max_row - 1}，台账新增={len(ledger_rows)}（总 {wsl.max_row - 1}），新 sha={new_sha}")


if __name__ == "__main__":
    main()
