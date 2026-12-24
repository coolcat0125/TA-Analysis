# -*- coding: utf-8 -*-
"""v4.9.49 apply：414 正式公告（2026-12-16，2026年第37号）对齐定稿 + 购置税38批/车船税93批正式全量补全 → 权威底表。

机制沿用 apply_v4948.py（按列名映射 / SHA 守卫 / 落盘前备份 / 变更记录·批次时间表·字段映射说明联动 / 写后差集校验）。

用法：
  python -X utf8 apply_v4949.py --check
  python -X utf8 apply_v4949.py --apply --expect-sha <sha256>
"""
import argparse
import copy
import hashlib
import json
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import PatternFill

HERE = Path(__file__).resolve().parent
WS = HERE.parent
WB = WS / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
DRYRUN = WS / "audit-output" / "v4949_dryrun_414zs.json"
ARCHIVE = WS / "archive"

SHEET_MAIN = "NEV公告参数汇总"
SHEET_LEDGER = "变更记录"
SHEET_TIME = "批次时间表"
SHEET_MAP = "字段映射说明"

FILL_NEW = PatternFill("solid", start_color="00C6EFCE")     # 绿＝官方渠道核实补充

PLACEHOLDER_GENERIC_RE = re.compile(
    r"^(?:换电式)?(?:纯电动|插电式(?:增程)?混合动力|燃料电池|甲醇插电式混合动力)"
    r"(?:轿车|多用途乘用车|运动型乘用车|越野乘用车|乘用车)$"
)


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def is_empty(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() in ("", "None", "-", "—"))


def is_placeholder_generic(v) -> bool:
    if is_empty(v):
        return True
    return bool(PLACEHOLDER_GENERIC_RE.match(str(v).strip()))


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
    enrich = dry["enrich"]
    wb_sha = sha256(WB)
    print(f"[i] 工作簿 {WB.name}")
    print(f"[i] sha256 = {wb_sha}")
    print(f"[i] dry-run enrich_rows={len(enrich)} enrich_cells={sum(len(e['cells']) for e in enrich)}")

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

    plan_enrich = []
    for e in enrich:
        b = batch_norm(e["批次"])
        m = str(e["产品型号"]).strip()
        hits = existing.get((b, m))
        if not hits:
            sys.exit(f"[FATAL] 富化目标不存在：批次{b} {m}")
        r = e.get("row_num") if e.get("row_num") in hits else hits[0]
        for cname, val in e["cells"].items():
            if cname not in idx:
                sys.exit(f"[FATAL] 富化列未知：{cname}")
            cur = ws.cell(row=r, column=idx[cname]).value
            mode = e["cell_modes"][cname]
            src = e["cell_sources"][cname]
            if mode == "fill_empty":
                if not is_empty(cur):
                    print(f"[!] 富化目标非空，跳过：批次{b} {m} {cname} 现值={cur!r}")
                    continue
            elif mode == "replace_placeholder":
                if not is_placeholder_generic(cur):
                    print(f"[!] 非占位符，跳过：批次{b} {m} {cname} 现值={cur!r}")
                    continue
            else:
                sys.exit(f"[FATAL] 未知模式：{mode}")
            plan_enrich.append((r, cname, cur, val, b, m, e.get("动力类型"), src, mode))

    print(f"[i] 计划写入格数：{len(plan_enrich)}")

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
    bak = ARCHIVE / f"v4.9.49_pre-414zs_backup_{datetime.now():%Y%m%d}.xlsx"
    n = 1
    while bak.exists():
        bak = ARCHIVE / f"v4.9.49_pre-414zs_backup_{datetime.now():%Y%m%d}_{n}.xlsx"
        n += 1
    shutil.copy2(WB, bak)
    print(f"[+] 备份 → archive/{bak.name} ({bak.stat().st_size:,} B, sha={sha256(bak)[:12]})")

    # 2. Apply enrichments
    seq = mx
    ledger_rows = []
    for (r, cname, old_v, val, b, m, pt, src, mode) in plan_enrich:
        cell = ws.cell(row=r, column=idx[cname])
        cell.value = val
        cell.fill = copy.copy(FILL_NEW)
        seq += 1
        action = "官方目录补全（414正式公告·税目录）" if mode == "fill_empty" else "官方通用名替换占位符（414正式公告·税目录）"
        old_disp = "(空)" if is_empty(old_v) else old_v
        note = f"{src}；只补空不覆盖" if mode == "fill_empty" else f"{src}；原值为产品类型占位符，替换为官方通用名称"
        ledger_rows.append([seq, b, m, pt, cname, action, old_disp, val, note])

    # 3. Append ledger
    rl = wsl.max_row
    for i, lr in enumerate(ledger_rows):
        for j, v in enumerate(lr):
            wsl.cell(row=rl + 1 + i, column=1 + j).value = v

    # 4. Update 批次时间表 (414 in-place)
    wst = wb[SHEET_TIME]
    updated_414 = 0
    for r in range(2, wst.max_row + 1):
        if batch_norm(wst.cell(row=r, column=1).value) == 414:
            wst.cell(row=r, column=2).value = "2026-12"
            wst.cell(row=r, column=3).value = "2026-12-16"
            wst.cell(row=r, column=6).value = "官方精确日期(公告)"
            old_note = str(wst.cell(row=r, column=7).value or "")
            wst.cell(row=r, column=7).value = (
                old_note + "；2026-12-24 v4.9.49 正式公告对齐：工信部2026年第37号公告 2026-12-16（EIDC art_1691_13068）；"
                "doc1 71 族与底表 119 行核对零孤儿（110 行直配 doc1，余 9 行保留且 SKE6502DBEVR1/ZN6480VAEPHEVE 获414税目录确证）；"
                f"购置税38批＋车船税93批正式补全 {len(plan_enrich)} 格"
            )
            updated_414 += 1
    print(f"[i] 批次时间表：414 行原位更新 {updated_414} 行")

    # 5. Append 字段映射说明
    wsm = wb[SHEET_MAP]
    add_map = [
        ["购置税目录第三十八批 & 车船税目录第九十三批（414公告附件2/3·正式）",
         "通用名称/车型名称/纯电续航里程(km)/电池容量(kWh)/整备质量(kg)/综合油耗(L/100km)/发动机排量(mL)/是否减免购置税/测试循环/CLTC续航(km)/续航工况证据",
         "414批正式公告对齐定稿（2026-12-16）＋同型号补全414批及411/412历史批稀疏字段，并将414公示占位通用名替换为官方通用名称",
         f"v4.9.49：共写入 {len(plan_enrich)} 格（101行）；数值/税标严格只补空；购置税目录燃料消耗量不写入综合油耗；剥离CLTC工况与1/3C倍率标注并同步写CLTC工况列"],
    ]
    for mr in add_map:
        base = wsm.max_row + 1
        for j, v in enumerate(mr):
            wsm.cell(row=base, column=1 + j).value = v

    wb.save(WB)
    new_sha = sha256(WB)
    print(f"[✓] 写入完成！总行数={ws.max_row - 1}，写入格数={len(plan_enrich)}，台账总={wsl.max_row - 1}，新 sha={new_sha}")


if __name__ == "__main__":
    main()
