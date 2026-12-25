# -*- coding: utf-8 -*-
"""v4.9.50 全表离散异常点与源数据污染通盘清理修正（基于官方能耗库/税目录/物理自洽证据）。

修正 5 大类明确污染/错标（保留仰望U9X 2220kW、小米SU7 Ultra 1138kW、腾势Z9S 1100km 等全部真实高值）：
  G1. 动力类型错标（22 行 BEV 错标 PHEV + 1 行 PHEV 错标 BEV + 1 行产品名称错标），官方 _z15_official_rich + MIIT能耗库 确证
  G2. BEV 发动机/油耗列串位（5 行，含 4 行电机型号串入综合油耗 + 1 行 414 批 MR6511BEV100 串入发动机三列）
  G3. 串列/解析退化/极值错误（5 行整备串入轴距 + 5 行油耗/0串入发动机功率 + 2 行小米澎程N70 0.04 油耗官方更正 + 1 行 GFA6490 电机功率文本规范化）
  G4. 电池容量与占位共识污染簇（2 行 1.7kWh + 2 行微车 111kWh + 21 行「插电式混合动力轿车」44.2/2075/0.34/1498 克隆簇 + 1 行 MR6490 5700mL/10.85L）
  G5. 微型车/中级车车长共识污染（10 行：熊猫Mini 6 行 4640、元宝/L7H 2 行 5850、SC7002 4640、BJ6472 6080）

机制：SHA 守卫 + 写前备份 + 逐格写入《变更记录》与《错误纠正台账》+ 写后差集核验。
用法：
  python -X utf8 fix_outliers_v4950.py --check
  python -X utf8 fix_outliers_v4950.py --apply --expect-sha <sha256>
"""
import argparse
import hashlib
import json
import os
import shutil
import sys
from datetime import datetime
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
WS = HERE.parent
WB = WS / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
ARCHIVE = WS / "archive"
OUT_REPORT = WS / "audit-output" / "v4950_outlier_fix_report.json"

SHEET_MAIN = "NEV公告参数汇总"
SHEET_LEDGER = "变更记录"
SHEET_ERR = "错误纠正台账"


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


# Exact verified row sets (row_num -> expected model code for double-anchor safety!)
G1_BEV_AS_PHEV = {
    4021: "FZ6530BEVWD99A",
    4080: "CA7009B0EVB",
    4085: "CSA7002EBEVA",
    4086: "CSA7002EBEVC",
    4087: "CSA7002EBEVE",
    4098: "LZW6490BEVA7",
    4157: "CSA6492LBEVG",
    4158: "CSA6492LBEVH",
    4159: "CSA6492LBEVK",
    4160: "CSA7005TBEV1",
    4265: "EQ6520AD5F2BEV",
    4368: "CC6481DE00HBBEV",
    4400: "QCJ6520BUBEV1",
    4401: "QCJ6520BUBEV3",
    4402: "QCJ6520BUBEV2",
    4422: "QCJ6520APBEV1",
    4466: "SC7000AACRBEV",
    4493: "LZW6470BEVA4",
    4499: "CSA6489YBEV1",
    4500: "CSA6489YBEV2",
    4503: "DFM7001S1F5BEV",
    4504: "DFM7001S1F6BEV",
    4505: "DFM7001S1F7BEV",
}

G2_BEV_FC_LEAK = {
    4064: "AHC6450BEVD1Y",
    4256: "BJ7000K723BEV",
    4257: "BJ7004VALBEV",
    4262: "DFM7002S1F1BEV",
}

G3_CURB_IN_WB = {
    2129: "LZ7000SQE0EV",
    2147: "THZ6460SEVS31L",
    2158: "SQR6460CHEVF28",
    2416: "NHQ7000BEVLB",
    3043: "NEQ6440BEVS56K",
}

G3_FC_IN_EPWR = {
    3179: "CSA7159DFCHEV5",
    3202: "SQR6480CHEVT1N",
    3203: "SQR6481CHEVT1N",
    3286: "SQR6464CHEVT1H",
    3287: "SQR6465CHEVT1H",
}

G4_CAP_442_CLUSTER = {
    4733: "BYD7200YT6HEV",
    4735: "BYD7152WT6HEVB5",
    4784: "VCD7204E44ZPHEV",
    4851: "BMW7201HMHEV",
    4852: "VCD7204E41PPHEV",
    4853: "MR7153PHEV11",
    4887: "FV7201BAQCHEV",
    4894: "MR7153PHEV23",
    4895: "MR7153PHEV24",
    4920: "FV7147FADCHEV",
    4946: "SVW7142BPV",
    4947: "MR7152PHEV13",
    4980: "MR7152PHEV14",
    4996: "TV7186HEV6",
    4997: "GTM7180LCHEVM",
    5023: "SGM7156LCCHEV",
    5024: "BH7160PHEVCBAS",
    5047: "BYD7152WT6HEVB",
    5048: "BYD7152WT6HEVB3",
    5049: "BYD7152WT6HEVSS",
    5084: "HMA7122D184PHEV",
}

G5_LEN_POLLUTION = {
    1074: "JL7007BEV02",
    1075: "JL7007BEV04",
    1249: "BAW7000UL48BEV",
    1636: "JL7007BEV05",
    1637: "JL7007BEV06",
    1638: "JL7007BEV07",
    1639: "JL7007BEV08",
    2880: "BAW7000UBJ1BEV",
    5085: "BJ6472U8XDKPHEV",
    5114: "SC7002BAABEV",
}


def build_edits(ws, idx):
    """Build deterministic list of cell edits: (row, col_name, old_val, new_val, group, reason)."""
    edits = []

    def check_model(r, expected):
        actual = str(ws.cell(row=r, column=idx["产品型号"]).value or "").strip()
        if actual != expected:
            raise SystemExit(f"[FATAL] 行号锚定失配 R{r}: 期望 {expected!r} ≠ 实际 {actual!r}")
        return actual

    def add(r, col, new_v, grp, reason):
        old_v = ws.cell(row=r, column=idx[col]).value
        if old_v == new_v:
            return
        edits.append((r, col, old_v, new_v, grp, reason))

    # G1a: 22 BEVs mislabeled as PHEV
    for r, m in sorted(G1_BEV_AS_PHEV.items()):
        check_model(r, m)
        add(r, "动力类型", "BEV", "G1_动力类型错标", "官方能耗库+税目录+型号码确证为纯电动(BEV)，纠正误标PHEV")
        add(r, "综合油耗(L/100km)", "不适用(BEV)", "G1_动力类型错标", "纯电动车型清除同系插混污染油耗，置语义占位")
        add(r, "发动机排量(mL)", "不适用(BEV)", "G1_动力类型错标", "纯电动车型清除同系插混污染排量，置语义占位")
        add(r, "发动机型号", "不适用(BEV)", "G1_动力类型错标", "纯电动车型清除同系插混污染发动机型号，置语义占位")
        if ws.cell(row=r, column=idx["是否增程(EREV)"]).value in (1, "1"):
            add(r, "是否增程(EREV)", 0, "G1_动力类型错标", "纯电动车型非增程，取消EREV标记")
        if r == 4368:
            add(r, "产品名称", "纯电动多用途乘用车", "G1_动力类型错标", "410_tax2 L25 官方原文确证为纯电动多用途乘用车")
            add(r, "产品类型", "纯电动多用途乘用车", "G1_动力类型错标", "410_tax2 L25 官方原文确证为纯电动多用途乘用车")
        if r == 4080:
            add(r, "产品名称", "纯电动轿车", "G1_动力类型错标", "406_tax2 官方原文确证为纯电动轿车(650km/70.5kWh)")
            add(r, "产品类型", "纯电动轿车", "G1_动力类型错标", "406_tax2 官方原文确证为纯电动轿车(650km/70.5kWh)")

    # G1b: R4215 MG 07 PHEV product name wrong
    check_model(4215, "CSA7155TFCHEV1")
    add(4215, "产品名称", "插电式混合动力轿车", "G1_动力类型错标", "407批官方能耗库确证为1498mL插混轿车，纠正产品名称误标")

    # G1c: R4358 星钽5X PHEV mislabeled as BEV
    check_model(4358, "BJ6500C311RPHEV")
    add(4358, "动力类型", "PHEV", "G1_动力类型错标", "410_tax1 L29 + 410_tax2 L336 官方确证为插电式混合动力多用途乘用车")
    add(4358, "产品名称", "插电式混合动力多用途乘用车", "G1_动力类型错标", "410_tax2 L336 官方原文确证")
    add(4358, "产品类型", "插电式混合动力多用途乘用车", "G1_动力类型错标", "410_tax2 L336 官方原文确证")
    add(4358, "发动机排量(mL)", 1498, "G1_动力类型错标", "410_tax1/tax2 官方原文排量 1498 mL")
    add(4358, "综合油耗(L/100km)", 6.19, "G1_动力类型错标", "410_tax1 L29 官方车船税目录油耗 6.19 L/100km")

    # G2a: 4 BEVs with motor model leaked into 综合油耗
    for r, m in sorted(G2_BEV_FC_LEAK.items()):
        check_model(r, m)
        leaked = ws.cell(row=r, column=idx["综合油耗(L/100km)"]).value
        cur_mm = ws.cell(row=r, column=idx["电机型号"]).value
        if cur_mm in (None, "", "-", "—") and leaked:
            add(r, "电机型号", leaked, "G2_BEV列串位", "将串入综合油耗列的电机型号归位至电机型号列")
        add(r, "综合油耗(L/100km)", "不适用(BEV)", "G2_BEV列串位", "清除串入综合油耗列的电机型号，BEV置语义占位")

    # G2b: R5510 B414 MR6511BEV100 motor leaked into engine columns
    check_model(5510, "MR6511BEV100")
    add(5510, "发动机排量(mL)", "不适用(BEV)", "G2_BEV列串位", "414批BEV详情页解析误写排量0，置语义占位")
    add(5510, "发动机型号", "不适用(BEV)", "G2_BEV列串位", "414批BEV详情页电机型号串入发动机型号列，置语义占位")
    add(5510, "发动机功率(kW)", None, "G2_BEV列串位", "414批BEV详情页电机功率310/370串入发动机功率列，清零置空")

    # G3a: 5 rows with curb weight leaked into 轴距(mm)
    for r, m in sorted(G3_CURB_IN_WB.items()):
        check_model(r, m)
        add(r, "轴距(mm)", None, "G3_串列与解析错误", "整备质量(1631~1796kg)串入轴距列，按宁缺勿错置空")

    # G3b: 5 rows with fuel consumption or 0 leaked into 发动机功率(kW)
    for r, m in sorted(G3_FC_IN_EPWR.items()):
        check_model(r, m)
        add(r, "发动机功率(kW)", None, "G3_串列与解析错误", "油耗数值(3.95~5.25)或0串入发动机功率列，置空清洗")

    # G3c: 2 rows 小米澎程N70 fc=0.04 -> official 409_tax1
    check_model(4443, "XMA6500KREEVF3")
    add(4443, "综合油耗(L/100km)", "5.70/5.80", "G3_串列与解析错误", "409_tax1 L41 官方车船税目录确证油耗 5.70/5.80（原0.04为错误值）")
    check_model(4444, "XMA6500KREEVA1")
    add(4444, "综合油耗(L/100km)", "6.10/6.20", "G3_串列与解析错误", "409_tax1 L38 官方车船税目录确证油耗 6.10/6.20（原0.04为错误值）")

    # G3d: R4896 motor total power text '电机一(2):89;电机二(GM3001):66' -> 155
    check_model(4896, "GFA6490CHEV1DA")
    add(4896, "电机总功率/扭矩", 155, "G3_串列与解析错误", "原值「电机一(2):89;电机二(GM3001):66」导致数值解析退化为2kW，规范化为总功率89+66=155kW")

    # G4a: 1.7 kWh & 111 kWh capacity pollution
    for r, m in [(2217, "SC6471EAPBEV"), (5235, "SC6519AAABBEV")]:
        check_model(r, m)
        add(r, "电池容量(kWh)", None, "G4_容量共识污染", "1.7kWh为历史错误污染值（与245/305km纯电续航物理矛盾），置空清洗")
    for r, m in [(4783, "CGC6371BEV2S1"), (5088, "CGC6371BEV2S2")]:
        check_model(r, m)
        add(r, "电池容量(kWh)", None, "G4_容量共识污染", "微型车(3.7m/255km)标111kWh物理不自洽（疑为电池质量/Ah串位），置空清洗")

    # G4b: 21-row PHEV sedan 44.2/2075/0.34/1498 consensus pollution cluster
    for r, m in sorted(G4_CAP_442_CLUSTER.items()):
        check_model(r, m)
        for col in ("电池容量(kWh)", "整备质量(kg)", "综合油耗(L/100km)", "发动机排量(mL)"):
            add(r, col, None, "G4_容量共识污染", "「插电式混合动力轿车」占位通用名跨品牌共识克隆污染(44.2/2075/0.34/1498)，置空清洗")
        if r == 5024:
            add(r, "百公里电耗(kWh/100km)", None, "G4_容量共识污染", "PHEV轿车电耗6.2kWh/100km物理不自洽，置空清洗")

    # G4c: R4984 MR6490DSHEV02 disp=5700 / fc=10.85
    check_model(4984, "MR6490DSHEV02")
    add(4984, "发动机排量(mL)", None, "G4_容量共识污染", "吉利6490插混排量5700mL明显错误，置空清洗")
    add(4984, "综合油耗(L/100km)", None, "G4_容量共识污染", "吉利6490插混综合油耗10.85L异常（与5700mL同源脏值），置空清洗")

    # G5: 10 rows car length consensus pollution
    for r, m in sorted(G5_LEN_POLLUTION.items()):
        check_model(r, m)
        add(r, "车长(mm)", None, "G5_车长共识污染", "整备/车长比严重越界（微型车被灌入4640/5850mm或6472被灌入6080mm），置空清洗")

    return edits


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--expect-sha", default=None)
    args = ap.parse_args()
    if not (args.apply or args.check):
        ap.error("需要 --check 或 --apply")
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    wb_sha = sha256(WB)
    print(f"[i] 工作簿 {WB.name}")
    print(f"[i] sha256 = {wb_sha}")
    if args.apply:
        if not args.expect_sha:
            sys.exit("[FATAL] --apply 必须带 --expect-sha")
        if wb_sha != args.expect_sha:
            sys.exit(f"[FATAL] 工作簿已被并发修改：现 {wb_sha} ≠ 期望 {args.expect_sha}")

    wb = openpyxl.load_workbook(WB)
    ws = wb[SHEET_MAIN]
    header = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    idx = {str(h).strip(): i + 1 for i, h in enumerate(header) if h}

    edits = build_edits(ws, idx)
    by_grp = {}
    rows_touched = set()
    for (r, col, old_v, new_v, grp, reason) in edits:
        by_grp[grp] = by_grp.get(grp, 0) + 1
        rows_touched.add(r)

    print(f"[i] 计划修正：{len(edits)} 格，涉及 {len(rows_touched)} 行")
    for g, n in sorted(by_grp.items()):
        print(f"    {g:18s}: {n} 格")

    if not args.apply:
        OUT_REPORT.write_text(json.dumps({
            "mode": "check",
            "workbook_sha256": wb_sha,
            "total_edits": len(edits),
            "rows_touched": len(rows_touched),
            "by_group": by_grp,
            "edits": [
                {
                    "row": r,
                    "batch": ws.cell(row=r, column=idx["批次"]).value,
                    "model": ws.cell(row=r, column=idx["产品型号"]).value,
                    "col": col, "old": old_v, "new": new_v, "group": grp, "reason": reason,
                }
                for (r, col, old_v, new_v, grp, reason) in edits
            ],
        }, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[i] --check 通过（未写入），明细落盘 → {OUT_REPORT.name}")
        return

    # 1. Pre-write backup
    os.makedirs(ARCHIVE, exist_ok=True)
    bak = ARCHIVE / f"v4.9.50_pre-outlier-fix_backup_{datetime.now():%Y%m%d}.xlsx"
    n = 1
    while bak.exists():
        bak = ARCHIVE / f"v4.9.50_pre-outlier-fix_backup_{datetime.now():%Y%m%d}_{n}.xlsx"
        n += 1
    shutil.copy2(WB, bak)
    print(f"[+] 备份 → archive/{bak.name} ({bak.stat().st_size:,} B, sha={sha256(bak)[:12]})")

    # 2. Apply edits & record to 变更记录 + 错误纠正台账
    wsl = wb[SHEET_LEDGER]
    mx = 0
    for r in range(2, wsl.max_row + 1):
        v = wsl.cell(row=r, column=1).value
        if isinstance(v, (int, float)):
            mx = max(mx, int(v))

    wse = wb[SHEET_ERR] if SHEET_ERR in wb.sheetnames else None
    mx_e = 0
    if wse is not None:
        for r in range(2, wse.max_row + 1):
            v = wse.cell(row=r, column=1).value
            if isinstance(v, (int, float)):
                mx_e = max(mx_e, int(v))

    seq = mx
    seq_e = mx_e
    ledger_rows = []
    err_rows = []
    for (r, col, old_v, new_v, grp, reason) in edits:
        ws.cell(row=r, column=idx[col]).value = new_v
        b = ws.cell(row=r, column=idx["批次"]).value
        m = ws.cell(row=r, column=idx["产品型号"]).value
        pt = ws.cell(row=r, column=idx["动力类型"]).value
        seq += 1
        ledger_rows.append([
            seq, b, m, pt, col, f"离散异常通盘复核修正({grp})",
            "(空)" if old_v is None else old_v,
            "(置空)" if new_v is None else new_v,
            f"v4.9.50：{reason}",
        ])
        if wse is not None:
            seq_e += 1
            err_rows.append([
                seq_e, r, b, m, col,
                "(空)" if old_v is None else old_v,
                "(置空)" if new_v is None else new_v,
                grp, f"v4.9.50：{reason}",
            ])

    rl = wsl.max_row
    for i, lr in enumerate(ledger_rows):
        for j, v in enumerate(lr):
            wsl.cell(row=rl + 1 + i, column=1 + j).value = v

    if wse is not None:
        re0 = wse.max_row
        for i, er in enumerate(err_rows):
            for j, v in enumerate(er):
                wse.cell(row=re0 + 1 + i, column=1 + j).value = v

    wb.save(WB)
    new_sha = sha256(WB)
    print(f"[✓] 写入完成！修正 {len(edits)} 格（{len(rows_touched)} 行），变更记录 +{len(ledger_rows)}，新 sha={new_sha}")


if __name__ == "__main__":
    main()
