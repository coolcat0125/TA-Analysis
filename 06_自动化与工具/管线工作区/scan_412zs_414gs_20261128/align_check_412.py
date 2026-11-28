# -*- coding: utf-8 -*-
"""412 正式公告对齐核对（只读，不写库）：
  1) 底表 412 公示占位 58 行 ↔ 正式 doc1 34 族 前缀匹配（除名/孤儿检测）
  2) 购置税36批 对 412 行稀疏字段的富化覆盖量化
  3) 车船税91正式 与底表现值逐值核对（公示稿→正式稿一致性）
"""
import json
import re
import sys
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
WB = HERE.parent / "NEV公告参数汇总表_合并版（341~412批）.xlsx"


def norm(m):
    return re.sub(r"\s+", "", str(m or "")).upper()


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    fam = json.load(open(DATA / "rows_412_official_families.json", encoding="utf-8"))
    pur = json.load(open(DATA / "purchase_412.json", encoding="utf-8"))
    taxf = json.load(open(DATA / "tax_412_final.json", encoding="utf-8"))

    wb = openpyxl.load_workbook(WB, read_only=True, data_only=True)
    ws = wb["NEV公告参数汇总"]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    hdr = [str(c.value).strip() if c.value else None for c in next(ws.iter_rows(min_row=1, max_row=1))]
    mc, bc = hdr.index("产品型号"), hdr.index("批次")
    r412 = [r for r in rows if r[bc] == 412]
    print("412 rows in base:", len(r412))

    families = [norm(f["型号族"]) for f in fam]
    unmatched = []
    for r in r412:
        m = norm(r[mc])
        hit = next((f for f in families if m.startswith(f) or f.startswith(m)), None)
        if not hit:
            unmatched.append((r[bc], r[mc]))
    print("412 base models NOT matched by formal doc1 families:", len(unmatched))
    for u in unmatched:
        print("   ", u)

    base_models = {norm(r[mc]) for r in r412}
    orphan_fams = []
    for f, rec in zip(families, fam):
        if not any(m.startswith(f) or f.startswith(m) for m in base_models):
            orphan_fams.append((f, rec["产品名称"], rec["企业名称"]))
    print("formal families with NO base row:", len(orphan_fams))
    for o in orphan_fams:
        print("   ", o)

    pur_idx = {norm(p["产品型号"]): p for p in pur}
    tax_idx = {norm(t["产品型号"]): t for t in taxf}
    cols = {h: i for i, h in enumerate(hdr)}
    for col in ("纯电续航里程(km)", "电池容量(kWh)", "整备质量(kg)"):
        empty = [r for r in r412 if r[cols[col]] in (None, "")]
        hits = [r for r in empty if norm(r[mc]) in pur_idx]
        print(f"{col}: empty {len(empty)} / purchase36 would fill {len(hits)}")

    tax_matches = [r for r in r412 if norm(r[mc]) in tax_idx]
    print("412 rows matched by vessel91 final:", len(tax_matches))
    # value comparison: 纯电续航/容量/油耗/排量 vs base current
    diff = 0
    for r in tax_matches:
        t = tax_idx[norm(r[mc])]
        for bcol, tcol in (("纯电续航里程(km)", "纯电续航里程(km)"),
                           ("电池容量(kWh)", "电池容量(kWh)"),
                           ("综合油耗(L/100km)", "综合油耗(L/100km)"),
                           ("发动机排量(mL)", "发动机排量(mL)")):
            base_v = r[cols[bcol]]
            tax_v = t.get(tcol)
            if base_v in (None, "") and tax_v in (None, ""):
                continue
            bs, ts = norm(base_v), norm(tax_v)
            if bs != ts:
                diff += 1
                print(f"   DIFF {r[mc]} {bcol}: base={base_v!r} tax91={tax_v!r}")
    print("tax91 final vs base diffs:", diff)


if __name__ == "__main__":
    main()
