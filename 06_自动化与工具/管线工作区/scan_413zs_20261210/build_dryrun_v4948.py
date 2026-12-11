# -*- coding: utf-8 -*-
"""v4.9.48 dry-run 构建器：413 正式公告（2026-11-27）入库 + 购置税37批/车船税92批富化既有行（只读底表，绝不写库）。

数据源：
  - 413_doc1_products.txt（第413批正式公告新产品，型号族 + 商标锚定）
  - 413_doc2_tax_vessel92.txt（车船税目录第九十二批·正式）
  - 413_doc3_tax_purchase37.txt（减免车辆购置税目录第三十七批·正式）
  - 414_tax_vessel93_draft.txt（车船税目录第九十三批拟发布清单，为 6 款确认属 413 的 PHEV 补综合油耗）

产出：audit-output/v4948_dryrun_413zs.json
"""
import hashlib
import json
import re
import sys
from datetime import datetime
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
WS = HERE.parent
DATA = HERE / "data"
WB = WS / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
OUT_DIR = WS / "audit-output"
RAW_414 = Path(r"D:\#AI\00 Project\17 TA analysis\02-数据底表\data\nev-announcements\raw\b414")

SHEET_MAIN = "NEV公告参数汇总"
SRC_413 = "413批正式公告（公告附件1型号族＋购置税目录第三十七批·正式＋车船税目录第九十三批拟发布清单）"
PUR37_LABEL = "购置税目录第三十七批（413公告附件3·正式）"
VES92_LABEL = "车船税目录第九十二批（413公告附件2·正式）"

COND_RE = re.compile(r"[（(]\s*(?:CLTC|WLTC|NEDC|WLTP)\s*[)）]")
NUM_MULTI_RE = re.compile(r"^\s*-?\d+(?:\.\d+)?\s*(?:[/]\s*-?\d+(?:\.\d+)?\s*)+$")
NUM_PART_RE = re.compile(r"-?\d+(?:\.\d+)?")
NEV_STATUS = "未匹配-命名待锚定"

QC = []


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def norm_model(m) -> str:
    return re.sub(r"\s+", "", str(m or "")).upper()


def is_empty(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() in ("", "None", "-", "—"))


def batch_norm(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(v)
    s = str(v).strip()
    return int(s) if s.isdigit() else s


def guarded_num(v, model, field):
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v
    s = str(v).strip()
    if not s or s in ("-", "—"):
        return None
    s2 = COND_RE.sub("", s).strip()
    if s2 != s:
        QC.append({"产品型号": model, "字段": field, "原始值": v, "说明": f"工况标注已剥离 → {s2!r}"})
    if re.fullmatch(r"-?\d+", s2):
        return int(s2)
    if re.fullmatch(r"-?\d+\.\d+", s2):
        return float(s2)
    if NUM_MULTI_RE.match(s2):
        return "/".join(NUM_PART_RE.findall(s2))
    QC.append({"产品型号": model, "字段": field, "原始值": v, "说明": "数值格式拒写（非标准纯数/多值）"})
    return None


def parse_tax93_draft(path: Path) -> dict[str, dict]:
    """解析车船税93批草稿 PHEV 乘用车段，按 norm_model 索引。"""
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    out = {}
    active = False
    ent, brand = None, None
    for line in lines:
        s = line.strip()
        if "（一）插电式混合动力乘用车" in s:
            active = True
            continue
        if active and s.startswith(("（二）", "（三）", "（四）", "三、")):
            break
        if active and s and s[0].isdigit() and "\t" in s:
            row = [c.strip() for c in s.split("\t")]
            if len(row) < 11:
                continue
            ent = row[1] or ent
            brand = row[2] or brand
            nm = norm_model(row[3])
            out[nm] = {
                "企业名称": ent, "产品商标": brand, "产品型号": row[3], "通用名称": row[4],
                "纯电续航里程(km)": row[5], "综合油耗(L/100km)": row[6], "发动机排量(mL)": row[7],
                "整备质量(kg)": row[8], "动力蓄电池组总质量(kg)": row[9], "电池容量(kWh)": row[10],
            }
    return out


def clean_generic_name(gn: str) -> str | None:
    if not gn:
        return None
    s = str(gn).strip()
    if not s or s in ("-", "—"):
        return None
    return s


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    fam = json.loads((DATA / "rows_413_official_families.json").read_text(encoding="utf-8"))
    ves92 = json.loads((DATA / "tax_413_vessel92.json").read_text(encoding="utf-8"))
    pur37 = json.loads((DATA / "purchase_413_37.json").read_text(encoding="utf-8"))
    tax93 = parse_tax93_draft(RAW_414 / "414_tax_vessel93_draft.txt")

    # Build doc1 family index (longest prefix first)
    fam_by_prefix = {}
    for f in fam:
        fp = norm_model(f["型号族"])
        # Note: CSA6485 appears twice (BEV & PHEV), store list
        fam_by_prefix.setdefault(fp, []).append(f)
    fam_prefixes = sorted(fam_by_prefix.keys(), key=len, reverse=True)

    def match_fam(model: str, is_phev: bool):
        nm = norm_model(model)
        for fp in fam_prefixes:
            if nm.startswith(fp):
                cands = fam_by_prefix[fp]
                if len(cands) == 1:
                    return fp, cands[0]
                for c in cands:
                    c_is_phev = ("插电" in c["产品名称"] or "增程" in c["产品名称"])
                    if c_is_phev == is_phev:
                        return fp, c
                return fp, cands[0]
        return None, None

    # Read Master DB
    wb_sha = sha256(WB)
    wb = openpyxl.load_workbook(WB, read_only=True, data_only=True)
    ws = wb[SHEET_MAIN]
    rows_iter = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h else "" for h in next(rows_iter)]
    idx = {h: i for i, h in enumerate(header)}
    db_by_model = {}
    for row_num, r in enumerate(rows_iter, start=2):
        nm = norm_model(r[idx["产品型号"]])
        if nm:
            db_by_model.setdefault(nm, []).append((row_num, r))
    wb.close()

    new_rows = []
    enrich = []
    cross_batch = []

    # 1. Process purchase37 (29 passenger rows)
    for p in pur37:
        m = p["产品型号"].strip()
        nm = norm_model(m)
        is_phev = "插电式" in p["目录段"]
        fp, fam_rec = match_fam(m, is_phev)

        if nm in db_by_model:
            # Enrich existing DB rows (only empty cells!)
            for row_num, r in db_by_model[nm]:
                b = batch_norm(r[idx["批次"]])
                cells = {}
                for col, src_key in [
                    ("纯电续航里程(km)", "纯电续航里程(km)"),
                    ("电池容量(kWh)", "电池容量(kWh)"),
                    ("整备质量(kg)", "整备质量(kg)"),
                ]:
                    if is_empty(r[idx[col]]):
                        val = guarded_num(p.get(src_key), m, col)
                        if val is not None:
                            cells[col] = val
                if is_phev and is_empty(r[idx["发动机排量(mL)"]]):
                    val = guarded_num(p.get("发动机排量(mL)"), m, "发动机排量(mL)")
                    if val is not None:
                        cells["发动机排量(mL)"] = val
                if is_empty(r[idx["是否减免购置税"]]):
                    cells["是否减免购置税"] = "是"
                if cells:
                    enrich.append({
                        "批次": b, "产品型号": r[idx["产品型号"]], "动力类型": r[idx["动力类型"]],
                        "来源": PUR37_LABEL, "cells": cells,
                    })
            continue

        if fp and fam_rec:
            # Confirmed NEW Batch 413 row!
            t93 = tax93.get(nm)
            gn = clean_generic_name(p.get("通用名称")) or (clean_generic_name(t93["通用名称"]) if t93 else None)
            prod_name = p.get("产品名称") or fam_rec["产品名称"]
            power_type = "PHEV" if is_phev else "BEV"
            is_erev = 1 if ("增程" in prod_name or "REEV" in nm) else 0

            row = {
                "批次": 413,
                "产品型号": m,
                "企业名称": p["企业名称"] or fam_rec["企业名称"],
                "产品商标": fam_rec["产品商标"],
                "通用名称": gn,
                "车型名称": gn,
                "产品名称": prod_name,
                "产品类型": prod_name,
                "动力类型": power_type,
                "是否增程(EREV)": is_erev,
                "纯电续航里程(km)": guarded_num(p.get("纯电续航里程(km)"), m, "纯电续航里程(km)"),
                "电池容量(kWh)": guarded_num(p.get("电池容量(kWh)"), m, "电池容量(kWh)"),
                "整备质量(kg)": guarded_num(p.get("整备质量(kg)"), m, "整备质量(kg)"),
                "是否减免购置税": "是",
                "数据来源": SRC_413 if t93 else "413批正式公告（公告附件1型号族＋购置税目录第三十七批·正式）",
            }
            if is_phev:
                disp = guarded_num(p.get("发动机排量(mL)"), m, "发动机排量(mL)")
                if disp is not None:
                    row["发动机排量(mL)"] = disp
                if t93:
                    fc = guarded_num(t93.get("综合油耗(L/100km)"), m, "综合油耗(L/100km)")
                    if fc is not None:
                        row["综合油耗(L/100km)"] = fc
            else:
                # BEV semantic placeholders (matching v4.9.38 convention)
                row["发动机排量(mL)"] = "不适用(BEV)"
                row["发动机型号"] = "不适用(BEV)"
                row["综合油耗(L/100km)"] = "不适用(BEV)"

            # Strip None values so openpyxl doesn't write empty cells unnecessarily
            row = {k: v for k, v in row.items() if v is not None}
            new_rows.append(row)
        else:
            cross_batch.append({
                "产品型号": m, "企业名称": p["企业名称"], "通用名称": p.get("通用名称"),
                "产品名称": p.get("产品名称"), "来源": PUR37_LABEL,
                "原因": "不在413批公告附件1新产品型号族内（属早批/变更扩展或进口车型），按跨批铁律不入413",
            })

    # 2. Process vessel92 (1 PHEV row: BJ6500A60RSSHEV)
    for t in ves92:
        m = t["产品型号"].strip()
        nm = norm_model(m)
        if nm in db_by_model:
            for row_num, r in db_by_model[nm]:
                b = batch_norm(r[idx["批次"]])
                cells = {}
                for col, src_key in [
                    ("纯电续航里程(km)", "纯电续航里程(km)"),
                    ("综合油耗(L/100km)", "综合油耗(L/100km)"),
                    ("发动机排量(mL)", "发动机排量(mL)"),
                    ("整备质量(kg)", "整备质量(kg)"),
                    ("电池容量(kWh)", "电池容量(kWh)"),
                ]:
                    if is_empty(r[idx[col]]):
                        val = guarded_num(t.get(src_key), m, col)
                        if val is not None:
                            cells[col] = val
                if cells:
                    enrich.append({
                        "批次": b, "产品型号": r[idx["产品型号"]], "动力类型": r[idx["动力类型"]],
                        "来源": VES92_LABEL, "cells": cells,
                    })

    # Unmatched doc1 families (no full model code in tax catalogs yet)
    matched_fams = {match_fam(r["产品型号"], r["动力类型"] == "PHEV")[0] for r in new_rows}
    unmatched_fams = [f for f in fam if norm_model(f["型号族"]) not in matched_fams]

    out = {
        "meta": {
            "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "workbook": WB.name,
            "workbook_sha256": wb_sha,
            "new_rows_count": len(new_rows),
            "enrich_entries": len(enrich),
            "enrich_cells": sum(len(e["cells"]) for e in enrich),
            "cross_batch_count": len(cross_batch),
            "unmatched_doc1_families": unmatched_fams,
        },
        "new_rows": new_rows,
        "enrich": enrich,
        "cross_batch": cross_batch,
        "qc_issues": QC,
    }
    out_path = OUT_DIR / "v4948_dryrun_413zs.json"
    out_path.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"=== Dry-run v4.9.48 Summary ===")
    print(f"  Baseline WB sha256: {wb_sha}")
    print(f"  New Batch 413 rows: {len(new_rows)} (BEV={sum(1 for r in new_rows if r['动力类型']=='BEV')}, PHEV={sum(1 for r in new_rows if r['动力类型']=='PHEV')})")
    for r in new_rows:
        print(f"    + {r['产品型号']:18s} | {r['动力类型']:4s} | {r.get('通用名称','-'):12s} | {r['产品商标']:10s} | 续航={r.get('纯电续航里程(km)')} 容量={r.get('电池容量(kWh)')} 整备={r.get('整备质量(kg)')} 油耗={r.get('综合油耗(L/100km)')}")
    print(f"\n  Enrich existing rows: {len(enrich)} entries, {sum(len(e['cells']) for e in enrich)} cells")
    for e in enrich:
        print(f"    ~ 批{e['批次']} {e['产品型号']:18s} ({e['来源'][:7]}): {e['cells']}")
    print(f"\n  Cross-batch skipped: {len(cross_batch)}")
    for c in cross_batch:
        print(f"    x {c['产品型号']:18s} | {c['企业名称']} | {c['通用名称']}")
    print(f"\n  Unmatched doc1 families (no full model in pur37 yet): {len(unmatched_fams)}")
    for u in unmatched_fams:
        print(f"    ? {u['型号族']:14s} | {u['产品名称']} | {u['企业名称']} ({u['产品商标']})")
    print(f"\n  QC notes: {len(QC)}")
    for q in QC:
        print(f"    ! {q}")
    print(f"\nSaved -> {out_path}")


if __name__ == "__main__":
    main()
