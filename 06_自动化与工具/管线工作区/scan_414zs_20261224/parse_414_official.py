# -*- coding: utf-8 -*-
"""414 正式公告（2026-12-16 发布，2026年第37号）解析与底表全面核对：
  A. doc1（公告正文第414批，型号族格式）→ NEV 乘用车型号族清单，对齐底表既有 119 行 414 公示占位
  B. doc2（车船税目录第九十三批·正式）→ PHEV 乘用车段，与 93 批拟发布草稿及底表核对
  C. doc3（购置税目录第三十八批·正式）→ 纯电动/插电式混合动力乘用车段，核对 414 批及历史批次补全/新增

产出（data/）：
  rows_414_official_families.json
  tax_414_vessel93.json
  purchase_414_38.json
  align_report_414.json
"""
import json
import re
import sys
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
WS = HERE.parent
RAW = Path(r"D:\#AI\00 Project\17 TA analysis\02-数据底表\data\nev-announcements\raw\b414")
WB = WS / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
DATA = HERE / "data"
DATA.mkdir(parents=True, exist_ok=True)

PASS_MARKERS = ("轿车", "乘用车", "越野车")
EXCLUDE_MARKERS = (
    "客车", "货车", "载货", "专用车", "垃圾车", "牵引车", "摩托车", "三轮", "底盘",
    "消防车", "旅居车", "救护车", "巡逻车", "宿营车", "工程车", "作业车", "教练车",
    "检测车", "殡仪车", "运钞车", "救险车", "清障车", "冷藏车", "厢式运输车",
    "服务车", "指挥车", "宣传车", "警车",
)
NEV_MARKERS = ("纯电动", "换电式纯电动", "插电式混合动力", "插电式增程混合动力", "增程式", "燃料电池", "甲醇插电式")


def is_nev_passenger_name(name: str) -> bool:
    if any(m in name for m in EXCLUDE_MARKERS):
        return False
    if not any(m in name for m in PASS_MARKERS):
        return False
    return any(m in name for m in NEV_MARKERS)


def norm_model(m: str) -> str:
    return re.sub(r"\s+", "", str(m or "")).upper()


def parse_doc1_families(path: Path) -> list[dict]:
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    rows: list[dict] = []
    ent, brand = None, None
    in_change_sec = False
    for line in lines:
        s = line.strip()
        if "变更扩展" in s or "撤销" in s or "暂停" in s:
            if s.startswith(("二、", "三、", "四、", "五、", "第二部分", "第三部分")):
                in_change_sec = True
        if in_change_sec:
            break
        if "\t" not in line:
            continue
        c = [x.strip() for x in line.split("\t")]
        c = [x for x in c if x != ""]
        if not c:
            continue
        if len(c) >= 6 and re.match(r"^\d+\s*$", c[0]):
            ent, brand = c[1], c[3]
            prod_name, models_field = c[4], c[5]
        elif len(c) >= 5 and re.match(r"^\d+\s*$", c[1]):
            ent, brand = c[0], c[2]
            prod_name, models_field = c[3], c[4]
        elif len(c) == 2:
            prod_name, models_field = c[0], c[1]
        else:
            continue
        models = [m.strip() for m in re.split(r"[、，,]", models_field or "") if m.strip()]
        if is_nev_passenger_name(prod_name or ""):
            for m in models:
                rows.append({
                    "企业名称": ent, "产品商标": brand, "产品名称": prod_name, "型号族": m,
                })
    return rows


def parse_vessel_phev(path: Path, list_label: str) -> list[dict]:
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    records: list[dict] = []
    active = False
    ent, brand = None, None
    for line in lines:
        stripped = line.strip()
        if "（一）插电式混合动力乘用车" in stripped:
            active = True
            continue
        if active and stripped.startswith(("（二）", "（三）", "（四）", "三、")):
            break
        if active and stripped and stripped[0].isdigit() and "\t" in stripped:
            row = [cell.strip() for cell in stripped.split("\t")]
            if len(row) < 11:
                continue
            ent = row[1] or ent
            brand = row[2] or brand
            records.append({
                "企业名称": ent, "产品商标": brand, "产品型号": row[3], "通用名称": row[4],
                "产品名称": "插电式混合动力乘用车",
                "纯电续航里程(km)": row[5], "综合油耗(L/100km)": row[6], "发动机排量(mL)": row[7],
                "整备质量(kg)": row[8], "动力蓄电池组总质量(kg)": row[9], "电池容量(kWh)": row[10],
                "来源清单": list_label,
            })
    return records


def parse_purchase_passenger(path: Path) -> list[dict]:
    """购置税目录第38批：一、纯电动汽车（一）乘用车 + 二、插电式混合动力汽车（一）乘用车。"""
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    records: list[dict] = []
    major = None
    in_pass = False
    ent, prod_name = None, None
    for line in lines:
        s = line.strip()
        if s.startswith("一、纯电动汽车"):
            major = "BEV"
            in_pass = False
            ent, prod_name = None, None
            continue
        if s.startswith("二、插电式混合动力汽车"):
            major = "PHEV"
            in_pass = False
            ent, prod_name = None, None
            continue
        if s.startswith("三、"):
            major = None
            in_pass = False
            continue
        if major and s.startswith("（一）乘用车"):
            in_pass = True
            ent, prod_name = None, None
            continue
        if major and s.startswith(("（二）", "（三）", "（四）")):
            in_pass = False
            continue
        if major and in_pass and s and s[0].isdigit() and "\t" in s:
            row = [cell.strip() for cell in s.split("\t")]
            if major == "BEV" and len(row) >= 9:
                ent = row[1] or ent
                prod_name = row[4] or prod_name
                records.append({
                    "目录段": "购置税38批·纯电动乘用车", "企业名称": ent, "产品型号": row[2],
                    "通用名称": row[3], "产品名称": prod_name,
                    "纯电续航里程(km)": row[5], "整备质量(kg)": row[6],
                    "动力蓄电池组总质量(kg)": row[7], "电池容量(kWh)": row[8],
                    "备注": row[9] if len(row) > 9 else "",
                })
            elif major == "PHEV" and len(row) >= 11:
                ent = row[1] or ent
                prod_name = row[4] or prod_name
                records.append({
                    "目录段": "购置税38批·插电式混合动力乘用车", "企业名称": ent, "产品型号": row[2],
                    "通用名称": row[3], "产品名称": prod_name,
                    "纯电续航里程(km)": row[5], "燃料消耗量_目录不含电能折算(L/100km)": row[6],
                    "发动机排量(mL)": row[7],
                    "整备质量(kg)": row[8],
                    "动力蓄电池组总质量(kg)": row[9],
                    "电池容量(kWh)": row[10],
                    "备注": row[11] if len(row) > 11 else "",
                })
    return records


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    fam = parse_doc1_families(RAW / "414_doc1_products.txt")
    ves93 = parse_vessel_phev(RAW / "414_doc2_tax_vessel93.txt", "车船税目录第九十三批（414公告附件2·正式）")
    ves93_draft = parse_vessel_phev(RAW / "414_tax_vessel93_draft.txt", "车船税目录第九十三批（拟发布清单）")
    pur38 = parse_purchase_passenger(RAW / "414_doc3_tax_purchase38.txt")

    print(f"A. doc1 NEV passenger families (414新产品): {len(fam)} (unique prefixes: {len({norm_model(f['型号族']) for f in fam})})")
    print(f"B. vessel93 final PHEV rows: {len(ves93)} (draft was: {len(ves93_draft)})")
    print(f"C. purchase38 passenger rows: {len(pur38)} (BEV={sum(1 for x in pur38 if '纯电动' in x['目录段'])}, PHEV={sum(1 for x in pur38 if '插电式' in x['目录段'])})")

    # Compare vessel93 final vs draft
    d_idx = {norm_model(x["产品型号"]): x for x in ves93_draft}
    f_idx = {norm_model(x["产品型号"]): x for x in ves93}
    only_final = sorted(set(f_idx) - set(d_idx))
    only_draft = sorted(set(d_idx) - set(f_idx))
    print(f"   vessel93 final vs draft: only_final={only_final}, only_draft={only_draft}")
    for m in sorted(set(f_idx) & set(d_idx)):
        for k in ("纯电续航里程(km)", "综合油耗(L/100km)", "发动机排量(mL)", "整备质量(kg)", "电池容量(kWh)"):
            if f_idx[m][k] != d_idx[m][k]:
                print(f"   vessel93 DIFF {m} {k}: draft={d_idx[m][k]!r} -> final={f_idx[m][k]!r}")

    # Load Master DB
    wb = openpyxl.load_workbook(WB, read_only=True, data_only=True)
    ws = wb["NEV公告参数汇总"]
    rows_iter = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h else "" for h in next(rows_iter)]
    idx = {h: i for i, h in enumerate(header)}
    db_by_model = {}
    db_414 = []
    db_enterprises = set()
    for r in rows_iter:
        m = norm_model(r[idx["产品型号"]])
        b = r[idx["批次"]]
        ent = str(r[idx["企业名称"]] or "").strip()
        if ent:
            db_enterprises.add(ent)
        rec = {
            "批次": b, "产品型号": r[idx["产品型号"]], "企业名称": ent,
            "通用名称": r[idx["通用名称"]], "动力类型": r[idx["动力类型"]],
            "纯电续航": r[idx["纯电续航里程(km)"]], "电池容量": r[idx["电池容量(kWh)"]],
            "整备质量": r[idx["整备质量(kg)"]], "综合油耗": r[idx["综合油耗(L/100km)"]],
            "发动机排量": r[idx["发动机排量(mL)"]], "是否减免购置税": r[idx["是否减免购置税"]],
        }
        if m:
            db_by_model.setdefault(m, []).append(rec)
        if str(b).strip() == "414":
            db_414.append(rec)
    wb.close()

    print(f"\n=== 1. Align DB 414 rows ({len(db_414)}) <-> doc1 414 formal families ({len(fam)}) ===")
    fam_prefixes = sorted({norm_model(f["型号族"]) for f in fam}, key=len, reverse=True)
    def match_fam(model):
        nm = norm_model(model)
        for fp in fam_prefixes:
            if nm.startswith(fp) or fp.startswith(nm):
                return fp
        return None

    unmatched_414 = [r for r in db_414 if not match_fam(r["产品型号"])]
    print(f"  DB 414 rows NOT matched by formal doc1: {len(unmatched_414)}")
    for u in unmatched_414:
        print(f"    {u['产品型号']} | {u['企业名称']} | {u['通用名称']}")

    base_414_models = {norm_model(r["产品型号"]) for r in db_414}
    orphan_fams = []
    for f in fam:
        fp = norm_model(f["型号族"])
        if not any(m.startswith(fp) or fp.startswith(m) for m in base_414_models):
            orphan_fams.append(f)
    print(f"  Formal doc1 families with NO DB 414 row: {len(orphan_fams)}")
    for o in orphan_fams:
        print(f"    {o['型号族']:14s} | {o['产品名称']} | {o['企业名称']} | {o['产品商标']}")

    # Check pur38 & ves93 against DB
    print("\n=== 2. Cross-check pur38 ∪ ves93 against DB ===")
    all_tax = {}
    for p in pur38:
        all_tax.setdefault(norm_model(p["产品型号"]), {})["pur38"] = p
    for v in ves93:
        all_tax.setdefault(norm_model(v["产品型号"]), {})["ves93"] = v

    in_db_414 = []
    in_db_other = []
    not_in_db_fam414 = []
    not_in_db_other = []
    for nm, srcs in sorted(all_tax.items()):
        rec = srcs.get("pur38") or srcs.get("ves93")
        src_str = "+".join(sorted(srcs.keys()))
        hits = db_by_model.get(nm, [])
        if hits:
            batches = [x["批次"] for x in hits]
            if any(str(b).strip() == "414" for b in batches):
                in_db_414.append((nm, batches, src_str, rec["企业名称"], rec.get("通用名称")))
            else:
                in_db_other.append((nm, batches, src_str, rec["企业名称"], rec.get("通用名称")))
        else:
            fp = match_fam(nm)
            if fp:
                not_in_db_fam414.append((nm, fp, src_str, rec["企业名称"], rec.get("通用名称"), rec["企业名称"] in db_enterprises))
            else:
                not_in_db_other.append((nm, src_str, rec["企业名称"], rec.get("通用名称"), rec["企业名称"] in db_enterprises))

    print(f"  Total unique models in pur38 ∪ ves93: {len(all_tax)}")
    print(f"  (a) Already in DB (Batch 414): {len(in_db_414)}")
    print(f"  (b) Already in DB (earlier batch): {len(in_db_other)}")
    for x in in_db_other:
        print(f"      {x[0]:22s} | batches={x[1]} | src={x[2]:11s} | {x[3]} | {x[4]}")
    print(f"  (c) NOT in DB & matched 414 doc1 family (NEW 414?): {len(not_in_db_fam414)}")
    for x in not_in_db_fam414:
        print(f"      {x[0]:22s} | fam414={x[1]:12s} | src={x[2]:11s} | ent_in_db={x[5]} | {x[3]} | {x[4]}")
    print(f"  (d) NOT in DB & NOT in 414 doc1 family (cross-batch/413?): {len(not_in_db_other)}")
    for x in not_in_db_other:
        print(f"      {x[0]:22s} | src={x[1]:11s} | ent_in_db={x[4]} | {x[2]} | {x[3]}")

    # Check 414 DB empty counts before enrichment
    print("\n=== 3. DB 414 empty cell counts ===")
    for col in ("纯电续航", "电池容量", "整备质量", "综合油耗", "发动机排量", "是否减免购置税"):
        empties = [r for r in db_414 if r[col] in (None, "", "-", "—")]
        hits = [r for r in empties if norm_model(r["产品型号"]) in all_tax]
        print(f"  {col:10s}: empty={len(empties):3d} / pur38∪ves93 match={len(hits):3d}")

    (DATA / "rows_414_official_families.json").write_text(json.dumps(fam, ensure_ascii=False, indent=2), encoding="utf-8")
    (DATA / "tax_414_vessel93.json").write_text(json.dumps(ves93, ensure_ascii=False, indent=2), encoding="utf-8")
    (DATA / "purchase_414_38.json").write_text(json.dumps(pur38, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"\nSaved JSONs to {DATA}")


if __name__ == "__main__":
    main()
