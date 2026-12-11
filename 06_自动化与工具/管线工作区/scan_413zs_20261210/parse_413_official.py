# -*- coding: utf-8 -*-
"""413 正式公告（2026-11-27 发布）解析与底表核对：
  A. doc1（公告正文第413批，型号族格式）→ NEV 乘用车型号族清单
  B. doc2（车船税目录第九十二批·正式）→ PHEV 乘用车段
  C. doc3（购置税目录第三十七批·正式）→ 纯电动/插电式混合动力乘用车段
  D. 交叉比对底表既有型号 + 414 车船税93批草稿 7 条跨批待归因型号

产出（data/）：
  rows_413_official_families.json
  tax_413_vessel92.json
  purchase_413_37.json
  analysis_413.json
"""
import json
import re
import sys
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
WS = HERE.parent
RAW = Path(r"D:\#AI\00 Project\17 TA analysis\02-数据底表\data\nev-announcements\raw\b413")
RAW_414 = Path(r"D:\#AI\00 Project\17 TA analysis\02-数据底表\data\nev-announcements\raw\b414")
WB = WS / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
DATA = HERE / "data"
DATA.mkdir(parents=True, exist_ok=True)

PASS_MARKERS = ("轿车", "乘用车", "越野车")
EXCLUDE_MARKERS = (
    "客车", "货车", "载货", "专用车", "垃圾车", "牵引车", "摩托车", "三轮", "底盘",
    "消防车", "旅居车", "救护车", "巡逻车", "宿营车", "工程车", "作业车", "教练车",
    "检测车", "殡仪车", "运钞车", "救险车", "清障车", "冷藏车", "厢式运输车",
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
            if s.startswith(("二、", "三、", "四、", "五、")):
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
    """购置税目录第37批：一、纯电动汽车（一）乘用车 + 二、插电式混合动力汽车（一）乘用车。
    注意：每个大类下只取（一）乘用车段，遇到（二）客车/（三）专用车立即停止当前大类！"""
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    records: list[dict] = []
    major = None      # 'BEV' | 'PHEV'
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
                    "目录段": "购置税37批·纯电动乘用车", "企业名称": ent, "产品型号": row[2],
                    "通用名称": row[3], "产品名称": prod_name,
                    "纯电续航里程(km)": row[5], "整备质量(kg)": row[6],
                    "动力蓄电池组总质量(kg)": row[7], "电池容量(kWh)": row[8],
                    "备注": row[9] if len(row) > 9 else "",
                })
            elif major == "PHEV" and len(row) >= 11:
                ent = row[1] or ent
                prod_name = row[4] or prod_name
                records.append({
                    "目录段": "购置税37批·插电式混合动力乘用车", "企业名称": ent, "产品型号": row[2],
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
    fam = parse_doc1_families(RAW / "413_doc1_products.txt")
    tax = parse_vessel_phev(RAW / "413_doc2_tax_vessel92.txt", "车船税目录第九十二批（413公告附件2·正式）")
    pur = parse_purchase_passenger(RAW / "413_doc3_tax_purchase37.txt")

    print(f"A. doc1 NEV passenger families (新产品): {len(fam)}")
    for f in fam:
        print(f"   {f['型号族']:16s} | {f['产品名称']} | {f['企业名称']} | {f['产品商标']}")

    print(f"\nB. vessel92 final PHEV rows: {len(tax)}")
    for t in tax:
        print(f"   {t['产品型号']:20s} | {t['通用名称'] or '-':12s} | {t['企业名称']} | 续航={t['纯电续航里程(km)']} 油耗={t['综合油耗(L/100km)']} 排量={t['发动机排量(mL)']} 整备={t['整备质量(kg)']} 容量={t['电池容量(kWh)']}")

    print(f"\nC. purchase37 passenger rows: {len(pur)} (BEV={sum(1 for x in pur if '纯电动' in x['目录段'])}, PHEV={sum(1 for x in pur if '插电式' in x['目录段'])})")
    for p in pur:
        print(f"   {p['产品型号']:20s} | {p['目录段'][:6]} | {p['通用名称'] or '-':10s} | {p['产品名称']} | {p['企业名称']} | 续航={p['纯电续航里程(km)']} 整备={p['整备质量(kg)']} 容量={p['电池容量(kWh)']}")

    # Cross-check with Master DB
    wb = openpyxl.load_workbook(WB, read_only=True, data_only=True)
    ws = wb["NEV公告参数汇总"]
    rows_iter = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h else "" for h in next(rows_iter)]
    idx = {h: i for i, h in enumerate(header)}
    db_by_model = {}
    db_enterprises = set()
    for r in rows_iter:
        m = norm_model(r[idx["产品型号"]])
        b = r[idx["批次"]]
        ent = str(r[idx["企业名称"]] or "").strip()
        if ent:
            db_enterprises.add(ent)
        if m:
            db_by_model.setdefault(m, []).append({
                "批次": b,
                "产品型号": r[idx["产品型号"]],
                "企业名称": ent,
                "通用名称": r[idx["通用名称"]],
                "纯电续航": r[idx["纯电续航里程(km)"]],
                "电池容量": r[idx["电池容量(kWh)"]],
                "整备质量": r[idx["整备质量(kg)"]],
                "综合油耗": r[idx["综合油耗(L/100km)"]],
                "是否减免购置税": r[idx["是否减免购置税"]],
            })
    wb.close()

    # Check fam prefixes
    fam_prefixes = sorted({norm_model(f["型号族"]) for f in fam}, key=len, reverse=True)
    def match_fam(model):
        nm = norm_model(model)
        for fp in fam_prefixes:
            if nm.startswith(fp):
                return fp
        return None

    print("\n=== Cross-check purchase37 & vessel92 against DB and doc1 families ===")
    all_tax_models = {}
    for p in pur:
        nm = norm_model(p["产品型号"])
        all_tax_models.setdefault(nm, {})["pur37"] = p
    for t in tax:
        nm = norm_model(t["产品型号"])
        all_tax_models.setdefault(nm, {})["ves92"] = t

    # Also load tax93 draft cross-batch 7 items from v4.9.47 dryrun
    dry47 = json.loads((WS / "audit-output" / "v4947_dryrun_412zs_414gs.json").read_text(encoding="utf-8"))
    cb47 = dry47.get("cross_batch", [])
    print(f"\nv4.9.47 cross_batch (tax93 draft non-414): {len(cb47)}")
    for c in cb47:
        nm = norm_model(c.get("产品型号", ""))
        fp = match_fam(nm)
        in_db = [x["批次"] for x in db_by_model.get(nm, [])]
        print(f"   {nm:20s} | fam413={fp or 'NONE':14s} | in_db={in_db} | {c.get('企业名称')} | {c.get('通用名称')}")

    new_for_413 = []
    enrich_existing = []
    other_unmatched = []
    for nm, sources in sorted(all_tax_models.items()):
        fp = match_fam(nm)
        in_db = db_by_model.get(nm, [])
        src_str = "+".join(sorted(sources.keys()))
        ent = (sources.get("pur37") or sources.get("ves92"))["企业名称"]
        ent_in_db = ent in db_enterprises
        if in_db:
            batches = [x["批次"] for x in in_db]
            enrich_existing.append((nm, batches, fp, src_str, ent))
        elif fp:
            new_for_413.append((nm, fp, src_str, ent, ent_in_db))
        else:
            other_unmatched.append((nm, src_str, ent, ent_in_db))

    print(f"\nSummary of pur37 ∪ ves92 ({len(all_tax_models)} unique models):")
    print(f"  1) Already in DB (enrich candidates): {len(enrich_existing)}")
    for x in enrich_existing:
        print(f"     {x[0]:20s} | db_batches={x[1]} | fam413={x[2]} | src={x[3]} | {x[4]}")
    print(f"  2) NOT in DB & matched doc1 413 family (NEW 413 rows): {len(new_for_413)}")
    for x in new_for_413:
        print(f"     {x[0]:20s} | fam413={x[1]:14s} | src={x[2]:11s} | ent_in_db={x[4]} | {x[3]}")
    print(f"  3) NOT in DB & NOT in doc1 413 family (cross-batch earlier/change): {len(other_unmatched)}")
    for x in other_unmatched:
        print(f"     {x[0]:20s} | src={x[1]:11s} | ent_in_db={x[3]} | {x[2]}")

    (DATA / "rows_413_official_families.json").write_text(json.dumps(fam, ensure_ascii=False, indent=2), encoding="utf-8")
    (DATA / "tax_413_vessel92.json").write_text(json.dumps(tax, ensure_ascii=False, indent=2), encoding="utf-8")
    (DATA / "purchase_413_37.json").write_text(json.dumps(pur, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"\nSaved parsed JSONs to {DATA}")


if __name__ == "__main__":
    main()
