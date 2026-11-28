# -*- coding: utf-8 -*-
"""412 正式公告（2026-11-17 发布）解析与对齐数据准备：

  A. doc1（公告正文第412批，型号族格式）→ NEV 乘用车型号族清单 → 与底表 412 公示占位行核对
     （公示→正式可能除名；基础段为完整型号前缀，按前缀匹配）
  B. doc2（车船税目录第九十一批·正式）→ PHEV 乘用车段 16 行 → 与公示稿 tax_412_draft 逐值核对
  C. doc3（购置税目录第三十六批·正式）→ 纯电动/插电式混合动力乘用车段 → 412 行稀疏字段富化候选
     （纯电续航里程/电池容量/整备质量 —— 412 公示未披露即留空的字段，现在有官方正式目录）

产出（data/）：
  rows_412_official_families.json  A 的族清单
  tax_412_final.json               B 的正式税目录行
  purchase_412.json                C 的购置税行（BEV+PHEV 乘用车段）
  align_412_report.json            三源核对结论（对齐/除名/富化候选）
"""
import json
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
RAW = Path(r"D:\#AI\00 Project\17 TA analysis\02-数据底表\data\nev-announcements\raw\b412")
DATA = HERE / "data"

PASS_MARKERS = ("轿车", "乘用车", "越野车")
EXCLUDE_MARKERS = (
    "客车", "货车", "载货", "专用车", "垃圾车", "牵引车", "摩托车", "三轮", "底盘",
    "消防车", "旅居车", "救护车", "巡逻车", "宿营车", "工程车", "作业车", "教练车",
    "检测车", "殡仪车", "运钞车",
)
NEV_MARKERS = ("纯电动", "换电式纯电动", "插电式混合动力", "插电式增程混合动力", "增程式", "燃料电池", "甲醇插电式")


def is_nev_passenger_name(name: str) -> bool:
    if any(m in name for m in EXCLUDE_MARKERS):
        return False
    if not any(m in name for m in PASS_MARKERS):
        return False
    return any(m in name for m in NEV_MARKERS)


def parse_doc1_families(path: Path) -> list[dict]:
    """公告正文（型号族格式）：TAB 行，企业名称/商标前向填充。
    行形态（按列数自适应，strip 会吃掉行首空 cell 导致 6/5 列两种形态）：
      6 列 = [序号, 企业名称, 目录序号, 商标, 产品名称, 型号族]
      5 列 = [企业名称, 目录序号, 商标, 产品名称, 型号族]
      2 列 = [产品名称, 型号族]（企业/商标沿用上一行）"""
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    rows: list[dict] = []
    ent, brand = None, None
    for line in lines:
        if "\t" not in line:
            continue
        c = [x.strip() for x in line.split("\t")]
        c = [x for x in c if x != ""]
        if not c:
            continue
        if len(c) >= 6 and re.match(r"^\d+\s*$", c[0]):
            ent, brand = c[1], c[3]
            prod_name, models_field = c[4], c[5]
        elif len(c) >= 5:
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


def parse_vessel_phev(path: Path, batch_status: str, list_label: str) -> list[dict]:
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
    """购置税目录：一、纯电动汽车（一）乘用车 + 二、插电式混合动力汽车（一）乘用车。"""
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    records: list[dict] = []
    section = None  # 'BEV' | 'PHEV'
    ent, prod_name = None, None
    for line in lines:
        s = line.strip()
        if s.startswith("一、纯电动汽车"):
            section = "BEV"
            ent, prod_name = None, None
            continue
        if s.startswith("二、插电式混合动力汽车"):
            section = "PHEV"
            ent, prod_name = None, None
            continue
        if s.startswith("三、"):
            section = None
            continue
        if section and s and s[0].isdigit() and "\t" in s:
            row = [cell.strip() for cell in s.split("\t")]
            if section == "BEV" and len(row) >= 9:
                ent = row[1] or ent
                prod_name = row[4] or prod_name
                records.append({
                    "目录段": "购置税36批·纯电动乘用车", "企业名称": ent, "产品型号": row[2],
                    "通用名称": row[3], "产品名称": prod_name,
                    "纯电续航里程(km)": row[5], "整备质量(kg)": row[6],
                    "动力蓄电池组总质量(kg)": row[7], "电池容量(kWh)": row[8],
                })
            elif section == "PHEV" and len(row) >= 11:
                # PHEV 段 11 列：序号/企业/型号/通用/产品名称/续航/燃料消耗量/排量/整备/总质量/总能量(/备注)
                ent = row[1] or ent
                prod_name = row[4] or prod_name
                records.append({
                    "目录段": "购置税36批·插电式混合动力乘用车", "企业名称": ent, "产品型号": row[2],
                    "通用名称": row[3], "产品名称": prod_name,
                    "纯电续航里程(km)": row[5], "燃料消耗量_目录不含电能折算(L/100km)": row[6],
                    "发动机排量(mL)": row[7],
                    "整备质量(kg)": row[8],
                    "动力蓄电池组总质量(kg)": row[9],
                    "电池容量(kWh)": row[10] if len(row) > 10 else "",
                })
    return records


def main() -> None:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    # A. doc1 families
    fam = parse_doc1_families(RAW / "412_doc1.txt")
    print(f"A. doc1 NEV passenger families: {len(fam)}")
    for f in fam[:50]:
        print(f"   {f['型号族']:16s} | {f['产品名称']} | {f['企业名称']} | {f['产品商标']}")

    # B. tax final
    tax = parse_vessel_phev(RAW / "412_doc2_vessel91.txt", "正式公告", "车船税目录第九十一批（412公告附件2·正式）")
    print(f"B. vessel91 final PHEV rows: {len(tax)}")

    # C. purchase catalog
    pur = parse_purchase_passenger(RAW / "412_doc3_purchase36.txt")
    print(f"C. purchase36 passenger rows: {len(pur)} (BEV+PHEV)")

    (DATA / "rows_412_official_families.json").write_text(
        json.dumps(fam, ensure_ascii=False, indent=2), encoding="utf-8")
    (DATA / "tax_412_final.json").write_text(
        json.dumps(tax, ensure_ascii=False, indent=2), encoding="utf-8")
    (DATA / "purchase_412.json").write_text(
        json.dumps(pur, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Wrote 3 files to {DATA}")


if __name__ == "__main__":
    main()
