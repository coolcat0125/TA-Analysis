# -*- coding: utf-8 -*-
"""v4.9.49 dry-run 构建器：414 正式公告（2026-12-16，2026年第37号）对齐定稿
  + 购置税目录第三十八批（100 款乘用车）与车船税目录第九十三批·正式（29 款 PHEV）全量补全。

遵循铁律：
  1. 只读底表，绝不写库；
  2. 数值/税标字段严格只补空不覆盖；
  3. 仅当 通用名称/车型名称 为空或为产品类型占位符（如「纯电动轿车」）时，以官方税目录 通用名称 填充；
  4. 购置税目录「燃料消耗量」不含电能折算，绝不写入「综合油耗(L/100km)」；综合油耗仅取自车船税目录；
  5. 数值守卫：剥离 (CLTC)/（CLTC） 与倍率标注 (1/3C)/(1C)/(1I3)/(1I1)，并记录 QC；
     对原文带 (CLTC) 的行同步标注 测试循环 / CLTC续航(km) / 续航工况证据。

产出：audit-output/v4949_dryrun_414zs.json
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

SHEET_MAIN = "NEV公告参数汇总"
PUR38_LABEL = "购置税目录第三十八批（414公告附件3·正式）"
VES93_LABEL = "车船税目录第九十三批（414公告附件2·正式）"

COND_RE = re.compile(r"[（(]\s*(CLTC|WLTC|NEDC|WLTP)\s*[)）]", re.I)
CRATE_RE = re.compile(r"[（(]\s*(?:1/3C|1C|1I3|1I1)\s*[)）]", re.I)
NUM_MULTI_RE = re.compile(r"^\s*-?\d+(?:\.\d+)?\s*(?:[/]\s*-?\d+(?:\.\d+)?\s*)+$")
NUM_PART_RE = re.compile(r"-?\d+(?:\.\d+)?")
PLACEHOLDER_GENERIC_RE = re.compile(
    r"^(?:换电式)?(?:纯电动|插电式(?:增程)?混合动力|燃料电池|甲醇插电式混合动力)"
    r"(?:轿车|多用途乘用车|运动型乘用车|越野乘用车|乘用车)$"
)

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
    return int(s) if s.isdigit() else s


def guarded_num(v, model, field, allow_crate=False):
    """Return (parsed_val, detected_cycle_or_None)."""
    if v is None:
        return None, None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v, None
    s = str(v).strip()
    if not s or s in ("-", "—"):
        return None, None
    cycle = None
    m_cond = COND_RE.search(s)
    if m_cond:
        cycle = m_cond.group(1).upper()
    s2 = COND_RE.sub("", s).strip()
    if allow_crate:
        s3 = CRATE_RE.sub("", s2).strip()
        if s3 != s2:
            QC.append({"产品型号": model, "字段": field, "原始值": v, "说明": f"放电倍率标注已剥离 → {s3!r}"})
        s2 = s3
    if s2 != s and m_cond:
        QC.append({"产品型号": model, "字段": field, "原始值": v, "说明": f"工况标注({cycle})已剥离 → {s2!r}"})
    if re.fullmatch(r"-?\d+", s2):
        return int(s2), cycle
    if re.fullmatch(r"-?\d+\.\d+", s2):
        return float(s2), cycle
    if NUM_MULTI_RE.match(s2):
        return "/".join(NUM_PART_RE.findall(s2)), cycle
    QC.append({"产品型号": model, "字段": field, "原始值": v, "说明": "数值格式拒写（非标准纯数/多值）"})
    return None, cycle


def clean_generic(gn) -> str | None:
    if is_empty(gn):
        return None
    s = str(gn).strip()
    if is_placeholder_generic(s):
        return None
    return s


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    fam = json.loads((DATA / "rows_414_official_families.json").read_text(encoding="utf-8"))
    ves93 = json.loads((DATA / "tax_414_vessel93.json").read_text(encoding="utf-8"))
    pur38 = json.loads((DATA / "purchase_414_38.json").read_text(encoding="utf-8"))

    wb_sha = sha256(WB)
    wb = openpyxl.load_workbook(WB, read_only=True, data_only=True)
    ws = wb[SHEET_MAIN]
    it = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h else "" for h in next(it)]
    idx = {h: i for i, h in enumerate(header)}
    db_by_model = {}
    for row_num, r in enumerate(it, start=2):
        nm = norm_model(r[idx["产品型号"]])
        if nm:
            db_by_model.setdefault(nm, []).append((row_num, r))
    wb.close()

    # Merge pur38 & ves93 by normalized model
    pur_map = {norm_model(p["产品型号"]): p for p in pur38}
    ves_map = {norm_model(v["产品型号"]): v for v in ves93}
    all_models = sorted(set(pur_map) | set(ves_map))

    enrich = []
    cross_batch = []

    for nm in all_models:
        p = pur_map.get(nm)
        v = ves_map.get(nm)
        if nm not in db_by_model:
            src_rec = p or v
            cross_batch.append({
                "产品型号": src_rec["产品型号"],
                "企业名称": src_rec["企业名称"],
                "通用名称": src_rec.get("通用名称"),
                "来源": "+".join(x for x in [PUR38_LABEL if p else "", VES93_LABEL if v else ""] if x),
                "原因": "不在底表且不在414批公告附件1新产品型号族内（进口车型等），按跨批铁律不入库",
            })
            continue

        for row_num, r in db_by_model[nm]:
            b = batch_norm(r[idx["批次"]])
            m = str(r[idx["产品型号"]]).strip()
            pt = str(r[idx["动力类型"]] or "").strip()
            cells = {}
            cell_sources = {}
            cell_modes = {}  # "fill_empty" | "replace_placeholder"

            # 1. Official 通用名称 & 车型名称 (fill if empty or vehicle-type placeholder)
            off_gn = clean_generic(p.get("通用名称") if p else None) or clean_generic(v.get("通用名称") if v else None)
            gn_src = PUR38_LABEL if (p and clean_generic(p.get("通用名称"))) else VES93_LABEL
            if off_gn:
                for col in ("通用名称", "车型名称"):
                    cur = r[idx[col]]
                    if is_empty(cur):
                        cells[col] = off_gn
                        cell_sources[col] = gn_src
                        cell_modes[col] = "fill_empty"
                    elif is_placeholder_generic(cur):
                        cells[col] = off_gn
                        cell_sources[col] = gn_src
                        cell_modes[col] = "replace_placeholder"

            # 2. Numeric fields from pur38 (primary) then ves93 (fallback)
            if p:
                is_phev = "插电式" in p["目录段"]
                # 纯电续航里程(km) + CLTC cycle annotation
                if is_empty(r[idx["纯电续航里程(km)"]]):
                    val, cyc = guarded_num(p.get("纯电续航里程(km)"), m, "纯电续航里程(km)")
                    if val is not None:
                        cells["纯电续航里程(km)"] = val
                        cell_sources["纯电续航里程(km)"] = PUR38_LABEL
                        cell_modes["纯电续航里程(km)"] = "fill_empty"
                        if cyc == "CLTC" and is_empty(r[idx["测试循环"]]):
                            cells["测试循环"] = "CLTC"
                            cell_sources["测试循环"] = PUR38_LABEL
                            cell_modes["测试循环"] = "fill_empty"
                            if is_empty(r[idx["CLTC续航(km)"]]):
                                cells["CLTC续航(km)"] = val
                                cell_sources["CLTC续航(km)"] = PUR38_LABEL
                                cell_modes["CLTC续航(km)"] = "fill_empty"
                            if is_empty(r[idx["续航工况证据"]]):
                                cells["续航工况证据"] = "逐项核实：购置税目录第三十八批原文标注(CLTC)"
                                cell_sources["续航工况证据"] = PUR38_LABEL
                                cell_modes["续航工况证据"] = "fill_empty"
                # 电池容量(kWh)
                if is_empty(r[idx["电池容量(kWh)"]]):
                    val, _ = guarded_num(p.get("电池容量(kWh)"), m, "电池容量(kWh)", allow_crate=True)
                    if val is not None:
                        cells["电池容量(kWh)"] = val
                        cell_sources["电池容量(kWh)"] = PUR38_LABEL
                        cell_modes["电池容量(kWh)"] = "fill_empty"
                # 整备质量(kg)
                if is_empty(r[idx["整备质量(kg)"]]):
                    val, _ = guarded_num(p.get("整备质量(kg)"), m, "整备质量(kg)")
                    if val is not None:
                        cells["整备质量(kg)"] = val
                        cell_sources["整备质量(kg)"] = PUR38_LABEL
                        cell_modes["整备质量(kg)"] = "fill_empty"
                # 发动机排量(mL) (PHEV only)
                if is_phev and is_empty(r[idx["发动机排量(mL)"]]):
                    val, _ = guarded_num(p.get("发动机排量(mL)"), m, "发动机排量(mL)")
                    if val is not None:
                        cells["发动机排量(mL)"] = val
                        cell_sources["发动机排量(mL)"] = PUR38_LABEL
                        cell_modes["发动机排量(mL)"] = "fill_empty"
                # 是否减免购置税
                if is_empty(r[idx["是否减免购置税"]]):
                    cells["是否减免购置税"] = "是"
                    cell_sources["是否减免购置税"] = PUR38_LABEL
                    cell_modes["是否减免购置税"] = "fill_empty"

            if v:
                for col, src_key in [
                    ("纯电续航里程(km)", "纯电续航里程(km)"),
                    ("综合油耗(L/100km)", "综合油耗(L/100km)"),
                    ("发动机排量(mL)", "发动机排量(mL)"),
                    ("整备质量(kg)", "整备质量(kg)"),
                    ("电池容量(kWh)", "电池容量(kWh)"),
                ]:
                    if col not in cells and is_empty(r[idx[col]]):
                        val, _ = guarded_num(v.get(src_key), m, col, allow_crate=(col == "电池容量(kWh)"))
                        if val is not None:
                            cells[col] = val
                            cell_sources[col] = VES93_LABEL
                            cell_modes[col] = "fill_empty"

            if cells:
                enrich.append({
                    "row_num": row_num,
                    "批次": b,
                    "产品型号": m,
                    "动力类型": pt,
                    "cells": cells,
                    "cell_sources": cell_sources,
                    "cell_modes": cell_modes,
                })

    # Summary stats
    by_col = {}
    by_batch = {}
    for e in enrich:
        by_batch[str(e["批次"])] = by_batch.get(str(e["批次"]), 0) + 1
        for c in e["cells"]:
            by_col[c] = by_col.get(c, 0) + 1

    out = {
        "meta": {
            "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "workbook": WB.name,
            "workbook_sha256": wb_sha,
            "doc1_families_count": len(fam),
            "pur38_count": len(pur38),
            "ves93_count": len(ves93),
            "enrich_rows": len(enrich),
            "enrich_cells": sum(len(e["cells"]) for e in enrich),
            "enrich_by_batch": by_batch,
            "enrich_by_column": by_col,
            "cross_batch_count": len(cross_batch),
            "qc_count": len(QC),
        },
        "enrich": enrich,
        "cross_batch": cross_batch,
        "qc_issues": QC,
    }
    out_path = OUT_DIR / "v4949_dryrun_414zs.json"
    out_path.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"Workbook SHA: {wb_sha}")
    print(f"Enrich rows : {len(enrich)} (by batch: {by_batch})")
    print(f"Enrich cells: {sum(len(e['cells']) for e in enrich)}")
    for c, n in sorted(by_col.items(), key=lambda x: -x[1]):
        print(f"  {c:20s}: {n}")
    print(f"Cross-batch : {len(cross_batch)}")
    print(f"QC notes    : {len(QC)}")
    print(f"Saved -> {out_path}")


if __name__ == "__main__":
    main()
