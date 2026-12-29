"""Reconcile the 414 passenger-car rows with the 2026-12-29 MIIT energy export.

Run with the directory of the 69 queryNewList page arrays. Default is a dry
run. --apply requires the input workbook digest and a complete snapshot.
"""
import argparse
import json
import shutil
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import PatternFill
import sync_yhgscx_energy as source

VERSION = "v4.9.69"
DATE = "20261229"
REPORT = source.WS / "audit-output" / "v4969_414_energy.json"
RANGE = "纯电续航里程(km)"
EC = "百公里电耗(kWh/100km)"
BF = "B状态油耗(L/100km)"
CITE = "续航工况证据"


def norm(value):
    return "".join(unicodedata.normalize("NFKC", str(value or "")).split()).upper()


def reconcile(ws, live):
    groups = defaultdict(list)
    for r in live:
        if source.ibatch(r) == 414 and str(r["vehicleType"]) == "1":
            groups[norm(r["vehicleModel"])].append(r)
    rows = ws.values
    header = list(next(rows))
    edits, holds, evidence = [], [], {}
    for line, values in enumerate(rows, 2):
        item = dict(zip(header, values))
        if str(item["批次"]) != "414":
            continue
        model = item["产品型号"]
        records = groups.get(norm(model), [])
        if not records:
            continue
        bev = item["动力类型"] == "BEV"
        if item["动力类型"] not in ("BEV", "PHEV") or any(
                norm(r["enterpriseName"]) != norm(item["企业名称"])
                or str(r["energyType"]) != ("8" if bev else "6")
                or r["issueDate"] not in (None, "", "2026-12-16")
                for r in records):
            holds.append([model, "企业、动力类型或公告日期待核"])
            continue
        cycles = {source.TBS.get(str(r["testBasisStandard"])) for r in records}
        if len(cycles) != 1 or None in cycles or item["测试循环"] not in (None, *cycles):
            holds.append([model, "工况不明确或冲突"])
            continue
        cycle = next(iter(cycles))
        ids = sorted(r["recordNumber"] for r in records)
        evidence[model] = [{k: r.get(k) for k in (
            "recordNumber", "announcementBatch", "enterpriseName", "vehicleModel",
            "energyType", "testBasisStandard", "completeVehicleQuality", "enableDate",
            "drivingRange", "electricDrivingRange", "electricEnergyConsumption",
            "lackPowerFuelConsumption", "synthesisFuelConsumption")} for r in records]

        def fill(field, value):
            if item[field] is None:
                edits.append(dict(row=line, model=model, field=field, old=None, new=value,
                                  filings=ids))

        def unique(field, key, low, high):
            raw = {r.get(key) for r in records}
            if len(raw) > 1:
                holds.append([model, field, sorted(map(str, raw))])
                return None
            val = next(iter(raw))
            if val in (None, ""):
                return None
            number = float(val)
            if not low <= number <= high:
                holds.append([model, field, "超出复核区间"])
                return None
            return int(number) if number.is_integer() else number

        start = len(edits)
        fill("测试循环", cycle)
        km = unique(RANGE, "drivingRange" if bev else "electricDrivingRange", 1, 1500)
        if km is not None and (item[RANGE] is None or str(item[RANGE]) == str(km)):
            fill(RANGE, km)
            if cycle in ("CLTC", "WLTC"):
                fill(cycle + "续航(km)", km)
        elif km is not None:
            holds.append([model, RANGE, item[RANGE], km])
        if len(edits) > start:
            fill(CITE, "yhgscx.miit.gov.cn(" + ",".join(ids) + ")")
        fields = [(EC, "electricEnergyConsumption", 3, 40)]
        if not bev:
            fields.append((BF, "lackPowerFuelConsumption", 1, 25))
        for field, key, low, high in fields:
            val = unique(field, key, low, high)
            if val is not None:
                if item[field] is not None and str(item[field]) != str(val):
                    holds.append([model, field, item[field], val])
                fill(field, val)
    return edits, holds, evidence


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pages", type=Path)
    parser.add_argument("--apply", action="store_true")
    parser.add_argument("--expect-sha")
    args = parser.parse_args()
    source.PAGES_DIR = args.pages
    source.SNAPSHOT_DATE = DATE
    source.OUT_ENERGY = source.ENERGY_DIR / f"工信部新能源车型能耗数据_{DATE}.xlsx"
    records, files = source.load_pages()
    live = [r for r in records if not r.get("abandonTime") and str(r["reportStatus"]) != "3"]
    if ([f.name for f in files] != [f"q{i:05}.json" for i in range(1, 70)]
            or len(records) != 34292 or len({r["uuid"] for r in live}) != len(live)):
        raise ValueError("请核对 20261229 分页完整性及有效备案唯一性")
    digest = source.sha256(source.WB)
    if args.apply and digest != args.expect_sha:
        raise ValueError("总表指纹不符")
    book = openpyxl.load_workbook(source.WB, read_only=not args.apply)
    ws = book[source.SHEET_MAIN]
    edits, holds, evidence = reconcile(ws, live)
    report = dict(version=VERSION, date=DATE, batch=414,
                  announcement="https://www.miit.gov.cn/jgsj/zbys/wjfb/art/2026/art_cd9da5b9f109497c93a37bc5a7c41a23.html",
                  source=source.BASE + "/queryNewList", raw=len(records), live=len(live),
                  unique_models=len({norm(r["vehicleModel"]) for r in live if norm(r["vehicleModel"])}),
                  pre_sha256=digest, matched_models=len(evidence),
                  rows_touched=len({e["row"] for e in edits}), total_edits=len(edits),
                  by_column=Counter(e["field"] for e in edits))
    print(json.dumps(report, ensure_ascii=False))
    print("暂缓", holds)
    if not args.apply or not edits:
        return
    source.ARCHIVE.mkdir(exist_ok=True)
    backup = source.ARCHIVE / f"{VERSION}_pre_{digest}.xlsx"
    if not backup.exists():
        shutil.copy2(source.WB, backup)
    if source.sha256(backup) != digest:
        raise ValueError("备份校验失败")
    source.do_build()
    ledger = book[source.SHEET_LEDGER]
    seq = max(c.value for c in ledger["A"] if isinstance(c.value, int))
    cols = {cell.value: cell.column for cell in ws[1]}
    for i, e in enumerate(edits, 1):
        row = e["row"]
        cell = ws.cell(row, cols[e["field"]])
        if cell.value is not None or ws.cell(row, cols["产品型号"]).value != e["model"]:
            raise ValueError(e)
        cell.value = e["new"]
        cell.fill = PatternFill("solid", fgColor="FFC6EFCE")
        ledger.append([seq+i, 414, e["model"], ws.cell(row, cols["动力类型"]).value,
                       e["field"], "同批同型号备案补空", "(空)", e["new"],
                       f"{VERSION} yhgscx.miit.gov.cn {DATE} " + ",".join(e["filings"])])
    tmp = source.ARCHIVE / f"{VERSION}_staged.xlsx"
    book.save(tmp)
    if source.sha256(source.WB) != digest:
        raise ValueError("写前总表已变化")
    tmp.replace(source.WB)
    report.update(post_sha256=source.sha256(source.WB),
                  snapshot_sha256=source.sha256(source.OUT_ENERGY),
                  edits=edits, held=holds, evidence=evidence)
    REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")


if __name__ == "__main__":
    main()
