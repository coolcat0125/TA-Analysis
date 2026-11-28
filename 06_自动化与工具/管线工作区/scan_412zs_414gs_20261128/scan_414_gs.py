# -*- coding: utf-8 -*-
"""414 批公示（2026-11-25 发布）乘用车扫描：查询列全量 → NEV 乘用车过滤 → 详情页富化 → 车船税93批草稿合并。

复用已验证的 公告批次扫描_411-412_20261017/build_scan_data.py 解析器（importlib 动态加载，不执行其 main）。

用法： py -3.12 -X utf8 -I scan_414_gs.py --pages-dir <raw/b414/pages> --raw-dir <raw/b414>
产出（data/）：
  list_414_all.json            全量行（含摩托车等）
  list_414_nev_passenger.json  NEV 乘用车行（双原则预筛）
  details_414.json             富化后记录（详情页参数 + 车船税草稿合并）
自检：型号两两互异、每行含详情页URL、富化成功率打印。
"""
import argparse
import importlib.util
import json
import sys
import time
from pathlib import Path
from urllib.parse import urljoin
from urllib.request import Request, build_opener, ProxyHandler

HERE = Path(__file__).resolve().parent
SCAN_MODULE = HERE.parent / "公告批次扫描_411-412_20261017" / "build_scan_data.py"

spec = importlib.util.spec_from_file_location("build_scan_data", SCAN_MODULE)
bsd = importlib.util.module_from_spec(spec)
spec.loader.exec_module(bsd)

for k in ('HTTPS_PROXY', 'HTTP_PROXY', 'https_proxy', 'http_proxy'):
    import os
    os.environ.pop(k, None)
OPENER = build_opener(ProxyHandler({}))
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"


def fetch(url: str, timeout: int = 60) -> bytes:
    req = Request(url, headers={"User-Agent": UA})
    with OPENER.open(req, timeout=timeout) as r:
        return r.read()


def parse_rows_from_pages(pages_dir: Path) -> list[dict]:
    """解析已保存的查询列分页 HTML（列结构与 411/412 扫描一致：产品名称/批次/企业名称/商标/通用名称/产品型号）。"""
    import lxml.html as html_mod

    records: list[dict] = []
    seen: set[str] = set()
    pages = sorted(pages_dir.glob("b414_list_p*.html"))
    if not pages:
        raise SystemExit(f"no pages in {pages_dir}")
    for path in pages:
        content = path.read_text(encoding="utf-8")
        doc = html_mod.fromstring(content)
        rows = doc.xpath("//table/tr[td]")
        page_records = []
        for row in rows:
            cells = row.xpath("./td")
            if len(cells) < 6:
                continue
            values = [bsd.clean("".join(cell.itertext())) for cell in cells]
            link = row.xpath(".//a/@href")
            detail_url = urljoin("https://www.miit.gov.cn/", link[0]) if link else None
            record = {
                "批次": 414,
                "批次状态": "公示",
                "标题": values[0],
                "企业名称": values[2],
                "产品商标": values[3],
                "产品名称": values[4],
                "产品型号": values[5],
                "详情页URL": detail_url,
                "来源URL": detail_url,
            }
            key = f'{record["企业名称"]}|{record["产品型号"]}|{record["产品名称"]}'
            if key not in seen:
                seen.add(key)
                page_records.append(record)
        records.extend(page_records)
        print(f"  {path.name}: rows={len(page_records)}")
    return records


def enrich_details(records: list[dict]) -> list[dict]:
    enriched = []
    for index, record in enumerate(records, 1):
        url = record.get("详情页URL")
        if not url:
            enriched.append(record)
            continue
        try:
            text = fetch(url).decode("utf-8", "replace")
            enriched.append(bsd.parse_detail(record, text))
            print(f"  414 detail {index}/{len(records)} {record.get('产品型号')}")
        except Exception as exc:
            fallback = dict(record)
            fallback["详情抓取错误"] = f"{type(exc).__name__}: {exc}"
            enriched.append(fallback)
            print(f"  414 detail {index}/{len(records)} {record.get('产品型号')} ERR {type(exc).__name__}")
        time.sleep(0.25)
    return enriched


def parse_tax93_draft(raw_dir: Path) -> list[dict]:
    """车船税93批拟发布清单（公示附件4）：（一）插电式混合动力乘用车段。"""
    path = raw_dir / "414_tax_vessel93_draft.txt"
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    records: list[dict] = []
    active = False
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
            records.append(
                {
                    "批次": 414,
                    "批次状态": "公示",
                    "企业名称": row[1],
                    "产品商标": row[2],
                    "产品型号": row[3],
                    "通用名称": row[4],
                    "产品名称": "插电式混合动力乘用车",
                    "纯电续航里程(km)": row[5],
                    "综合油耗(L/100km)": row[6],
                    "发动机排量(mL)": row[7],
                    "整备质量(kg)": row[8],
                    "动力蓄电池组总质量(kg)": row[9],
                    "电池容量(kWh)": row[10],
                    "来源清单": "车船税目录第九十三批拟发布清单（414公示附件4）",
                }
            )
    return records


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pages-dir", required=True)
    ap.add_argument("--raw-dir", required=True)
    args = ap.parse_args()

    pages_dir = Path(args.pages_dir)
    raw_dir = Path(args.raw_dir)
    data_dir = HERE / "data"
    data_dir.mkdir(exist_ok=True)

    print("Parsing saved 414 list pages...")
    all_rows = parse_rows_from_pages(pages_dir)
    print(f"  total rows = {len(all_rows)}")

    nev_passenger = [r for r in all_rows if bsd.is_nev_passenger(r)]
    print(f"  NEV passenger rows = {len(nev_passenger)}")
    for r in nev_passenger:
        print(f"    - {r['产品型号']} | {r['产品名称']} | {r['企业名称']} | {r['产品商标']}")

    models = [r.get("产品型号", "") for r in nev_passenger]
    dupes = {m for m in models if models.count(m) > 1}
    if dupes:
        raise SystemExit(f"self-check FAIL: duplicate models {dupes}")

    print("Enriching details...")
    details = enrich_details(nev_passenger)
    ok = sum(1 for d in details if not d.get("详情抓取错误"))
    print(f"  details ok {ok}/{len(details)}")

    tax = parse_tax93_draft(raw_dir)
    print(f"  tax93 PHEV rows = {len(tax)}")
    details = bsd.merge_records(details, tax)

    (data_dir / "list_414_all.json").write_text(
        json.dumps(all_rows, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    (data_dir / "list_414_nev_passenger.json").write_text(
        json.dumps(nev_passenger, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    (data_dir / "details_414.json").write_text(
        json.dumps(details, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    print(f"Wrote {data_dir}\\list_414_all.json / list_414_nev_passenger.json / details_414.json")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    main()
