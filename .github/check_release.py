"""Check published TA data against the release manifest, from the repo root."""
import hashlib
import json
from pathlib import Path

from openpyxl import load_workbook

manifest = json.loads(Path("project_manifest.json").read_text(encoding="utf-8"))
report = json.loads(Path("audit-output/data_audit_report.json").read_text(encoding="utf-8"))
data = report["dataset"]
source = Path(manifest["source"])
published = Path(manifest["published"])
digest = report["input"]["sha256"]
if digest != hashlib.sha256(source.read_bytes()).hexdigest() or digest != manifest["sha256"]:
    raise ValueError("管线、交付和版本清单的 SHA-256 不一致")
if published.name != report["input"]["filename"]:
    raise ValueError("交付文件名已变化")
for field in ("records", "columns"):
    if data[field] != manifest[field]:
        raise ValueError(field)
if manifest.get("preview") is None:
    expected_batches = list(range(manifest["first"], manifest["official"] + 1))
    summary = "{version} · {records:,} 行 × {columns} 列 · {first}–{official} 全正式".format(**manifest)
else:
    if manifest["official"] + 1 != manifest["preview"]:
        raise ValueError("请核对公示与正式批次")
    expected_batches = list(range(manifest["first"], manifest["preview"] + 1))
    summary = ("{version} · {records:,} 行 × {columns} 列 · "
               "{first}–{official} 正式 + {preview} 公示").format(**manifest)
if sorted(map(int, data["batches"])) != expected_batches:
    raise ValueError("批次不连续或范围变化")
if summary not in Path("README.md").read_text(encoding="utf-8"):
    raise ValueError("README 缺少 " + summary)
book = load_workbook(published, read_only=True, data_only=True)
rows = book[report["input"]["worksheet"]].values
headers = next(rows)
batch, model = map(headers.index, ("批次", "产品型号"))
seen = set()
missing = []
for line, row in enumerate(rows, 2):
    key = row[batch], row[model]
    if not key[1]:
        missing.append(line)
    elif key in seen:
        raise ValueError(f"重复批次和型号，行 {line}")
    seen.add(key)
if missing:
    print(f"::warning::产品型号缺失，需人工复核行 {missing}")
if len(missing) > manifest["missing_model_limit"]:
    raise ValueError("缺失型号数量超出基线")
print(summary)
