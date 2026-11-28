# -*- coding: utf-8 -*-
"""v4.9.47 发布：管线工作区构建件 → 00_交付总目录（单向 06→00，修 _w37 已知反向 bug 的做法），
并重算 03_核查与台账/发布清单.json（逐件 sha256）。"""
import hashlib
import json
import shutil
import sys
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
WS = HERE.parent                      # 管线工作区
ROOT = WS.parents[1]                  # TA-Analysis 根（scan→管线工作区→06_自动化与工具→根）
OUT = ROOT / "00_交付总目录"

# 目标名 → 源名（发布副本命名沿用既有口径：数据总表不带「合并版」）
MAP = [
    ("01_数据总表/NEV公告参数汇总表（341~412批）.xlsx", "NEV公告参数汇总表_合并版（341~412批）.xlsx"),
    ("02_分析交付物/NEV公告车型行业分析_数据底表.xlsx", "NEV公告车型行业分析_数据底表.xlsx"),
    ("02_分析交付物/NEV公告数据看板.html", "NEV公告数据看板.html"),
    ("02_分析交付物/NEV公告数据看板_发布版.html", "NEV公告数据看板_发布版.html"),
    ("02_分析交付物/NEV公告车型行业分析_移动版.html", "NEV公告车型行业分析_移动版.html"),
    ("02_分析交付物/NEV公告车型行业分析报告.docx", "NEV公告车型行业分析报告.docx"),
    ("02_分析交付物/NEV公告车型行业分析_演示文稿.pptx", "NEV公告车型行业分析_演示文稿.pptx"),
]


def sha256(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ts = datetime.now().astimezone()
    items = []
    for dest_rel, src_name in MAP:
        src = WS / src_name
        dst = OUT / dest_rel
        if not src.exists():
            raise SystemExit(f"[FATAL] 源缺失：{src}")
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        if sha256(src) != sha256(dst):
            raise SystemExit(f"[FATAL] 发布副本 sha 不一致：{dst}")
        items.append({
            "name": dest_rel,
            "size": dst.stat().st_size,
            "sha256": sha256(dst),
            "published_at": ts.isoformat(timespec="seconds"),
            "source": f"06_自动化与工具/管线工作区/{src_name}（发布副本，勿在此编辑）",
        })
        print(f"[+] {dest_rel}  {dst.stat().st_size:,} B  {sha256(dst)[:12]}…")
    manifest = OUT / "03_核查与台账" / "发布清单.json"
    old = json.loads(manifest.read_text(encoding="utf-8"))
    manifest.write_text(json.dumps({
        "generated_at": ts.isoformat(timespec="seconds"),
        "rule": old.get("rule", "") + "｜v4.9.47（2026-11-28）：412 正式定稿 + 414 公示入库后全链重生成发布。",
        "count": len(items),
        "items": items,
    }, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"[✓] 发布 {len(items)} 件，清单重算 → {manifest.name}")


if __name__ == "__main__":
    main()
