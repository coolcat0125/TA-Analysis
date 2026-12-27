# -*- coding: utf-8 -*-
"""v4.9.49 发布：管线工作区构建件 → 00_交付总目录（单向 06→00，保留 2 件 2026Q4 KEEP 历史快照，
共 9 件），并重算 03_核查与台账/发布清单.json（逐件 sha256）。"""
import hashlib
import json
import shutil
import sys
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
WS = HERE.parent
ROOT = WS.parents[1]
OUT = ROOT / "00_交付总目录"

MAP = [
    ("01_数据总表/NEV公告参数汇总表（341~412批）.xlsx", "NEV公告参数汇总表_合并版（341~412批）.xlsx"),
    ("02_分析交付物/NEV公告车型行业分析_数据底表.xlsx", "NEV公告车型行业分析_数据底表.xlsx"),
    ("02_分析交付物/NEV公告数据看板.html", "NEV公告数据看板.html"),
    ("02_分析交付物/NEV公告数据看板_发布版.html", "NEV公告数据看板_发布版.html"),
    ("02_分析交付物/NEV公告车型行业分析_移动版.html", "NEV公告车型行业分析_移动版.html"),
    ("02_分析交付物/NEV公告车型行业分析报告.docx", "NEV公告车型行业分析报告.docx"),
    ("02_分析交付物/NEV公告车型行业分析_演示文稿.pptx", "NEV公告车型行业分析_演示文稿.pptx"),
]

KEEP = [
    ("02_分析交付物/NEV公告车型行业分析_2026Q4.docx", "NEV公告车型行业分析_2026Q4.docx"),
    ("02_分析交付物/NEV公告车型行业分析_2026Q4_v12.pptx", "NEV公告车型行业分析_2026Q4_v12.pptx"),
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

    for dest_rel, src_name in KEEP:
        dst = OUT / dest_rel
        if not dst.exists():
            src = WS / src_name
            if src.exists():
                shutil.copy2(src, dst)
        if dst.exists():
            items.append({
                "name": dest_rel,
                "size": dst.stat().st_size,
                "sha256": sha256(dst),
                "published_at": ts.isoformat(timespec="seconds"),
                "source": f"06_自动化与工具/管线工作区/{src_name}（KEEP 历史版本快照 v4.9.36 期冻结，随发布清单留档不重生成）",
            })
            print(f"[=] {dest_rel}  {dst.stat().st_size:,} B  {sha256(dst)[:12]}… (KEEP)")

    manifest = OUT / "03_核查与台账" / "发布清单.json"
    old = json.loads(manifest.read_text(encoding="utf-8"))
    parts = []
    for seg in (old.get("rule", "") or "").split("｜"):
        seg = seg.strip()
        if seg and seg not in parts:
            parts.append(seg)
    note = "v4.9.67（2026-12-27 · R5）：消化 verify_consistency 残余告警（WARN 226→186，W5 27→0，W4 39→26）并清理 636 格 BEV 残留燃油/发动机值（B状态油耗 610 + 发动机功率 14 + 发动机生产企业 12 → 不适用(BEV)）、13 格 414_doc3 官方 B 状态油耗补缺、31 行 组n=32 假哪吒U共识清理（128 格）；同步升级 verify_consistency W3 回归守卫并全链重刷发布 9 件。"
    if note not in parts:
        parts.append(note)
    manifest.write_text(json.dumps({
        "generated_at": ts.isoformat(timespec="seconds"),
        "rule": "｜".join(parts),
        "count": len(items),
        "items": items,
    }, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"[✓] 发布 {len(items)} 件，清单重算 → {manifest.name}")


if __name__ == "__main__":
    main()
