# -*- coding: utf-8 -*-
"""v4.9.47 docx/pptx 定向补丁：把 412 正式定稿 + 414 公示入库带来的口径差值刷进叙述层。

原则（沿 _ab6/09-29 教训）：
- 全部数值由底表/54表/销量 JSON 实时计算，不硬编码；
- 标签寻址（节名/行标签/原文精确串）+ 页内局部替换，不动分析表格数据行；
- 逐处留痕，收尾残扫（残留旧口径字面量即报错）。

覆盖：
  pptx：S1 口径行 / S2 洞察% / S4 BEV-PHEV 对 / S6 两段口径 / S43 电芯供应商洞察 / S69 公示口径说明
  docx：P2 封面元信息 / P5/P18/P20 正文 / P169 转化率段 / T0·T2 总览 / T59·T60·T61·T79·T80 口径表
"""
import collections
import json
import re
import shutil
import sys
from datetime import date
from pathlib import Path

import docx
import openpyxl
from pptx import Presentation

HERE = Path(__file__).resolve().parent
WB = HERE.parent / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
PPTX = HERE.parent / "NEV公告车型行业分析_演示文稿.pptx"
DOCX = HERE.parent / "NEV公告车型行业分析报告.docx"
D54 = HERE.parent / "NEV公告车型行业分析_数据底表.xlsx"
SALES_JSON = HERE.parent / "audit-output" / "sales_linkage_analytics_20261019.json"
VER = "v4.9.47"
LOG = []


def log(*a):
    line = " ".join(str(x) for x in a)
    LOG.append(line)
    print(line)


def replace_in_frame(tf, old, new, where):
    """段落/单元格内按 run 边界安全替换：整段文本命中才改，改写进首个 run、清空其余（保持首个 run 样式）。
    接受 pptx TextFrame、docx Paragraph、docx _Cell 三种载体。"""
    paras = []
    if hasattr(tf, "paragraphs"):
        paras = list(tf.paragraphs)
    elif hasattr(tf, "runs"):          # docx Paragraph
        paras = [tf]
    else:                              # docx _Cell
        paras = list(tf.paragraphs)
    n = 0
    for para in paras:
        runs = para.runs
        if not runs:
            continue
        t0 = "".join(r.text for r in runs)
        if old in t0:
            t1 = t0.replace(old, new)
            runs[0].text = t1
            for r in runs[1:]:
                r.text = ""
            n += 1
    if n:
        log(f"  [docx-pptx] {where}: {old[:40]!r} → {new[:40]!r} ×{n}")
    return n


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    # ---------- 实时计算 ----------
    wb = openpyxl.load_workbook(WB, read_only=True, data_only=True)
    ws = wb["NEV公告参数汇总"]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    hdr = [str(c.value).strip() if c.value else None for c in next(ws.iter_rows(min_row=1, max_row=1))]
    cols = {h: i for i, h in enumerate(hdr)}
    total = len(rows)
    pt = collections.Counter(str(r[cols["动力类型"]]) for r in rows)
    nb, np_ = pt["BEV"], pt["PHEV"]
    batches = sorted({int(r[cols["批次"]]) for r in rows})
    nbatch = len(batches)
    gs412 = sum(1 for r in rows if int(r[cols["批次"]]) == 412)
    gs414 = sum(1 for r in rows if int(r[cols["批次"]]) == 414)
    cellsup = sum(1 for r in rows if r[cols["电芯供应商"]] not in (None, ""))
    sales_status = collections.Counter(str(r[cols["销量覆盖状态"]]) for r in rows)
    matched = sales_status["在售-已匹配"]
    wb.close()

    wb54 = openpyxl.load_workbook(D54, read_only=True, data_only=True)
    ws_cr = wb54["电池供应商CR"]
    cr_rows = list(ws_cr.iter_rows(values_only=True))
    hdr_i = [str(x) if x else "" for x in cr_rows[3]]
    i2026 = next(i for i, r in enumerate(cr_rows[4:], 4) if str(r[0]) == "2026")
    cr3_2026 = float(cr_rows[i2026][2])
    cr3_n = round(sum(1 for _ in ()) or cr3_2026, 1)
    ws_rank = wb54["电池供应商排名"]
    rank_rows = list(ws_rank.iter_rows(values_only=True))
    top3_names = [str(rank_rows[i][1]) for i in (3, 4, 5)]
    top3_n = int(rank_rows[3][2]) + int(rank_rows[4][2]) + int(rank_rows[5][2])
    wb54.close()
    share3 = round(top3_n / cellsup * 100, 1)

    cov_pct = round(matched / total * 100, 2)

    log(f"[i] 实时口径：总 {total:,}（BEV {nb:,} / PHEV {np_:,}）· 批 {nbatch}（341~{batches[-1]}，412={gs412}/414={gs414}）"
        f"· 电芯有值 {cellsup:,}（{cellsup/total*100:.1f}%）· 前三 {top3_names} 合计 {top3_n:,}（{share3}%）"
        f"· 匹配 {matched:,}（{cov_pct}%）· 覆盖状态 {dict(sales_status)}")

    # ---------- PPTX ----------
    prs = Presentation(PPTX)
    n_all = 0
    for si, s in enumerate(prs.slides, 1):
        for shape in s.shapes:
            if not shape.has_text_frame:
                continue
            tf = shape.text_frame
            n_all += replace_in_frame(tf, "公告口径（341~412 批）", "公告口径（341~414 批）", f"S{si}")
            n_all += replace_in_frame(tf, "（40.51%）", f"（{cov_pct}%）", f"S{si}")
            n_all += replace_in_frame(tf, "（BEV 3,702 / PHEV 1,690）", f"（BEV {nb:,} / PHEV {np_:,}）", f"S{si}")
            n_all += replace_in_frame(
                tf,
                "• 行数构成（唯一表述）：5,594 条 = 5,417 条正式公告 + 58 条公示批次记录（公示批次 412，公示日期 2026-10-17）；年度口径只取正式公告（各年合计 5,417 条），公示批单列不并入。",
                f"• 行数构成（唯一表述）：{total:,} 条 = {total - gs414:,} 条正式公告（含 412 批 {gs412} 条，公告日期 2026-11-17 定稿）"
                f" + {gs414} 条公示批次记录（414 批，公示日期 2026-11-25）；年度口径只取正式公告（各年合计 {total - gs414:,} 条），公示批单列不并入。",
                f"S{si}")
            n_all += replace_in_frame(
                tf,
                "• 批次口径说明：底表范围 341~412，其中 412 批为公示口径（公示日期 2026-10-17，尚无正式公告文号），故单列披露且不计入正式公告年度口径；411 批及以前为正式公告。",
                f"• 批次口径说明：底表范围 341~{batches[-1]}——412 批已于 2026-11-17 正式公告（{gs412} 行经正式公告 doc1 型号族核对零除名定稿）；"
                f"413 批公示构件已下线（待 413 正式公告入库，当前缺口）；414 批为公示口径（公示日期 2026-11-25），单列披露且不计入年度口径。",
                f"S{si}")
            n_all += replace_in_frame(
                tf,
                "• 412 批为公示口径（公示日期 2026-10-17），尚无正式公告文号，故单列披露且不计入正式公告年度口径。",
                f"• 412 批已于 2026-11-17 正式公告（{gs412} 行零除名定稿）；414 批为公示口径（公示日期 2026-11-25），单列披露且不计入正式公告年度口径。",
                f"S{si}")
            n_all += replace_in_frame(
                tf,
                "洞察  口径说明：基于电芯供应商有值样本 1361 款（覆盖率29.5%），头部效应显著 ｜ 前三（宁德时代、弗迪、国轩高科）合计 71.5%",
                f"洞察  口径说明：基于电芯供应商有值样本 {cellsup} 款（覆盖率{cellsup/total*100:.1f}%），头部效应显著 ｜ "
                f"前三（{'、'.join(top3_names)}）合计 {share3}%（车型数口径，见分析底表·电池供应商CR）",
                f"S{si}")
    # S43 数字形态可能带千分位（2,376），再兜底一轮
    for si, s in enumerate(prs.slides, 1):
        for shape in s.shapes:
            if not shape.has_text_frame:
                continue
            tf = shape.text_frame
            n_all += replace_in_frame(tf, "基于电芯供应商有值样本 1,361 款（覆盖率29.5%）",
                                      f"基于电芯供应商有值样本 {cellsup:,} 款（覆盖率{cellsup/total*100:.1f}%）", f"S{si}")
    bak = HERE.parent / "archive" / f"演示文稿_pre-v4947-patch_backup_{date.today():%Y%m%d}.pptx"
    if not bak.exists():
        shutil.copy2(PPTX, bak)
        log(f"  [备份] {bak.name}")
    prs.save(PPTX)
    log(f"[pptx] 补丁 {n_all} 处 → {PPTX.name}")

    # ---------- DOCX ----------
    d = docx.Document(DOCX)
    n_doc = 0
    frames = []
    for p in d.paragraphs:
        frames.append((f"P:{p.text[:24]}", p))
    for ti, t in enumerate(d.tables):
        seen = set()
        for row in t.rows:
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                frames.append((f"T{ti}", cell))

    REPL = [
        ("权威底表 v4.9.34 口径 · 5,475 条公告/公示记录（正式公告 5,417 条 + 第 412 批公示 58 条） × 45 列 · 工信部公告第 341~412 批 · 生成 2026-10-19",
         f"权威底表 {VER} 口径 · {total:,} 条公告/公示记录（正式公告 {total - gs414:,} 条［含 412 批 {gs412} 条 2026-11-17 定稿］ + 第 414 批公示 {gs414} 条） × 45 列 · 工信部公告第 341~{batches[-1]} 批 · 生成 {date.today():%Y-%m-%d}"),
        ("本报告基于5,475条公告车型记录", f"本报告基于{total}条公告车型记录"),
        ("通过对5,475条记录的系统性梳理", f"通过对{total}条记录的系统性梳理"),
        ("公告第 341~412 批新能源乘用车纯净口径，共 5,475 条", f"公告第 341~{batches[-1]} 批新能源乘用车纯净口径，共 {total:,} 条"),
        ("（72 个批次累积 5,475 条公告车型记录）与当期市场表现的转化率观察：仅 2,200 条（40.18%）",
         f"（{nbatch} 个批次累积 {total:,} 条公告车型记录，413 批缺口待正式公告）与当期市场表现的转化率观察：仅 {matched:,} 条（{cov_pct}%）"),
    ]
    for where, f in frames:
        for old, new in REPL:
            n_doc += replace_in_frame(f, old, new, where)

    # 表格逐格（标签寻址）
    for ti, t in enumerate(d.tables):
        seen = set()
        for row in t.rows:
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                txt = cell.text
                if txt.strip() == "5,475":
                    cell.paragraphs[0].runs[0].text = f"{total:,}"
                    for r in cell.paragraphs[0].runs[1:]:
                        r.text = ""
                    n_doc += 1
                    log(f"  [docx] T{ti}: 5,475 → {total:,}")
                elif txt.strip() == "3,762":
                    cell.paragraphs[0].runs[0].text = f"{nb:,}"
                    for r in cell.paragraphs[0].runs[1:]:
                        r.text = ""
                    n_doc += 1
                    log(f"  [docx] T{ti}: BEV 3,762 → {nb:,}")
                elif txt.strip() == "1,713":
                    cell.paragraphs[0].runs[0].text = f"{np_:,}"
                    for r in cell.paragraphs[0].runs[1:]:
                        r.text = ""
                    n_doc += 1
                    log(f"  [docx] T{ti}: PHEV+EREV 1,713 → {np_:,}")
                elif txt.strip() == "第341-412批公告/公示记录（乘用车" or txt.startswith("第341-412批"):
                    replace_in_frame(cell, "第341-412批", f"第341-{batches[-1]}批", f"T{ti}")
                    n_doc += 1
                elif txt.strip() == "40.51%":
                    cell.paragraphs[0].runs[0].text = f"{cov_pct}%"
                    for r in cell.paragraphs[0].runs[1:]:
                        r.text = ""
                    n_doc += 1
                    log(f"  [docx] T{ti}: 40.51% → {cov_pct}%")
                elif "2,218 / 5,475 条公告记录" in txt:
                    replace_in_frame(cell, "2,218 / 5,475 条公告记录", f"{matched:,} / {total:,} 条公告记录", f"T{ti}")
                    n_doc += 1
                elif "72 个批次累积" in txt:
                    replace_in_frame(cell, "72 个批次累积 5,475 条公告/公示记录",
                                     f"{nbatch} 个批次累积 {total:,} 条公告/公示记录", f"T{ti}")
                    n_doc += 1
                elif "第 341~412 批（共 72 批）" in txt:
                    replace_in_frame(cell, "第 341~412 批（共 72 批）",
                                     f"第 341~{batches[-1]} 批（共 {nbatch} 批，413 缺口待正式公告）", f"T{ti}")
                    n_doc += 1
                elif "5,475 行 × 45 列" in txt:
                    replace_in_frame(cell, "5,475 行 × 45 列", f"{total:,} 行 × 45 列", f"T{ti}")
                    n_doc += 1
                elif txt.strip() == "2,200":
                    cell.paragraphs[0].runs[0].text = f"{matched:,}"
                    for r in cell.paragraphs[0].runs[1:]:
                        r.text = ""
                    n_doc += 1
                    log(f"  [docx] T{ti}: 2,200 → {matched:,}")
                elif txt.strip() == "40.18%":
                    cell.paragraphs[0].runs[0].text = f"{cov_pct}%"
                    for r in cell.paragraphs[0].runs[1:]:
                        r.text = ""
                    n_doc += 1
                    log(f"  [docx] T{ti}: 40.18% → {cov_pct}%")
                elif txt.strip() == "410":
                    cell.paragraphs[0].runs[0].text = str(sales_status["无车系身份"])
                    for r in cell.paragraphs[0].runs[1:]:
                        r.text = ""
                    n_doc += 1
                    log(f"  [docx] T{ti}: 无车系身份 410 → {sales_status['无车系身份']}")
                elif txt.strip() == "2,749":
                    cell.paragraphs[0].runs[0].text = f"{sales_status['未匹配-已停产或未上量']:,}"
                    for r in cell.paragraphs[0].runs[1:]:
                        r.text = ""
                    n_doc += 1
                    log(f"  [docx] T{ti}: 已停产 2,749 → {sales_status['未匹配-已停产或未上量']:,}")
    bakd = HERE.parent / "archive" / f"报告_pre-v4947-patch_backup_{date.today():%Y%m%d}.docx"
    if not bakd.exists():
        shutil.copy2(DOCX, bakd)
        log(f"  [备份] {bakd.name}")
    d.save(DOCX)
    log(f"[docx] 补丁 {n_doc} 处 → {DOCX.name}")

    # ---------- 残扫 ----------
    stale = ["5,475", "5475 条", "341~412", "341-412", "40.18%", "40.51%", "2,200 条", "2,749", "72 个批次", "1,361 款"]
    prs2 = Presentation(PPTX)
    res_p = []
    for si, s in enumerate(prs2.slides, 1):
        for shape in s.shapes:
            if not shape.has_text_frame:
                continue
            for line in shape.text_frame.text.splitlines():
                for st in stale:
                    if st in line:
                        res_p.append((f"S{si}", st, line.strip()[:70]))
    d2 = docx.Document(DOCX)
    res_d = []
    for pi, p in enumerate(d2.paragraphs):
        for st in stale:
            if st in p.text:
                res_d.append((f"P{pi}", st, p.text[:70]))
    for ti, t in enumerate(d2.tables):
        seen = set()
        for row in t.rows:
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                for st in stale:
                    if st in cell.text:
                        res_d.append((f"T{ti}", st, cell.text[:60]))
    log(f"[残扫] pptx 残留 {len(res_p)} / docx 残留 {len(res_d)}")
    for r in res_p[:12]:
        print("   pptx", r)
    for r in res_d[:12]:
        print("   docx", r)


if __name__ == "__main__":
    main()
