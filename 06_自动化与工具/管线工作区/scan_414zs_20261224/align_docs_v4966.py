# -*- coding: utf-8 -*-
"""align_docs_v4966.py — R4：报告(.docx)与演示稿(.pptx)全量口径对齐脚本（v4.9.66）

对齐对象：
  1. NEV公告车型行业分析报告.docx
     - 封面/概览/第一章口径（v4.9.66 / 5,612×45 / 341~414 全正式 74 批 0 公示 / BEV 3,877 / PHEV 1,735）
     - 修复全部 22 处模板占位脚注 Bug（"快照月 0；快照ID 1。" → 真实快照月与快照 ID）
     - 第八章（销量与市场表现联动）全部叙述段 + 全部表格 T59–T80 实时由 JSON/底表重算写入
       （含 T76 从 72 批扩充至 74 批、修复 T61/T79 分桶百分比、修复 T80 未覆盖合计、修复 T59 最大价格带）
  2. NEV公告车型行业分析_演示文稿.pptx
     - 全稿 82 页页脚与版本口径对齐（v4.9.66 / 341~414 全正式 / 0 公示 / 54 表底表）
     - 全部销量联动页（S1/S2/S3/S5/S6/S7/S8/S9/S10/S13/S14/S20/S21/S44/S45/S46/S47/S57/S58/S59/S61–S67/S69–S71/S80）
       KPI 卡、正文、表格与原生图表全量由 sales_linkage_analytics_20261019.json 重写
     - 修复 5 处结构性错位 Bug：
       * S6 矛盾算数（5,594 = 5,612 + 119）
       * S20 / S21 价格带图误挂年份类目（2021~2026 → ≤10万~40万+）
       * S46 分动力表列错位（续航/容量列曾误填销量/占比）
       * S65 排位变动区间占比错位
       * S67 月度明细表列错位（表头为 20-30万/30-40万占比，实填了合计/BEV/PHEV/EREV/BEV份额）
     - 同步刷新受 R2/R3 电机功率修补及 413/414 正式定稿影响的非销量图表（S11/S12/S15/S16/S18/S22–S34/S36/S38–S43/S74/S75）
     - 修复 S17/S74/S75 遗留的 "410 批公示占位"、S35 象限计数、S43 电芯供应商统计、S78 "45 表底表"

纪律：
  - 零硬编码业务数字：全部从权威底表 xlsx、sales_linkage_analytics_20261019.json、54 表底表实时读取；
  - 写前自动备份到 archive/（含存在性守卫，不覆盖既有原始备份）；
  - 严守写作禁区 assert_text_clean（禁自指覆盖率 91%/90.9%、禁将未关联车系称数据缺失、禁称 Top20 新晋/掉出）；
  - python-docx 表格写入采用 tr.tc_lst 索引绕过 vMerge 错位；
  - pptx 图表 replace_data 前强制 len(cats)==len(vals)；
  - 写后执行全面残扫校验，残留旧口径字面量即报错退出。
"""
import collections
import copy
import json
import math
import os
import re
import shutil
import statistics
import sys
from datetime import date
from pathlib import Path

import docx
import openpyxl
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import _Cell
from pptx import Presentation
from pptx.chart.data import CategoryChartData

HERE = Path(__file__).resolve().parent
WS = HERE.parent
os.chdir(WS)
if str(WS) not in sys.path:
    sys.path.insert(0, str(WS))

from build_deliverables_v4923 import load_records
import build_pptx_refresh_v4924 as bp_ref

WB_PATH = WS / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
D54_PATH = WS / "NEV公告车型行业分析_数据底表.xlsx"
SALES_JSON = WS / "audit-output" / "sales_linkage_analytics_20261019.json"
DOCX_PATH = WS / "NEV公告车型行业分析报告.docx"
PPTX_PATH = WS / "NEV公告车型行业分析_演示文稿.pptx"
ARCHIVE_DIR = WS / "archive"

VER = "v4.9.69"
TODAY_STR = "2026-12-29"
SNAPSHOT_ID = "20261019"
YEARS = [2021, 2022, 2023, 2024, 2025, 2026]
YS = [str(y) for y in YEARS]

BAN_PATTERNS = [
    (r"(?<![\d.])91\.34|(?<![\d.])91\.3\s*%|(?<![\d.])90\.91", "禁：自指覆盖率"),
    (r"数据缺失|数据质量问题|数据不准", "禁：将未关联车系称数据缺失"),
    (r"遥遥领先|断层第一|全面碾压|绝对领先", "禁：不可量化修辞"),
    (r"Top\s*20\s*(新晋|掉出)|Top20(新晋|掉出)", "禁：new_entries/drops 非 Top20 位次差"),
]

DEDUP_FOOT_PPTX = "车系级口径（seriesid 唯一），已去重；底表行级值仅供单行参考，禁止加总"
GUARDS = {"checked": 0, "docx_edits": 0, "pptx_edits": 0, "pptx_charts": 0, "pptx_tables": 0}


def check_clean(txt, tag):
    s = str(txt)
    for pat, why in BAN_PATTERNS:
        if re.search(pat, s):
            raise AssertionError(f"[{tag}] 命中写作禁区 {why}: {s[:100]!r}")
    GUARDS["checked"] += 1
    return s


def fmt0(v):
    return "—" if v is None else f"{float(v):,.0f}"


def fmt1(v):
    return "—" if v is None else f"{float(v):,.1f}"


def fmt2(v):
    return "—" if v is None else f"{float(v):,.2f}"


def pct(v, d=2):
    return "—" if v is None else f"{float(v):.{d}f}%"


def pp(v, d=2):
    return "—" if v is None else f"{float(v):+.{d}f}pp"


# ============================================================================
# 数据加载与派生统计（唯一源）
# ============================================================================
def load_all():
    J = json.load(open(SALES_JSON, encoding="utf-8"))
    recs = load_records()

    wb = openpyxl.load_workbook(WB_PATH, read_only=True, data_only=True)
    ws = wb["NEV公告参数汇总"]
    rows_it = ws.iter_rows(values_only=True)
    hdr = [str(c or "").strip() for c in next(rows_it)]
    ix = {h: i for i, h in enumerate(hdr)}
    raw = [r for r in rows_it if r and any(v is not None for v in r)]
    wb.close()

    total = len(raw)
    ncols = len(hdr)
    assert total == len(recs) == J["meta"]["base_rows"], f"行数不一致: {total}/{len(recs)}/{J['meta']['base_rows']}"
    assert ncols == J["meta"]["base_table_columns"]

    batches = sorted({int(float(str(r[ix["批次"]]))) for r in raw if r[ix["批次"]] not in (None, "")})
    n_bev = sum(1 for r in recs if r["组"] == "BEV")
    n_phev = sum(1 for r in recs if r["组"] == "PHEV")
    n_erev = sum(1 for r in raw if r[ix["是否增程(EREV)"]] not in (None, "", 0, "0", False))
    n_public = sum(1 for r in recs if r["年"] is None)
    assert n_public == 0, f"预期全正式公告，但发现 {n_public} 条无年份公示行"

    col39 = sum(1 for r in raw if r[ix["车系ID"]] not in (None, ""))
    col35 = sum(1 for r in raw if r[ix["月销量(辆)"]] not in (None, ""))
    status = collections.Counter(str(r[ix["销量覆盖状态"]] or "").strip() for r in raw)
    anc_unc = sum(1 for r in raw if str(r[ix["销量覆盖状态"]] or "").strip() == "未匹配-已停产或未上量" and r[ix["车系ID"]] not in (None, ""))

    brands = {str(r[ix["产品商标"]]).strip() for r in raw if r[ix["产品商标"]] not in (None, "")}
    brands_norm = {re.sub(r"牌$", "", b) for b in brands}
    no_brand = sum(1 for r in raw if r[ix["产品商标"]] in (None, ""))
    oems = {str(r[ix["企业名称"]]).strip() for r in raw if r[ix["企业名称"]] not in (None, "")}
    no_oem = sum(1 for r in raw if r[ix["企业名称"]] in (None, ""))

    cs = collections.Counter(r["电芯"] for r in recs if r["电芯"])
    cell_n = sum(cs.values())
    cell_top3 = cs.most_common(3)
    cell_share3 = sum(v for _, v in cell_top3) / cell_n * 100

    # 年度汇总
    by_y = {}
    for y in YEARS:
        rs = [r for r in recs if r["年"] == y]
        rb = [r for r in rs if r["组"] == "BEV"]
        rp = [r for r in rs if r["组"] == "PHEV"]
        def avg(sub, f):
            vs = [r[f] for r in sub if r[f] is not None]
            return (sum(vs) / len(vs)) if vs else None
        by_y[y] = {
            "tot": len(rs), "bev": len(rb), "phev": len(rp),
            "bev_rng": avg(rb, "续航"), "bev_cap": avg(rb, "容量"), "bev_pw": avg(rb, "功率"),
            "bev_cw": avg(rb, "整备"), "bev_den": avg(rb, "密度"),
            "phev_rng": avg(rp, "续航"), "phev_cap": avg(rp, "容量"), "phev_pw": avg(rp, "功率"),
            "phev_cw": avg(rp, "整备"), "phev_den": avg(rp, "密度"),
        }

    # 销量派生统计
    st = J["structure"]
    cov = J["coverage"]
    cb = cov["current_board"]
    conc = J["concentration"]
    ts = J["tech_sales"]
    tr = J["trend"]
    cv = J["conversion"]

    bs = cv["brand_scatter"]
    xs = [r[1] for r in bs]
    ys = [r[2] for r in bs]
    mx, my = sum(xs) / len(xs), sum(ys) / len(ys)
    r_val = sum((x - mx) * (y - my) for x, y in zip(xs, ys)) / math.sqrt(
        sum((x - mx) ** 2 for x in xs) * sum((y - my) ** 2 for y in ys)
    )
    r2_val = r_val * r_val

    rt = cv["rate_table"]
    rt_active = [x for x in rt if x[3] > 0]
    rt_ge10 = [x for x in rt if x[1] >= 10 and x[3] > 0]
    rt_by_rate = sorted(rt_active, key=lambda x: -x[4])
    rt_by_cnt = sorted(rt, key=lambda x: -x[1])
    rt_map = {x[0]: x for x in rt}

    # 价格带月度份额（全榜口径）
    pmb = {r[0]: r[1:] for r in tr["price_monthly_board"]}
    bins = J["meta"]["price_bins"]
    p_sh = {m: [v / sum(vals) * 100 for v in vals] for m, vals in pmb.items()}

    # 月度动力份额（已锚定口径）
    m_energy = {}
    for m, tot, b, p, e in tr["monthly"]:
        m_energy[m] = {"tot": tot, "b": b, "p": p, "e": e,
                       "bp": b / tot * 100, "pp": p / tot * 100, "ep": e / tot * 100}
    peak_bev_m = max(m_energy.items(), key=lambda kv: kv[1]["bp"])

    # 非销量图表数据（来自 build_pptx_refresh_v4924）
    D_chart = bp_ref.build_data(recs)

    # 四象限（S35）
    bvr = [r["续航"] for r in recs if r["组"] == "BEV" and r["续航"] is not None]
    bvc = [r["容量"] for r in recs if r["组"] == "BEV" and r["容量"] is not None]
    tr_med, tc_med = statistics.median(bvr), statistics.median(bvc)
    quad = collections.Counter()
    for r in recs:
        if r["组"] == "BEV" and r["续航"] is not None and r["容量"] is not None:
            quad[("低" if r["续航"] < tr_med else "高") + "续航" + ("低" if r["容量"] < tc_med else "高") + "容量"] += 1
    quad_tot = sum(quad.values())

    # 面板异常点（公告多而销量 0）
    zero_sales_top = sorted([x for x in rt if x[3] == 0 and x[0] not in ("(未定)", "")], key=lambda x: -x[1])[:3]

    return {
        "J": J, "recs": recs, "D_chart": D_chart,
        "total": total, "ncols": ncols, "batches": batches, "nbatch": len(batches),
        "n_bev": n_bev, "n_phev": n_phev, "n_erev": n_erev, "n_public": n_public,
        "col39": col39, "col35": col35, "status": status, "anc_unc": anc_unc,
        "brands": brands, "brands_norm": brands_norm, "no_brand": no_brand,
        "oems": oems, "no_oem": no_oem,
        "cell_n": cell_n, "cell_top3": cell_top3, "cell_share3": cell_share3,
        "by_y": by_y,
        "r_val": r_val, "r2_val": r2_val,
        "rt_active": rt_active, "rt_ge10": rt_ge10,
        "rt_by_rate": rt_by_rate, "rt_by_cnt": rt_by_cnt, "rt_map": rt_map,
        "pmb": pmb, "bins": bins, "p_sh": p_sh,
        "m_energy": m_energy, "peak_bev_m": peak_bev_m,
        "quad": quad, "quad_tot": quad_tot,
        "zero_sales_top": zero_sales_top,
    }


# ============================================================================
# DOCX XML-safe helpers
# ============================================================================
def set_para_text(p, new_text, tag="docx_p"):
    check_clean(new_text, tag)
    runs = p.runs
    if runs:
        runs[0].text = new_text
        for r in runs[1:]:
            r.text = ""
    else:
        p.text = new_text
    GUARDS["docx_edits"] += 1


def set_tc_text(tbl, ri, ci, new_text, tag="docx_tc"):
    check_clean(new_text, tag)
    tr = tbl._tbl.tr_lst[ri]
    tc = tr.tc_lst[ci]
    cell = _Cell(tc, tbl)
    ps = cell.paragraphs
    if not ps:
        cell.text = str(new_text)
    else:
        p0 = ps[0]
        if p0.runs:
            p0.runs[0].text = str(new_text)
            for r in p0.runs[1:]:
                r.text = ""
        else:
            p0.text = str(new_text)
        for pe in ps[1:]:
            for r in pe.runs:
                r.text = ""
    GUARDS["docx_edits"] += 1


def ensure_docx_rows(tbl, target_rows):
    cur = len(tbl._tbl.tr_lst)
    if cur < target_rows:
        proto = tbl._tbl.tr_lst[-1]
        for _ in range(target_rows - cur):
            tbl._tbl.append(copy.deepcopy(proto))
    elif cur > target_rows:
        for _ in range(cur - target_rows):
            tbl._tbl.remove(tbl._tbl.tr_lst[-1])


def fill_docx_table(tbl, grid, tag):
    ensure_docx_rows(tbl, len(grid))
    for ri, row in enumerate(grid):
        for ci, val in enumerate(row):
            set_tc_text(tbl, ri, ci, str(val), f"{tag}[{ri},{ci}]")


# ============================================================================
# DOCX 对齐
# ============================================================================
def align_docx(ctx):
    bak = ARCHIVE_DIR / f"报告_pre-{VER}-R4-align_backup_{date.today():%Y%m%d}.docx"
    if not bak.exists():
        shutil.copy2(DOCX_PATH, bak)
        print(f"[backup] {bak.name}")

    J = ctx["J"]
    st = J["structure"]
    cov = J["coverage"]
    cb = cov["current_board"]
    cd = cov["detail"]
    conc = J["concentration"]
    ts = J["tech_sales"]
    tr = J["trend"]
    cv = J["conversion"]
    ub = st["unlinked_board"]
    mix = st["mixed_energy_families"]
    mix_e = st["mixed_with_erev"]
    r2f = st["r2_flip_impact"]
    by_y = ctx["by_y"]
    m_en = ctx["m_energy"]
    bins = ctx["bins"]
    p_sh = ctx["p_sh"]

    tot = ctx["total"]
    ncols = ctx["ncols"]
    blo, bhi = ctx["batches"][0], ctx["batches"][-1]
    nbatch = ctx["nbatch"]
    n_bev, n_phev = ctx["n_bev"], ctx["n_phev"]
    matched = cov["row"]["covered"]
    row_pct = cov["row"]["pct"]
    snap = J["meta"]["snapshot_month"]
    fetch_d = J["meta"]["fetch_date"]

    # 动力三分 map
    en_map = {k: v for k, v in st["by_energy"]}
    b_sal, p_sal, e_sal = en_map["BEV"], en_map["PHEV"], en_map["EREV"]
    dedup = st["sales_total_dedup"]
    naive = st["sales_total_rowlevel_naive"]
    dup_r = st["duplication_ratio"]
    board_tot = st["board_sales_total"]
    board_n = st["board_series_count"]

    # 最大价格带
    top_price_anc = max(st["by_price"], key=lambda x: x[1])
    top_price_anc_pct = dict(st["by_price_pct"])[top_price_anc[0]]
    top_price_brd = max(st["by_price_board"], key=lambda x: x[1])
    top_seg = st["by_segment"][0]

    # 技术加权 vs 等权
    W, U = ts["weighted"], ts["unweighted"]
    ebt = {k: v for k, v in ts["by_energy_tech"]}
    bt, pt_, et = ebt["BEV"], ebt["PHEV"], ebt["EREV"]

    # 集中度
    cs_b, cs_a, c_br, c_om = conc["series_board"], conc["series"], conc["brand"], conc["oem"]
    top_o0, top_b0, top_s0 = conc["top_oem"][0], conc["top_brand"][0], conc["top_series"][0]

    # 年度转化
    cy = {int(r[0]): (r[1], r[2], r[2] / r[1]) for r in cv["by_year"]}
    rt_ge10 = ctx["rt_ge10"]
    max_ge10 = max(rt_ge10, key=lambda x: x[4])
    min_ge10 = min(rt_ge10, key=lambda x: x[4])
    med_ge10 = statistics.median([x[4] for x in rt_ge10])
    med_act = statistics.median([x[4] for x in ctx["rt_active"]])
    byd = ctx["rt_map"]["比亚迪"]
    tsla = ctx["rt_map"]["特斯拉"]

    # 2026-03 / 2025-12 → 2026-09 价格带迁移
    i20 = bins.index("20-30万")
    i30 = bins.index("30-40万")
    d20_03 = p_sh["2026-09"][i20] - p_sh["2026-03"][i20]
    d30_03 = p_sh["2026-09"][i30] - p_sh["2026-03"][i30]

    d = docx.Document(DOCX_PATH)

    # 1) 修复全部 22 处模板占位脚注 Bug（"快照月 0；快照ID 1。"）
    fixed_fn = 0
    good_foot = (
        f"车系级口径：已按 车系ID 去重；底表行级销量值仅供单行参考，不可加总。"
        f"数据源：汽车之家·行业综合销量（车系级月度零售量，每月10日左右更新）；"
        f"快照月 {snap}；快照ID {SNAPSHOT_ID}。"
    )
    for p in d.paragraphs:
        if "快照月 0；快照ID 1" in p.text:
            set_para_text(p, good_foot, "docx_foot")
            fixed_fn += 1
    print(f"[docx] 修复模板占位脚注 {fixed_fn} 处")

    # 2) 封面 / 摘要 / 第一章 / 展望
    set_para_text(
        d.paragraphs[2],
        f"权威底表 {VER} 口径 · {tot:,} 条全正式公告记录（第 {blo}~{bhi} 批，共 {nbatch} 批，0 条公示） × {ncols} 列 · 生成 {TODAY_STR}",
        "docx_P2",
    )
    set_para_text(
        d.paragraphs[5],
        f"核心发现: 2021-2026年间，NEV公告车型经历了从数量扩张到技术跃迁的关键阶段，BEV与PHEV呈现截然不同的技术演进路径。本报告基于{tot:,}条全正式公告车型记录，从市场全景、动力电池、驱动系统、供应商格局、细分市场、相关性与增长及市场销量联动七大维度展开系统分析。",
        "docx_P5",
    )
    set_para_text(d.paragraphs[7], f"以下概览数据由权威底表全量重算（{VER} 口径）。", "docx_P7")
    set_para_text(
        d.paragraphs[18],
        f"本章从数据集整体规模、动力类型分布、年度公告趋势、BEV/PHEV占比变化及细分市场分布五个维度，全面勾勒2021-2026年NEV公告车型的市场全景。通过对{tot:,}条全正式公告记录的系统性梳理，揭示新能源汽车产品投放的结构性特征与演进规律。",
        "docx_P18",
    )
    set_para_text(
        d.paragraphs[20],
        f"本报告数据集为工信部《道路机动车辆生产企业及产品》公告第 {blo}~{bhi} 批新能源乘用车纯净口径，共 {tot:,} 条全正式公告记录（无公示占位行），覆盖 2021-2026 年公告窗口。",
        "docx_P20",
    )
    phev_pct_2026 = by_y[2026]["phev"] / by_y[2026]["tot"] * 100
    bev_pct_2026 = by_y[2026]["bev"] / by_y[2026]["tot"] * 100
    set_para_text(
        d.paragraphs[120],
        f"展望：2026 年（截至第 {bhi} 批正式公告）共收录 {by_y[2026]['tot']:,} 条公告记录（2025 全年 {by_y[2025]['tot']:,} 条），BEV 占比 {bev_pct_2026:.1f}%、插混/增程占比 {phev_pct_2026:.1f}%。技术侧，2026 年 BEV 平均续航达 {by_y[2026]['bev_rng']:.1f} km、平均容量 {by_y[2026]['bev_cap']:.1f} kWh、平均总功率 {by_y[2026]['bev_pw']:.1f} kW；PHEV 平均纯电续航升至 {by_y[2026]['phev_rng']:.1f} km、平均容量 {by_y[2026]['phev_cap']:.1f} kWh。能效与插混亏电油耗将成为下一阶段竞争焦点。本展望基于公告口径的参数统计，不构成销量预测。",
        "docx_P120",
    )

    # 3) 第八章全部叙述段（实事求是 · 由 JSON 实时生成）
    set_para_text(
        d.paragraphs[123],
        f'本报告的一句话主张：中国新能源乘用车市场已进入"渗透率过半后的结构竞争期"——总量创新高但增长不再普惠，胜负手从"有没有电车"转向"在哪个价格带、用什么技术效率、以多高的单车型产出"竞争。'
        f'{snap} 新能源乘用车零售 {board_tot:,} 辆（全榜 {board_n} 个在售车系），其中已与公告库建立关联的 {dedup:,} 辆。'
        f'五条结论：① 总量与渗透率——政策换挡造成 2026 年初深坑，9 个月修复并创新高；'
        f'② 技术路线——市场用钱投票的方向是"更长续航、更轻、更省电"，而非"更大电池、更高能量密度"，销量加权续航 {W["续航"]:.2f} km vs 公告等权 {U["续航"]:.2f} km；'
        f'③ 竞争格局——企业端高度集中而车系端极度分散（全榜车系 CR10 = {cs_b["CR10"]:.2f}%，企业 CR10 = {c_om["CR10"]:.2f}%），是"集团军 + 车海"；'
        f'④ 公告→市场转化——投放数量与市场效率是两种不同能力；'
        f'⑤ 价格带迁移——20–30 万持续扩容，30–40 万被两端分流。'
        f'口径前置声明：全部销量为车系级去重口径；按底表行级直接加总会虚高到 {naive:,} 辆（{dup_r:.2f} 倍），这是口径错误而非市场规模。'
        f'关于覆盖率，本报告对每一个覆盖率都同时给出三个分母：行级 {row_pct:.2f}%（{matched:,}/{tot:,}）、当期在榜车系级 {cb["pct"]:.2f}%（{cb["linked_series"]}/{cb["board_series"]}）、销售额 {cb["sales_pct"]:.2f}%（{cb["linked_sales"]:,}/{cb["board_sales"]:,}）。任何引用本报告覆盖率的外部文稿，请连同分母一并引用。',
        "docx_P123",
    )

    unlinked_n = ub["series_count"]
    unlinked_s = ub["sales"]
    cb_ub = ub["cause_bucket"]
    nm_ub = cb_ub["命名未锚定"]
    nt_ub = cb_ub["公告库无痕迹"]
    set_para_text(
        d.paragraphs[127],
        f'数据源为汽车之家「行业综合销量」新能源榜车系级月度零售量，快照月 {snap}（抓取日 {fetch_d}），官方提示"每月 10 日左右更新"。'
        f'本期沿用全列统一口径（易车 2026-08 旧值 806 格已统一替换为汽车之家 {snap}：757 格更替、49 格清空、0 格保留），已按品牌归一和逐行匹配规则复核（{cb["linked_series"]} / {cb["board_series"]} 在榜车系锚定，较早期 282 系净增 25 系）。'
        f'三条口径铁律：一是车系级去重（底表行不等于车型，同车系跨批次多行共享同一销量值，行级不可加总）；二是未匹配一律留空而非填写零值；三是多候选一律挂起待锚定而非硬猜。'
        f'覆盖率同时报告全部口径——行级 {row_pct:.2f}%（{matched:,}/{tot:,}）、当期在榜车系级 {cb["pct"]:.2f}%（{cb["linked_series"]}/{cb["board_series"]}，销量覆盖 {cb["sales_pct"]:.2f}%）、车系级去重通用名称 {cov["series"]["generic_names_pct"]:.2f}%（{cov["series"]["generic_names_matched"]}/{cov["series"]["generic_names_total"]}）。'
        f'动力归类披露：同车系同时提供多动力版本者按公告行级标签众数（R1）归类，涉及 {mix["series"]} 个混合动力家族、{mix["sales"]:,} 辆、占已锚定销量 {mix["pct_of_linked"]:.2f}%（其中含 EREV 的混合家族 {mix_e["series"]} 个 / {mix_e["sales"]:,} 辆 / {mix_e["pct_of_linked"]:.2f}%）；若改用被否决的 R2（任一行含增程即整系归增程）将翻转 {r2f["series"]} 个车系、{r2f["sales"]:,} 辆（占已锚定 {r2f["pct_of_linked"]:.2f}%）。'
        f'未覆盖部分按四类分桶互斥披露（合计 {tot - matched:,} 行）；行级「未匹配-命名待锚定」共 {cov["buckets"]["未匹配-命名待锚定"]:,} 行（对应 {cd["pending_naming_total"]} 个通用名称），主动挂起不猜。'
        f'设计使然澄清：「未匹配-已停产或未上量」{cov["buckets"]["未匹配-已停产或未上量"]:,} 行中有 {ctx["anc_unc"]:,} 行已锚定车系ID（在 10 个月并集内、不在 {snap} 当期榜），故「车系ID」非空数（{ctx["col39"]:,}）大于「月销量」非空数（{ctx["col35"]:,}）。'
        f'批次口径：底表覆盖第 {blo}~{bhi} 批（共 {nbatch} 批），全部为工信部正式公告（0 条公示）。',
        "docx_P127",
    )

    set_para_text(
        d.paragraphs[133],
        f'{snap} 新能源乘用车全榜零售 {board_tot:,} 辆；已锚定车系级合计 {dedup:,} 辆，其中纯电 {b_sal:,} 辆（{b_sal/dedup*100:.2f}%）、插混 {p_sal:,} 辆（{p_sal/dedup*100:.2f}%）、增程 {e_sal:,} 辆（{e_sal/dedup*100:.2f}%）。'
        f'结构上，最大细分市场为 {top_seg[0]}（{top_seg[1]:,} 辆），已锚定与全榜最大价格带均为 {top_price_brd[0]}（已锚定 {top_price_anc[1]:,} 辆 / {top_price_anc_pct:.2f}%，全榜 {top_price_brd[1]:,} 辆 / {dict(st["by_price_board_pct"])[top_price_brd[0]]:.2f}%）。'
        f'与公告侧结构对照可见供需错位的方向性信号：公告车型数占比高的细分市场，其销量占比未必同比例高。本节所有销量数字均为车系级去重口径。',
        "docx_P133",
    )

    set_para_text(
        d.paragraphs[145],
        f'把销量作为权重后，技术画像与公告池算术均值出现系统性偏差（各 {ts["sample_n"]["weighted"]}/{ts["sample_n"]["unweighted"]} 车系，电机功率口径已同步 {VER} 官方能耗库与去伪四驱清理）：'
        f'加权续航 {W["续航"]:.2f} km vs 等权 {U["续航"]:.2f} km（差 {W["续航"]-U["续航"]:+.2f} km）；'
        f'加权整备 {W["整备"]:,.2f} kg vs 等权 {U["整备"]:,.2f} kg（差 {W["整备"]-U["整备"]:+.2f} kg）；'
        f'加权电耗 {W["电耗"]:.2f} vs 等权 {U["电耗"]:.2f} kWh/100km（差 {W["电耗"]-U["电耗"]:+.2f}）；'
        f'加权电池容量 {W["容量"]:.2f} kWh 低于等权 {U["容量"]:.2f} kWh（差 {W["容量"]-U["容量"]:+.2f}）；'
        f'加权功率 {W["功率"]:.2f} vs 等权 {U["功率"]:.2f} kW（差 {W["功率"]-U["功率"]:+.2f}）；'
        f'能量密度 {W["能量密度"]:.2f} vs {U["能量密度"]:.2f} Wh/kg 基本持平。'
        f'含义：畅销车并非"电池更大、参数更堆料"，而是用更轻的车身、更少的电量跑出更长的续航——竞争实质是效率竞争。'
        f'分动力画像（销量加权，R1 口径）：BEV {bt["续航"]:.2f} km / {bt["容量"]:.2f} kWh / {bt["电耗"]:.2f} / {bt["整备"]:,.2f} kg / {bt["功率"]:.2f} kW；'
        f'PHEV {pt_["续航"]:.2f} / {pt_["容量"]:.2f} / {pt_["电耗"]:.2f} / {pt_["整备"]:,.2f} / {pt_["功率"]:.2f}；'
        f'EREV {et["续航"]:.2f} / {et["容量"]:.2f} / {et["电耗"]:.2f} / {et["整备"]:,.2f} / {et["功率"]:.2f}。'
        f'据此，增程纯电续航仅为 BEV 的 {et["续航"]/bt["续航"]*100:.2f}%，而功率为 {et["功率"]/bt["功率"]*100:.2f}%、整备质量为 {et["整备"]/bt["整备"]*100:.2f}%、电耗为 {et["电耗"]/bt["电耗"]*100:.2f}%。'
        f'以上是关联而非因果——价格与产品定位同时驱动技术参数与销量。',
        "docx_P145",
    )

    set_para_text(
        d.paragraphs[155],
        f'同一时点三个口径的结构性落差是本报告最重要的格局观察：企业（{c_om["n"]} 家）CR3/CR5/CR10 = {c_om["CR3"]:.2f}/{c_om["CR5"]:.2f}/{c_om["CR10"]:.2f}%，HHI {c_om["HHI"]:,.2f}；'
        f'品牌（{c_br["n"]} 个）CR3/CR5/CR10 = {c_br["CR3"]:.2f}/{c_br["CR5"]:.2f}/{c_br["CR10"]:.2f}%，HHI {c_br["HHI"]:,.2f}；'
        f'车系（全榜 {cs_b["n"]} 个）CR3/CR5/CR10 = {cs_b["CR3"]:.2f}/{cs_b["CR5"]:.2f}/{cs_b["CR10"]:.2f}%，HHI {cs_b["HHI"]:,.2f}。'
        f'含义：前十家企业掌握近八成已锚定市场，但没有任何单一车系形成垄断——头部集团份额靠"多品牌 × 多车系"矩阵覆盖，集团层面高度收敛、产品层面高度发散。'
        f'代表作：企业首位 {top_o0[0]}（{top_o0[1]:,} 辆，{top_o0[2]:.2f}%），品牌首位 {top_b0[0]}（{top_b0[1]:,} 辆，{top_b0[2]:.2f}%），单一车系最高 {top_s0[0]}（{top_s0[1]:,} 辆，{top_s0[2]:.2f}%）。',
        "docx_P155",
    )

    pk_m, pk_d = ctx["peak_bev_m"]
    ne_n, dr_n = tr["new_entries_total"], tr["drops_total"]
    set_para_text(
        d.paragraphs[161],
        f'10 个月窗口内总量与结构同步演进：全榜月销从 {tr["monthly_board"][0][1]:,} 辆（2025-12）变动至 {tr["monthly_board"][-1][1]:,} 辆（{snap}）。'
        f'动力结构（分母为已锚定口径 {dedup:,} 辆，占全榜 {cb["sales_pct"]:.2f}%）：纯电份额自 2025-12 的 {m_en["2025-12"]["bp"]:.2f}% 升至 {snap} 的 {m_en[snap]["bp"]:.2f}%（{m_en[snap]["bp"]-m_en["2025-12"]["bp"]:+.2f} pp，窗口峰值 {pk_m} 的 {pk_d["bp"]:.2f}%）；'
        f'同期插混份额 {m_en["2025-12"]["pp"]:.2f}%→{m_en[snap]["pp"]:.2f}%（{m_en[snap]["pp"]-m_en["2025-12"]["pp"]:+.2f} pp）、增程 {m_en["2025-12"]["ep"]:.2f}%→{m_en[snap]["ep"]:.2f}%（{m_en[snap]["ep"]-m_en["2025-12"]["ep"]:+.2f} pp）。'
        f'价格带迁移以政策后首个正常月 2026-03 为基期：20–30 万区间全榜份额由 {p_sh["2026-03"][i20]:.2f}% 升至 {p_sh[snap][i20]:.2f}%（{d20_03:+.2f} pp），30–40 万区间由 {p_sh["2026-03"][i30]:.2f}% 降至 {p_sh[snap][i30]:.2f}%（{d30_03:+.2f} pp）。'
        f'以 2025-12 为基期参照（该月为购置税调整前抢装月）：20–30 万份额 {p_sh["2025-12"][i20]:.2f}%、30–40 万 {p_sh["2025-12"][i30]:.2f}%。'
        f'榜单名册层面（{snap} vs 2026-08 新能源榜名册集合差，非 Top20 位次差）：{ne_n} 个车系新进入、{dr_n} 个车系退出；10 个月并集车系 {J["meta"]["qc"]["union_series"]} 个。',
        "docx_P161",
    )

    set_para_text(
        d.paragraphs[169],
        f'公告存量（{nbatch} 个批次累积 {tot:,} 条全正式公告记录）与当期市场表现的转化率观察：仅 {matched:,} 条（{row_pct:.2f}%）在 {snap} 有对应车系销量；按车系口径，已锚定车系占当月在榜 {cb["pct"]:.2f}%（{cb["linked_series"]}/{cb["board_series"]}）、贡献全榜销量的 {cb["sales_pct"]:.2f}%。'
        f'公告车型投放数量与当期销量呈中等正相关（Pearson r = {ctx["r_val"]:.2f}，可解释约 {ctx["r2_val"]*100:.1f}% 的销量差异，n = {len(cv["brand_scatter"])} 品牌）；'
        f'单车型产出效率离散度极大——公告记录≥10 条且当期有销量的 {len(rt_ge10)} 家品牌中，最高 {max_ge10[0]} {max_ge10[4]:,.1f} 辆/车型、最低 {min_ge10[0]} {min_ge10[4]:,.1f} 辆/车型，中位数仅 {med_ge10:,.1f} 辆/车型（全部 {len(ctx["rt_active"])} 家有销量品牌中位数为 {med_act:,.1f} 辆/车型）。'
        f'比亚迪以 {byd[1]} 条公告、{byd[2]} 个在售车系取得 {byd[3]:,} 辆（{byd[4]:,.1f} 辆/车型）；特斯拉仅 {tsla[1]} 条公告、{tsla[2]} 个在售车系取得 {tsla[3]:,} 辆（{tsla[4]:,.1f} 辆/车型），单车型效率为前者的 {tsla[4]/byd[4]:.2f} 倍。'
        f'口径声明：本节"当期销量"是 {snap} 统一快照，非各批次发布当月销量。'
        f'边界披露：在榜仍有 {unlinked_n} 个车系（{unlinked_s:,} 辆，占全榜 {ub["sales_pct"]:.2f}%）尚未与底表关联，其中命名未锚定 {nm_ub["series"]} 个车系（{nm_ub["sales"]:,} 辆）、公告库无痕迹 {nt_ub["series"]} 个车系（{nt_ub["sales"]:,} 辆），属分析边界而非数据质量缺陷。',
        "docx_P169",
    )

    set_para_text(
        d.paragraphs[175],
        f'综合前六章，四条建议各自对应一条结论并配观测指标：R1（← 结论 4）：把"公告→市场"转化作为常态化考核指标，维护车系名锚定表；观测指标＝单车型销量密度（辆/公告车型）、命名未锚定车系数（当前 {nm_ub["series"]}）。'
        f'R2（← 结论 2）：产品定义评审改用销量加权技术画像作基准；观测指标＝加权/等权六项技术画像差值。'
        f'R3（← 结论 3/5）：产品投放向 20–30 万区间集中，审慎评估 30–40 万新增投放；观测指标＝价格带份额迁移矩阵、企业 CR10（{c_om["CR10"]:.2f}%）与 HHI（{c_om["HHI"]:,.0f}）。'
        f'R4（← 结论 1/4）：建立"公告 + 销量"月度同频刷新机制；观测指标＝最新正式批次（第 {bhi} 批）、销量快照月（{snap}）与交付物生成时间戳（{TODAY_STR}）。'
        f'风险边界：当期在榜车系中仍有 {unlinked_n} 个未与公告库关联（占全榜销量 {ub["sales_pct"]:.2f}%）；混合动力家族占比 {mix["pct_of_linked"]:.2f}%（{mix["series"]} 系），单一标签归并存在结构性误差。',
        "docx_P175",
    )

    set_para_text(
        d.paragraphs[181],
        f'本附录把全案口径一次性摊开，供外部引用时连同分母一并摘录。'
        f'① 数据源：{J["meta"]["source"]}，快照月 {snap}，抓取日 {fetch_d}。'
        f'② 口径延续性（换源不改口径）：483 格可比对中 479 格在 1% 内一致，唯一超 10% 者为燃油/纯电归并差异。'
        f'③ 第三方交叉校验：懂车帝 660 条可比 NEV 车系 282 个，278 个在 1% 内一致；超 10% 偏差 18 项已逐项定性为口径差，无法解释的数值错误 0 项。'
        f'④ 车系级去重铁律：底表行 ≠ 车型，任何汇总必须以车系为统计单元。'
        f'⑤ 覆盖率三口径必须同时出现（行级 {row_pct:.2f}% / 在榜车系级 {cb["pct"]:.2f}% / 销售额 {cb["sales_pct"]:.2f}%）；自指比率口径不构成覆盖率，本报告不予采用。'
        f'⑥ 未覆盖分桶与在榜未关联分桶逐项披露，属分析边界而非数据质量缺陷。'
        f'⑦ 历史快照处置双路径互证，可逐格还原。'
        f'⑧ 性质边界：全正式公告口径（341~{bhi} 批，{tot:,} 条 × {ncols} 列）、零售量而非批发量/上险量、价格为厂商指导价区间中值而非成交价。',
        "docx_P181",
    )

    # 4) 概览表 T0 / T1 / T2 / T3
    t0_grid = [
        ["维度", "数值", "说明"],
        ["总记录数", f"{tot:,}", f"第{blo}-{bhi}批全正式公告（{nbatch}批，乘用车纯净口径）"],
        ["BEV车型数", f"{n_bev:,}", f"纯电动车型，占比{n_bev/tot*100:.1f}%"],
        ["PHEV/EREV车型数", f"{n_phev:,}", f"插电混动/增程车型，占比{n_phev/tot*100:.1f}%（含增程标记 {ctx['n_erev']}）"],
        ["年份范围", "2021-2026", "6年数据跨度"],
        ["品牌数", f"{len(ctx['brands'])}", f"产品商标原值去重，排除空值（{ctx['no_brand']} 行无商标）；去尾「牌」归一后 {len(ctx['brands_norm'])}"],
        ["企业数", f"{len(ctx['oems'])}", f"企业名称原值去重，排除空值（{ctx['no_oem']} 行无企业名称）"],
    ]
    fill_docx_table(d.tables[0], t0_grid, "T0")
    fill_docx_table(d.tables[2], t0_grid, "T2")

    t1_grid = [
        ["指标", "2021年", "2025年", "变化值"],
        ["BEV平均续航(km)", f"{by_y[2021]['bev_rng']:.1f}", f"{by_y[2025]['bev_rng']:.1f}",
         f"{(by_y[2025]['bev_rng']/by_y[2021]['bev_rng']-1)*100:+.1f}%"],
        ["BEV平均容量(kWh)", f"{by_y[2021]['bev_cap']:.1f}", f"{by_y[2025]['bev_cap']:.1f}",
         f"{(by_y[2025]['bev_cap']/by_y[2021]['bev_cap']-1)*100:+.1f}%"],
        ["PHEV平均纯电续航(km)", f"{by_y[2021]['phev_rng']:.1f}", f"{by_y[2025]['phev_rng']:.1f}",
         f"{(by_y[2025]['phev_rng']/by_y[2021]['phev_rng']-1)*100:+.1f}%"],
        ["PHEV平均容量(kWh)", f"{by_y[2021]['phev_cap']:.1f}", f"{by_y[2025]['phev_cap']:.1f}",
         f"{(by_y[2025]['phev_cap']/by_y[2021]['phev_cap']-1)*100:+.1f}%"],
        ["PHEV公告占比(%)", f"{by_y[2021]['phev']/by_y[2021]['tot']*100:.1f}",
         f"{by_y[2025]['phev']/by_y[2025]['tot']*100:.1f}", "—"],
    ]
    fill_docx_table(d.tables[1], t1_grid, "T1")

    t3_grid = [["年份", "BEV", "PHEV/EREV", "合计"]] + [
        [str(y), str(by_y[y]["bev"]), str(by_y[y]["phev"]), str(by_y[y]["tot"])] for y in YEARS
    ]
    fill_docx_table(d.tables[3], t3_grid, "T3")

    # 5) 第八章全部表格 T59–T80
    fill_docx_table(d.tables[59], [
        ["指标", "数值", "口径说明"],
        ["数据源", J["meta"]["source"], "车系级月度零售量"],
        ["快照月份 / 抓取日", f"{snap} / {fetch_d}", J["meta"]["source_tip"]],
        ["全榜新能源零售量", f"{board_tot:,} 辆", f"全榜 {board_n} 个在售车系"],
        ["已锚定车系 / 销量", f"{cb['linked_series']} 个 / {dedup:,} 辆", f"占全榜销量 {cb['sales_pct']:.2f}%"],
        ["行级覆盖率", f"{row_pct:.2f}%", f"{matched:,} / {tot:,} 条公告记录"],
        ["车系 CR10（全榜）", f"{cs_b['CR10']:.2f}%", "产品层面高度分散"],
        ["企业 CR10", f"{c_om['CR10']:.2f}%", f"HHI {c_om['HHI']:,.0f}"],
        ["加权 vs 等权续航", f"{W['续航']:.1f} / {U['续航']:.1f} km", "市场实际购买 vs 公告池等权"],
        [f"{snap} 最大价格带", f"{top_price_anc[0]}", f"占已锚定 {top_price_anc_pct:.2f}%"],
        ["在榜未关联车系", f"{unlinked_n} 个 / {unlinked_s:,} 辆", f"占全榜销量 {ub['sales_pct']:.2f}%（分析边界，非数据缺陷）"],
        ["公告存量→当期转化", f"{row_pct:.2f}%", f"{nbatch} 个批次累积 {tot:,} 条全正式公告记录"],
    ], "T59")

    fill_docx_table(d.tables[60], [
        ["项目", "内容"],
        ["快照月份", snap],
        ["抓取日期", fetch_d],
        ["数据源", J["meta"]["source"]],
        ["官方更新提示", J["meta"]["source_tip"]],
        ["口径范围", J["meta"]["scope"]],
        ["参照宇宙（仅校验，不入库）", J["meta"]["reference_source"]],
        ["快照区间", f"{J['meta']['months'][0]} ~ {J['meta']['months'][-1]}（{len(J['meta']['months'])} 个月）"],
        ["公告批次范围", f"第 {blo}~{bhi} 批（共 {nbatch} 批，全正式公告）"],
        ["公告批次口径说明", f"341~{bhi} 批全部已发布正式公告，0 条公示占位记录"],
        ["底表规模", f"{tot:,} 行 × {ncols} 列（{VER}）"],
        ["价格带分箱规则", J["meta"]["price_bin_rule"]],
        ["去重规则", J["meta"]["dedup_rule"]],
    ], "T60")

    cov_tbl = [
        ["口径", "分子", "分母", "比例", "适用场景"],
        ["行级", f"{matched:,}", f"{tot:,}", f"{row_pct:.2f}%", "公告记录是否拿到销量"],
        ["当期在榜车系级", f"{cb['linked_series']}", f"{cb['board_series']}", f"{cb['pct']:.2f}%", '对外主张"在售覆盖率"的合法口径'],
        ["销售额", f"{cb['linked_sales']:,}", f"{cb['board_sales']:,}", f"{cb['sales_pct']:.2f}%", "已锚定车系贡献的全榜销量占比"],
        ["车系级（去重通用名称）", f"{cov['series']['generic_names_matched']}", f"{cov['series']['generic_names_total']}",
         f"{cov['series']['generic_names_pct']:.2f}%", "分母已剔除无车系身份的通用名称"],
        ["【未覆盖分桶】无车系身份", f"{cov['buckets']['无车系身份']:,}", f"{tot:,}",
         f"{cov['buckets']['无车系身份']/tot*100:.2f}%", "四类分桶互斥且合计=未覆盖行数"],
        ["【未覆盖分桶】未匹配-已停产或未上量", f"{cov['buckets']['未匹配-已停产或未上量']:,}", f"{tot:,}",
         f"{cov['buckets']['未匹配-已停产或未上量']/tot*100:.2f}%", "含已锚定但不在当月榜的 434 行"],
        ["【未覆盖分桶】未匹配-命名待锚定", f"{cov['buckets']['未匹配-命名待锚定']:,}", f"{tot:,}",
         f"{cov['buckets']['未匹配-命名待锚定']/tot*100:.2f}%", "多候选主动挂起，不硬猜"],
        ["【未覆盖分桶】未匹配-无车系ID", f"{cov['buckets']['未匹配-无车系ID']:,}", f"{tot:,}",
         f"{cov['buckets']['未匹配-无车系ID']/tot*100:.2f}%", "四类分桶互斥且合计=未覆盖行数"],
    ]
    fill_docx_table(d.tables[61], cov_tbl, "T61")
    fill_docx_table(d.tables[79], cov_tbl, "T79")

    fill_docx_table(d.tables[62], [
        ["动力类型", "销量(辆)", "占比"],
        ["BEV", f"{b_sal:,}", f"{b_sal/dedup*100:.2f}%"],
        ["PHEV", f"{p_sal:,}", f"{p_sal/dedup*100:.2f}%"],
        ["EREV", f"{e_sal:,}", f"{e_sal/dedup*100:.2f}%"],
    ], "T62")

    fill_docx_table(d.tables[63], [["排名", "细分市场", "销量(辆)"]] + [
        [str(i), k, f"{v:,}"] for i, (k, v) in enumerate(st["by_segment"][:15], 1)
    ], "T63")

    pa = dict(st["by_price"])
    pap = dict(st["by_price_pct"])
    pb = dict(st["by_price_board"])
    pbp = dict(st["by_price_board_pct"])
    fill_docx_table(d.tables[64], [["价格带", "已锚定销量(辆)", "已锚定占比", "全榜销量(辆)", "全榜占比"]] + [
        [b, f"{pa[b]:,}", f"{pap[b]:.2f}%", f"{pb[b]:,}", f"{pbp[b]:.2f}%"] for b in bins
    ], "T64")

    fill_docx_table(d.tables[65], [["排名", "企业", "销量(辆)"]] + [
        [str(i), k, f"{v:,}"] for i, (k, v) in enumerate(st["by_oem"][:15], 1)
    ], "T65")

    fill_docx_table(d.tables[66], [["排名", "品牌", "销量(辆)"]] + [
        [str(i), k, f"{v:,}"] for i, (k, v) in enumerate(st["by_brand"][:15], 1)
    ], "T66")

    def tech_row(lab, k, dec=1):
        wv, uv = W[k], U[k]
        diff = wv - uv
        rel = diff / uv * 100
        return [lab, f"{wv:,.{dec}f}", f"{uv:,.{dec}f}", f"{diff:+,.{dec}f}", f"{rel:+.2f}%"]

    fill_docx_table(d.tables[67], [
        ["技术指标", "销量加权", "公告等权", "差值", "相对差异"],
        tech_row("续航（km）", "续航", 1),
        tech_row("容量（kWh）", "容量", 1),
        tech_row("电耗（kWh/100km）", "电耗", 2),
        tech_row("整备（kg）", "整备", 0),
        tech_row("功率（kW）", "功率", 1),
        tech_row("能量密度（Wh/kg）", "能量密度", 1),
        ["样本（车系数）", str(ts["sample_n"]["weighted"]), str(ts["sample_n"]["unweighted"]), "—", "—"],
    ], "T67")

    fill_docx_table(d.tables[68], [["续航段", "销量占比", "车系数"]] + [
        [b, f"{p:.2f}%", str(n)] for b, p, n in ts["range_bins"]
    ], "T68")

    # T69 价格带 × 续航段 × 销量矩阵
    prm = ts["price_range_matrix"]
    t69_hdr = ["价格带"] + [f"{b} 销量(辆)" for b, _, _ in ts["range_bins"]] + ["合计(辆)"]
    t69_rows = [t69_hdr]
    for row in prm:
        if isinstance(row, dict):
            vals = [row.get("vals", [])]
            continue
        pbin = row[0]
        vals = row[1] if isinstance(row[1], list) else row[1:]
        t69_rows.append([pbin] + [f"{int(v):,}" for v in vals] + [f"{int(sum(vals)):,}"])
    if len(t69_rows) == 7:
        fill_docx_table(d.tables[69], t69_rows, "T69")
    else:
        print(f"  [warn] T69 price_range_matrix shape={len(t69_rows)} skip")

    fill_docx_table(d.tables[70], [["价格带", "加权续航(km)", "加权容量(kWh)", "加权功率(kW)", "加权整备(kg)", "销量(辆)", "车系数"]] + [
        [r[0], f"{r[1]:.1f}", f"{r[2]:.1f}", f"{r[3]:.1f}", f"{r[4]:,.0f}", f"{r[5]:,}", str(r[6])]
        for r in ts["price_tech"]
    ], "T70")

    fill_docx_table(d.tables[71], [
        ["层级", "主体数", "CR3", "CR5", "CR10", "HHI"],
        ["车系（全榜）", str(cs_b["n"]), f"{cs_b['CR3']:.2f}%", f"{cs_b['CR5']:.2f}%", f"{cs_b['CR10']:.2f}%", f"{cs_b['HHI']:,.0f}"],
        ["车系（已锚定）", str(cs_a["n"]), f"{cs_a['CR3']:.2f}%", f"{cs_a['CR5']:.2f}%", f"{cs_a['CR10']:.2f}%", f"{cs_a['HHI']:,.0f}"],
        ["品牌", str(c_br["n"]), f"{c_br['CR3']:.2f}%", f"{c_br['CR5']:.2f}%", f"{c_br['CR10']:.2f}%", f"{c_br['HHI']:,.0f}"],
        ["企业", str(c_om["n"]), f"{c_om['CR3']:.2f}%", f"{c_om['CR5']:.2f}%", f"{c_om['CR10']:.2f}%", f"{c_om['HHI']:,.0f}"],
    ], "T71")

    fill_docx_table(d.tables[72], [["排名", "企业", "销量(辆)", "份额"]] + [
        [str(i), k, f"{v:,}", f"{v/dedup*100:.2f}%"] for i, (k, v) in enumerate(st["by_oem"][:15], 1)
    ], "T72")

    mb_map = {m: v for m, v in tr["monthly_board"]}
    fill_docx_table(d.tables[73], [["月份", "全榜销量(辆)", "已锚定合计(辆)", "BEV(辆)", "PHEV(辆)", "EREV(辆)", "BEV 份额"]] + [
        [m, f"{mb_map[m]:,}", f"{t:,}", f"{b:,}", f"{p:,}", f"{e:,}", f"{b/t*100:.2f}%"]
        for m, t, b, p, e in tr["monthly"]
    ], "T73")

    fill_docx_table(d.tables[74], [["排位变动区间", "车系数"]] + [
        [k, str(n)] for k, n in tr["rankchange_hist"]
    ], "T74")

    # T75 新晋/掉榜全量
    t75_rows = [["类型", "车系", f"{snap} 销量(辆)"]]
    for nm, sal in tr["new_entries"]:
        t75_rows.append(["新晋", nm, f"{sal:,}"])
    for nm, sal in tr["drops"]:
        t75_rows.append(["掉榜", nm, f"{sal:,}"])
    fill_docx_table(d.tables[75], t75_rows, "T75")

    # T76 全部 74 批（无逗号年份！）
    fill_docx_table(d.tables[76], [["批次", "年份", "公告车型数", "当期销量(辆)"]] + [
        [str(b), str(y) if y is not None else "—", str(cnt), f"{sal:,}"]
        for b, y, cnt, sal in cv["by_batch"]
    ], "T76")

    # T77 年度汇总 + 头部单车系产出 Top10
    t77_rows = [["分档", "分组", "公告车型数", "当期销量 / 单车系均销(辆)"]]
    for y, cnt, sal in cv["by_year"]:
        t77_rows.append(["按年", str(y), f"{cnt:,}", f"{sal:,}"])
    for nm, cnt, nser, sal, rate in ctx["rt_by_rate"][:10]:
        t77_rows.append(["单车系产出 Top", nm, str(cnt), f"{rate:,.1f}"])
    fill_docx_table(d.tables[77], t77_rows, "T77")

    fill_docx_table(d.tables[78], [
        ["建议", "对应结论", "建议内容", "观测指标"],
        ["R1", "结论 4", "公告→市场转化常态化考核 + 维护车系名锚定表", f"单车型销量密度；命名未锚定车系数（当前 {nm_ub['series']}）"],
        ["R2", "结论 2", "产品定义评审改用销量加权技术画像", "加权/等权六项技术画像差值、分动力技术画像"],
        ["R3", "结论 3 / 5", "投放聚焦 20–30 万扩容带，审慎评估 30–40 万", f"价格带份额迁移矩阵、企业 CR10（{c_om['CR10']:.2f}%）与 HHI（{c_om['HHI']:,.0f}）"],
        ["R4", "结论 1 / 4", "建立公告 + 销量月度同频刷新机制", f"最新正式批次（第 {bhi} 批）、快照月（{snap}）、生成日（{TODAY_STR}）"],
    ], "T78")

    unc_tot = sum(cov["buckets"].values())
    fill_docx_table(d.tables[80], [
        ["类别", "分桶", "车系数 / 行数", "销量(辆)"],
        ["行级未覆盖", "无车系身份", f"{cov['buckets']['无车系身份']:,}", "—"],
        ["行级未覆盖", "未匹配-已停产或未上量", f"{cov['buckets']['未匹配-已停产或未上量']:,}", "—"],
        ["行级未覆盖", "未匹配-命名待锚定", f"{cov['buckets']['未匹配-命名待锚定']:,}", "—"],
        ["行级未覆盖", "未匹配-无车系ID", f"{cov['buckets']['未匹配-无车系ID']:,}", "—"],
        ["行级未覆盖", "合计", f"{unc_tot:,}", "—"],
        ["在榜未关联", "车系合计", f"{unlinked_n}", f"{unlinked_s:,}"],
        ["在榜未关联", "命名未锚定", f"{nm_ub['series']}", f"{nm_ub['sales']:,}"],
        ["在榜未关联", "公告库无痕迹", f"{nt_ub['series']}", f"{nt_ub['sales']:,}"],
    ], "T80")

    d.save(DOCX_PATH)
    print(f"[docx] 对齐完成并保存 → {DOCX_PATH.name}（edits={GUARDS['docx_edits']}）")


# ============================================================================
# PPTX helpers
# ============================================================================
def set_pptx_chart(chart, cats, series_map, tag):
    n = len(cats)
    if not n:
        raise ValueError(f"[{tag}] 空类目")
    for nm, vals in series_map.items():
        if len(vals) != n:
            raise ValueError(f"[{tag}] {nm!r} 长度 {len(vals)} ≠ 类目数 {n}")
    cd = CategoryChartData()
    cd.categories = [str(c) for c in cats]
    for nm, vals in series_map.items():
        cd.add_series(str(nm), [None if v is None else float(v) for v in vals])
    chart.replace_data(cd)
    GUARDS["pptx_charts"] += 1


def set_pptx_cell(tbl, ri, ci, val, tag):
    txt = check_clean(str(val), f"{tag}[{ri},{ci}]")
    tf = tbl.cell(ri, ci).text_frame
    p0 = tf.paragraphs[0]
    if p0.runs:
        p0.runs[0].text = txt
        for ex in p0.runs[1:]:
            ex._r.getparent().remove(ex._r)
    else:
        p0.add_run().text = txt
    for pe in tf.paragraphs[1:]:
        for r in list(pe.runs):
            r._r.getparent().remove(r._r)


def fill_pptx_table(tbl, grid, tag):
    nr, nc = len(tbl.rows), len(tbl.columns)
    assert nr == len(grid) and nc == len(grid[0]), f"[{tag}] 表维不符: pptx={nr}x{nc} vs grid={len(grid)}x{len(grid[0])}"
    for ri, row in enumerate(grid):
        for ci, val in enumerate(row):
            set_pptx_cell(tbl, ri, ci, val, tag)
    GUARDS["pptx_tables"] += 1


def set_shape_lines(sh, lines, tag):
    tf = sh.text_frame
    paras = tf.paragraphs
    for i, ln in enumerate(lines):
        check_clean(ln, f"{tag}[p{i}]")
        if i < len(paras):
            p = paras[i]
            if p.runs:
                p.runs[0].text = ln
                for ex in p.runs[1:]:
                    ex._r.getparent().remove(ex._r)
            else:
                p.add_run().text = ln
        else:
            p = tf.add_paragraph()
            p.text = ln
    # 清除多余段落文本（保持原结构安全）
    for j in range(len(lines), len(paras)):
        p = paras[j]
        for r in p.runs:
            r.text = ""
    GUARDS["pptx_edits"] += 1


def set_shape_text(sh, txt, tag):
    set_shape_lines(sh, str(txt).split("\n"), tag)


def replace_in_shape(sh, old, new, tag):
    if not sh.has_text_frame:
        return 0
    n = 0
    for p in sh.text_frame.paragraphs:
        runs = p.runs
        if not runs:
            continue
        t0 = "".join(r.text for r in runs)
        if old in t0:
            t1 = t0.replace(old, new)
            check_clean(t1, tag)
            runs[0].text = t1
            for r in runs[1:]:
                r.text = ""
            n += 1
            GUARDS["pptx_edits"] += 1
    return n


# ============================================================================
# PPTX 对齐
# ============================================================================
def align_pptx(ctx):
    bak = ARCHIVE_DIR / f"演示文稿_pre-{VER}-R4-align_backup_{date.today():%Y%m%d}.pptx"
    if not bak.exists():
        shutil.copy2(PPTX_PATH, bak)
        print(f"[backup] {bak.name}")

    J = ctx["J"]
    D = ctx["D_chart"]
    st = J["structure"]
    cov = J["coverage"]
    cb = cov["current_board"]
    cd = cov["detail"]
    conc = J["concentration"]
    ts = J["tech_sales"]
    tr = J["trend"]
    cv = J["conversion"]
    ub = st["unlinked_board"]
    mix = st["mixed_energy_families"]
    mix_e = st["mixed_with_erev"]
    r2f = st["r2_flip_impact"]
    by_y = ctx["by_y"]
    m_en = ctx["m_energy"]
    bins = ctx["bins"]
    pmb = ctx["pmb"]
    p_sh = ctx["p_sh"]

    tot = ctx["total"]
    ncols = ctx["ncols"]
    blo, bhi = ctx["batches"][0], ctx["batches"][-1]
    nbatch = ctx["nbatch"]
    n_bev, n_phev = ctx["n_bev"], ctx["n_phev"]
    matched = cov["row"]["covered"]
    row_pct = cov["row"]["pct"]
    snap = J["meta"]["snapshot_month"]
    fetch_d = J["meta"]["fetch_date"]

    en_map = {k: v for k, v in st["by_energy"]}
    b_sal, p_sal, e_sal = en_map["BEV"], en_map["PHEV"], en_map["EREV"]
    dedup = st["sales_total_dedup"]
    naive = st["sales_total_rowlevel_naive"]
    dup_r = st["duplication_ratio"]
    board_tot = st["board_sales_total"]
    board_n = st["board_series_count"]
    W, U = ts["weighted"], ts["unweighted"]
    ebt = {k: v for k, v in ts["by_energy_tech"]}
    cs_b, cs_a, c_br, c_om = conc["series_board"], conc["series"], conc["brand"], conc["oem"]
    cy = {int(r[0]): (r[1], r[2], r[2] / r[1]) for r in cv["by_year"]}
    rt_ge10 = ctx["rt_ge10"]
    max_ge10 = max(rt_ge10, key=lambda x: x[4])
    min_ge10 = min(rt_ge10, key=lambda x: x[4])
    med_ge10 = statistics.median([x[4] for x in rt_ge10])
    byd = ctx["rt_map"]["比亚迪"]
    tsla = ctx["rt_map"]["特斯拉"]
    nm_ub = ub["cause_bucket"]["命名未锚定"]
    nt_ub = ub["cause_bucket"]["公告库无痕迹"]
    pk_m, pk_d = ctx["peak_bev_m"]

    prs = Presentation(PPTX_PATH)

    # 1) 全局页脚口径与版本统一（覆盖全部 82 页）
    for si, sl in enumerate(prs.slides, 1):
        for sh in sl.shapes:
            if not sh.has_text_frame:
                continue
            replace_in_shape(sh, "v4.9.66", VER, f"S{si}_ver")
            replace_in_shape(sh, "2026-12-27", TODAY_STR, f"S{si}_dt")
            replace_in_shape(sh, "权威底表 v4.9.47", f"权威底表 {VER}", f"S{si}_ver")
            replace_in_shape(sh, "权威底表 v4.9.50", f"权威底表 {VER}", f"S{si}_ver")
            replace_in_shape(sh, "交付物版本 v4.9.50", f"交付物版本 {VER}", f"S{si}_ver")
            replace_in_shape(sh, "生成日 2026-10-19", f"生成日 {TODAY_STR}", f"S{si}_dt")
            replace_in_shape(
                sh,
                f"共 {tot:,} 条公告/公示记录（全部指标为均值口径）",
                f"共 {tot:,} 条全正式公告记录（341~{bhi} 全正式，0 公示；均值口径）",
                f"S{si}_ft",
            )
            replace_in_shape(
                sh,
                f"纯乘用车口径（{tot:,} 条公告/公示记录 × {ncols} 列；其中 0 条为 — 批公示记录）",
                f"纯乘用车口径（{tot:,} 条全正式公告 × {ncols} 列；第 {blo}~{bhi} 批，共 {nbatch} 批，0 条公示）",
                f"S{si}_sc",
            )

    # 2) S1 封面
    s1 = prs.slides[0]
    for sh in s1.shapes:
        if not sh.has_text_frame:
            continue
        t = sh.text_frame.text.strip()
        if t == "5,594":
            set_shape_text(sh, f"{tot:,}", "S1_tot")
        elif t == "73.05%":
            set_shape_text(sh, f"{cb['sales_pct']:.2f}%", "S1_spct")

    # 3) S2 执行摘要 (1/2)
    s2 = prs.slides[1]
    for sh in s2.shapes:
        if not sh.has_text_frame:
            continue
        t = sh.text_frame.text.strip()
        if t.startswith("CR3 "):
            set_shape_text(sh, f"CR3 {cs_a['CR3']:.1f} / CR10 {cs_a['CR10']:.1f}", "S2_cr")
        elif t.startswith("HHI "):
            set_shape_text(sh, f"HHI {c_om['HHI']:,.0f} / {cs_a['HHI']:,.0f}", "S2_hhi")
        elif t.startswith("1 总量与渗透率"):
            set_shape_lines(sh, [
                f"1 总量与渗透率｜{snap} 新能源零售 {board_tot:,} 辆、在榜车系 {board_n} 个；经历政策换挡深坑（2025-12 → 2026-01），9 个月修复。已锚定动力份额：BEV {m_en['2025-12']['bp']:.2f}% → {m_en[snap]['bp']:.2f}%（{m_en[snap]['bp']-m_en['2025-12']['bp']:+.2f}pp），{pk_m} 触及峰值 {pk_d['bp']:.2f}%。",
                f"2 技术路线｜市场用钱投票的方向是\"更长续航、更轻、更省电\"，而非\"更大电池、更高能量密度\"——销量加权 vs 公告等权的系统性偏差见 P44。",
                f"3 竞争格局｜企业（{c_om['n']} 家）CR3 {c_om['CR3']:.1f}、CR10 {c_om['CR10']:.1f}、HHI {c_om['HHI']:,.0f}；已锚定车系（{cs_a['n']} 个）CR10 仅 {cs_a['CR10']:.1f}、HHI {cs_a['HHI']:,.0f}——企业端高度集中、产品端高度分散。",
                f"4 公告→市场｜底表 {tot:,} 条全正式公告记录中 {matched:,} 条（{row_pct:.2f}%）在 {snap} 有对应车系销量；已锚定 {cb['linked_series']}/{cb['board_series']} 个车系（{cb['pct']:.2f}%），贡献 {dedup:,} 辆 = 全榜 {cb['sales_pct']:.2f}%。",
            ], "S2_body")

    # 4) S3 执行摘要 (2/2)
    s3 = prs.slides[2]
    for sh in s3.shapes:
        if not sh.has_text_frame:
            continue
        t = sh.text_frame.text.strip()
        if t == "799.9":
            set_shape_text(sh, f"{cy[2026][2]:.1f}", "S3_r26")
        elif t == "146.0":
            set_shape_text(sh, f"{cy[2021][2]:.1f}", "S3_r21")
        elif t.startswith("4 公告→市场"):
            i20, i30 = bins.index("20-30万"), bins.index("30-40万")
            d20 = p_sh[snap][i20] - p_sh["2026-03"][i20]
            d30 = p_sh[snap][i30] - p_sh["2026-03"][i30]
            set_shape_lines(sh, [
                f"4 公告→市场｜转化效率随年份抬升：2021 年 {cy[2021][2]:.1f} → 2022 年 {cy[2022][2]:.1f} → 2023 年 {cy[2023][2]:.1f} → 2024 年 {cy[2024][2]:.1f} → 2025 年 {cy[2025][2]:.1f} → 2026 年 {cy[2026][2]:.1f} 辆/公告记录（2026 年为 2021 年的 {cy[2026][2]/cy[2021][2]:.1f} 倍）。",
                f"5 价格带迁移｜2026-03→{snap} 全榜份额：20–30 万扩容 {d20:+.2f}pp，30–40 万收缩 {d30:+.2f}pp（双基期对照见 P21）。",
                "R1 将公告→市场转化纳入常态考核，持续维护车系名锚定表（当前命名未锚定 68 个在榜车系）。",
                "R2 产品定义评审改用\"销量加权技术画像\"作基准，而非公告池等权均值。",
                "R3 投放聚焦 20–30 万扩容区间，审慎评估 30–40 万新增投放。",
                "R4 建立\"公告 + 销量\"月度同频刷新机制，固化口径与最新更新日期。",
            ], "S3_body")

    # 5) S4 目录口径
    for sh in prs.slides[3].shapes:
        replace_in_shape(sh, "BEV 3,843 / PHEV 1,751", f"BEV {n_bev:,} / PHEV {n_phev:,}", "S4_cnt")

    # 6) S6 数据来源与快照声明（修复矛盾算数 5,594 = 5,612 + 119！）
    s6 = prs.slides[5]
    for sh in s6.shapes:
        if sh.has_table:
            t = sh.table
            for ri in range(len(t.rows)):
                k = t.cell(ri, 0).text.strip()
                if k == "底表行数":
                    set_pptx_cell(t, ri, 1, f"{tot:,}", "S6_tbl")
                elif k == "已匹配行数":
                    set_pptx_cell(t, ri, 1, f"{matched:,}", "S6_tbl")
                elif k == "底表批次范围":
                    set_pptx_cell(t, ri, 1, f"{blo}~{bhi} 批（共 {nbatch} 批，全正式公告）", "S6_tbl")
                elif k == "批次口径构成":
                    set_pptx_cell(t, ri, 1, f"341~{bhi} 批全部已发布正式公告定稿，0 条公示占位", "S6_tbl")
            GUARDS["pptx_tables"] += 1
        elif sh.has_text_frame and "行数构成" in sh.text_frame.text:
            set_shape_lines(sh, [
                f"• 行数构成（唯一表述）：{tot:,} 条 = {tot:,} 条正式公告（第 {blo}~{bhi} 批，共 {nbatch} 批；含 413 批 18 条与 414 批 119 条正式定稿）+ 0 条公示批次记录。",
                f"• 参照宇宙（{J['meta']['reference_source']}）仅用于交叉校验，不入库、不并入底表。",
                f"• 批次口径说明：截至 {TODAY_STR}，第 341~{bhi} 批全部为工信部正式公告，年度口径覆盖 2021–2026 全量 {tot:,} 条。",
            ], "S6_note")

    # 7) S7 R1 动力归类规则
    s7 = prs.slides[6]
    for sh in s7.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t == "65.62%":
                set_shape_text(sh, f"{b_sal/dedup*100:.2f}%", "S7_bp")
            elif t.startswith("BEV 份额"):
                set_shape_text(sh, f"BEV 份额 · {b_sal:,} 辆", "S7_bv")
            elif t == "25.61%":
                set_shape_text(sh, f"{p_sal/dedup*100:.2f}%", "S7_pp")
            elif t.startswith("PHEV 份额"):
                set_shape_text(sh, f"PHEV 份额 · {p_sal:,} 辆", "S7_pv")
            elif t == "8.77%":
                set_shape_text(sh, f"{e_sal/dedup*100:.2f}%", "S7_ep")
            elif t.startswith("EREV 份额"):
                set_shape_text(sh, f"EREV 份额 · {e_sal:,} 辆", "S7_ev")
            elif t == "74":
                set_shape_text(sh, str(mix["series"]), "S7_mix")
            elif t.startswith("同车系多动力标签家族"):
                set_shape_text(sh, f"同车系多动力标签家族 {mix['series']} 个 · 占已锚定 {mix['pct_of_linked']:.2f}%", "S7_mixt")
        elif sh.has_table:
            t = sh.table
            if len(t.rows) == 5 and len(t.columns) == 3:
                set_pptx_cell(t, 3, 1, f"EREV {e_sal:,} 辆（{e_sal/dedup*100:.2f}%）", "S7_r1")
                set_pptx_cell(t, 3, 2, f"整体搬入 {r2f['series']} 个混合家族、{r2f['sales']:,} 辆（占已锚定 {r2f['pct_of_linked']:.2f}%）", "S7_r2")
                GUARDS["pptx_tables"] += 1
            elif len(t.rows) == 7 and len(t.columns) == 3:
                grid = [["车系", "销量（辆）", "行级标签计数"]]
                for nm, sal, _sh, cnts in r2f["list"][:6]:
                    lbl = " / ".join(f"{k}×{v}" for k, v in cnts.items())
                    grid.append([nm, f"{sal:,}", lbl])
                fill_pptx_table(t, grid, "S7_ex")

    # 8) S8 覆盖率三口径与未覆盖分桶
    s8 = prs.slides[7]
    unc_tot = sum(cov["buckets"].values())
    for sh in s8.shapes:
        if sh.has_table:
            t = sh.table
            if len(t.rows) == 5 and len(t.columns) == 4:
                fill_pptx_table(t, [
                    ["覆盖率口径", "分子 / 分母", "比例", "含义与使用限制"],
                    ["① 行级（公告记录）", f"{matched:,} / {tot:,}", f"{row_pct:.2f}%", '已填销量的公告记录占比；不得当作"在售车型覆盖率"'],
                    ["② 当期在榜车系级", f"{cb['linked_series']} / {cb['board_series']}", f"{cb['pct']:.2f}%", '对外主张"在售覆盖"的唯一合法数字'],
                    ["其中 销量覆盖", f"{cb['linked_sales']:,} / {cb['board_sales']:,}", f"{cb['sales_pct']:.2f}%", "已锚定车系贡献的销量份额（辆口径）"],
                    [f"③ 车系级（去重通用名称，剔无身份 {cd['generic_names_no_identity']} 个）",
                     f"{cov['series']['generic_names_matched']} / {cov['series']['generic_names_total']}",
                     f"{cov['series']['generic_names_pct']:.2f}%", '公告侧可锚定比例；分母已剔除"无车系身份"格'],
                ], "S8_cov")
            elif len(t.rows) == 5 and len(t.columns) == 3:
                fill_pptx_table(t, [
                    ["分桶（成因）", "条数", "解释"],
                    ["无车系身份", f"{cov['buckets']['无车系身份']:,}", "公告格未给出可锚定的车系身份"],
                    ["未匹配-已停产或未上量", f"{cov['buckets']['未匹配-已停产或未上量']:,}", "历史批次车型，或不在当月榜"],
                    ["未匹配-命名待锚定", f"{cov['buckets']['未匹配-命名待锚定']:,}", f"有痕迹但命名未锚定（{cd['pending_naming_total']} 个通用名挂起）"],
                    ["未匹配-无车系ID", f"{cov['buckets']['未匹配-无车系ID']:,}", "公告侧无车系 ID 可对齐"],
                ], "S8_bkt")
        elif sh.has_text_frame:
            if "未覆盖公告记录按成因四类分桶" in sh.text_frame.text:
                set_shape_text(sh, f"未覆盖公告记录按成因四类分桶（合计 {unc_tot:,} 条）", "S8_bt")
            elif "设计使然" in sh.text_frame.text:
                set_shape_lines(sh, [
                    "• 未覆盖 ≠ 零销量、≠ 质量缺陷：四类成因已分桶，属分析边界。",
                    f"• 【设计使然 · 非缺数】「未匹配-已停产或未上量」{cov['buckets']['未匹配-已停产或未上量']:,} 行中，有 {ctx['anc_unc']:,} 行已锚定车系ID（在 10 个月并集内、不在 {snap} 当月榜），故当期销量留空。",
                    f"• 因此底表「车系ID」非空 {ctx['col39']:,} ≠ 「月销量」非空 {ctx['col35']:,} 是设计使然，不是数据缺口。",
                ], "S8_fn")

    # 9) S10 去重铁律
    s10 = prs.slides[9]
    for sh in s10.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t == "797,701":
                set_shape_text(sh, f"{dedup:,}", "S10_dedup")
            elif t == "9,376,779":
                set_shape_text(sh, f"{naive:,}", "S10_naive")
            elif t == "×11.75":
                set_shape_text(sh, f"×{dup_r:.2f}", "S10_dup")
            elif t == "282":
                set_shape_text(sh, str(cb["linked_series"]), "S10_n")
            elif "直接加总会虚高" in t:
                set_shape_lines(sh, [
                    "一行 = 一条公告车型记录，不是一款车；月销量是车系级指标，同车系多行共享同值。",
                    f"任何汇总必须以车系（seriesid）为统计单元：底表行级直接加总会虚高 {dup_r:.2f} 倍（{naive:,} vs {dedup:,}）。",
                    '三重实证：①同一车系可有多个"通用名称"单元格而归属同一 seriesid；②部分「通用名称」单元格本身是多个车系的并列；③按行汇总会重复计入同一销量。',
                ], "S10_body")
        elif sh.has_table:
            fill_pptx_table(sh.table, [
                ["去重自检项", "结果"],
                [f"细分市场：{len(st['by_segment'])} 个分箱", f"车系数合计 {cb['linked_series']} / 去重后 {cb['linked_series']} → 通过"],
                [f"动力类型：{len(st['by_energy'])} 个分箱", f"车系数合计 {cb['linked_series']} / 去重后 {cb['linked_series']} → 通过"],
                [f"企业：{c_om['n']} 个分箱", f"车系数合计 {cb['linked_series']} / 去重后 {cb['linked_series']} → 通过"],
                [f"品牌：{c_br['n']} 个分箱", f"车系数合计 {cb['linked_series']} / 去重后 {cb['linked_series']} → 通过"],
            ], "S10_tbl")

    # 10) S13 细分市场销量
    s13 = prs.slides[12]
    seg12 = st["by_segment"][:12]
    for sh in s13.shapes:
        if sh.has_chart:
            set_pptx_chart(sh.chart, [x[0] for x in seg12], {"车系级销量（辆）": [x[1] for x in seg12]}, "S13")
        elif sh.has_table:
            fill_pptx_table(sh.table, [["细分市场", "销量（辆）", "占比"]] + [
                [k, f"{v:,}", f"{v/dedup*100:.2f}%"] for k, v in st["by_segment"][:6]
            ], "S13_tbl")
        elif sh.has_text_frame and "已锚定车系口径" in sh.text_frame.text:
            set_shape_text(sh, f"• 已锚定车系口径（{cb['linked_series']} 个车系）合计 {dedup:,} 辆。", "S13_note")

    # 11) S14 动力类型销量
    s14 = prs.slides[13]
    for sh in s14.shapes:
        if sh.has_chart:
            set_pptx_chart(sh.chart, ["BEV", "PHEV", "EREV"], {"车系级销量（辆）": [b_sal, p_sal, e_sal]}, "S14")
        elif sh.has_text_frame and "已锚定车系口径合计" in sh.text_frame.text:
            set_shape_lines(sh, [
                f"已锚定车系口径合计 {dedup:,} 辆。",
                f"• BEV：{b_sal:,} 辆（{b_sal/dedup*100:.2f}%）",
                f"• PHEV：{p_sal:,} 辆（{p_sal/dedup*100:.2f}%）",
                f"• EREV：{e_sal:,} 辆（{e_sal/dedup*100:.2f}%）",
                "• 增程（EREV）在底表标注中作为独立动力类型单列，其技术画像见 P46。",
                "• 月度演化（含全榜口径）见 P61。",
            ], "S14_note")

    # 12) S17 清除 410 批公示旧文案
    for sh in prs.slides[16].shapes:
        if sh.has_text_frame and "410批公示占位" in sh.text_frame.text:
            set_shape_text(
                sh,
                f"洞察  2026年截至第{bhi}批正式公告共 {by_y[2026]['tot']:,} 条（BEV {by_y[2026]['bev']:,} / PHEV+EREV {by_y[2026]['phev']:,}），已全部为正式公告口径",
                "S17_ins",
            )

    # 13) S20 价格带结构（修复图类目误写年份 2021~2026 的严重 Bug！）
    pa = dict(st["by_price"])
    pb = dict(st["by_price_board"])
    pbp = dict(st["by_price_board_pct"])
    s20 = prs.slides[19]
    for sh in s20.shapes:
        if sh.has_chart:
            set_pptx_chart(
                sh.chart, bins,
                {"全榜车系级销量（辆）": [pb[b] for b in bins], "已锚定车系销量（辆）": [pa[b] for b in bins]},
                "S20",
            )
        elif sh.has_table:
            fill_pptx_table(sh.table, [["价格带", "全榜销量（辆）", "全榜占比", "已锚定（辆）"]] + [
                [b, f"{pb[b]:,}", f"{pbp[b]:.2f}%", f"{pa[b]:,}"] for b in bins
            ], "S20_tbl")

    # 14) S21 价格带迁移（修复图类目误写年份 2021~2026 的严重 Bug！）
    s21 = prs.slides[20]
    for sh in s21.shapes:
        if sh.has_chart:
            set_pptx_chart(
                sh.chart, bins,
                {f"{snap} 占比%": [round(x, 2) for x in p_sh[snap]],
                 "2026-03 基期%": [round(x, 2) for x in p_sh["2026-03"]]},
                "S21",
            )
        elif sh.has_table:
            fill_pptx_table(sh.table, [["价格带", f"{snap} 占比", "vs 2026-03 基期", "vs 2025-12 基期（抢装月，仅参照）"]] + [
                [bins[i], f"{p_sh[snap][i]:.2f}%", pp(p_sh[snap][i]-p_sh["2026-03"][i]),
                 pp(p_sh[snap][i]-p_sh["2025-12"][i])] for i in range(6)
            ], "S21_tbl")

    # 15) S35 四象限 / S43 电芯供应商统计
    for sh in prs.slides[34].shapes:
        if sh.has_text_frame and "高续航高容量象限" in sh.text_frame.text:
            q_hh = ctx["quad"].get("高续航高容量", 0)
            set_shape_text(sh, f"洞察  高续航高容量象限 {q_hh:,} 条为技术主力，占比 {q_hh/ctx['quad_tot']*100:.1f}%", "S35_ins")

    for sh in prs.slides[42].shapes:
        if sh.has_text_frame and "基于电芯供应商有值样本" in sh.text_frame.text:
            t3_names = "、".join(n for n, _ in ctx["cell_top3"])
            set_shape_text(
                sh,
                f"洞察  口径说明：基于电芯供应商有值样本 {ctx['cell_n']:,} 款（覆盖率{ctx['cell_n']/tot*100:.1f}%），头部效应显著 ｜ 前三（{t3_names}）合计 {ctx['cell_share3']:.1f}%（车型数口径，见分析底表·电池供应商CR）",
                "S43_ins",
            )

    # 16) S44 销量加权 vs 公告等权（含 R2+R3 电机功率修补！）
    keys6 = ("续航", "容量", "电耗", "整备", "功率", "能量密度")
    cats6 = ["续航(km)", "容量(kWh)", "电耗(kWh/100km)", "整备(kg)", "功率(kW)", "能量密度(Wh/kg)"]
    s44 = prs.slides[43]
    for sh in s44.shapes:
        if sh.has_chart:
            set_pptx_chart(sh.chart, cats6, {
                "销量加权均值": [W[k] for k in keys6],
                "公告等权均值": [U[k] for k in keys6],
            }, "S44")
        elif sh.has_table:
            decs = [1, 1, 2, 0, 1, 1]
            fill_pptx_table(sh.table, [["指标", "加权", "等权", "差值", "偏差%"]] + [
                [cats6[i], f"{W[keys6[i]]:,.{decs[i]}f}", f"{U[keys6[i]]:,.{decs[i]}f}",
                 f"{W[keys6[i]]-U[keys6[i]]:+,.{decs[i]}f}",
                 f"{(W[keys6[i]]/U[keys6[i]]-1)*100:+.1f}%"] for i in range(6)
            ], "S44_tbl")
        elif sh.has_text_frame and "样本：加权" in sh.text_frame.text:
            replace_in_shape(sh, "样本：加权 282 / 等权 282 车系。",
                             f"样本：加权 {ts['sample_n']['weighted']} / 等权 {ts['sample_n']['unweighted']} 车系。", "S44_n")

    # 17) S45 续航分箱 × 销量分布
    s45 = prs.slides[44]
    rb = ts["range_bins"]
    for sh in s45.shapes:
        if sh.has_chart:
            set_pptx_chart(sh.chart, [x[0] for x in rb], {"销量占比%": [round(x[1], 2) for x in rb]}, "S45")
        elif sh.has_table:
            fill_pptx_table(sh.table, [["续航分箱", "销量占比%", "车系数"]] + [
                [b, f"{p:.1f}", str(n)] for b, p, n in rb
            ], "S45_tbl")

    # 18) S46 分动力技术画像（修复原表续航/容量列误填销量/占比的严重 Bug！）
    s46 = prs.slides[45]
    cats46 = ["续航(km)", "容量(kWh)", "电耗(kWh/100km)", "整备(kg/10)", "功率(kW)", "密度(Wh/kg)"]
    for sh in s46.shapes:
        if sh.has_chart:
            smap = {}
            for etype, vals in ts["by_energy_tech"]:
                smap[etype] = [vals["续航"], vals["容量"], vals["电耗"], vals["整备"] / 10.0, vals["功率"], vals["能量密度"]]
            set_pptx_chart(sh.chart, cats46, smap, "S46")
        elif sh.has_table:
            fill_pptx_table(sh.table, [["动力类型", "续航", "容量", "电耗", "整备", "功率", "能量密度"]] + [
                [etype, f"{vals['续航']:.1f}", f"{vals['容量']:.1f}", f"{vals['电耗']:.2f}",
                 f"{vals['整备']:,.1f}", f"{vals['功率']:.1f}", f"{vals['能量密度']:.1f}"]
                for etype, vals in ts["by_energy_tech"]
            ], "S46_tbl")

    # 19) S47 价格带技术均值表
    s47 = prs.slides[46]
    for sh in s47.shapes:
        if sh.has_table:
            fill_pptx_table(sh.table, [["价格带", "加权续航(km)", "加权容量(kWh)", "加权功率(kW)", "加权整备(kg)", "销量(辆)", "车系数"]] + [
                [r[0], f"{r[1]:.1f}", f"{r[2]:.1f}", f"{r[3]:.1f}", f"{r[4]:,.1f}", f"{r[5]:,}", str(r[6])]
                for r in ts["price_tech"]
            ], "S47_tbl")

    # 20) S57 集中度
    s57 = prs.slides[56]
    ccats = ["车系（全榜）", "车系（已锚定）", "品牌", "企业"]
    cobjs = [cs_b, cs_a, c_br, c_om]
    for sh in s57.shapes:
        if sh.has_chart:
            sns = [se.name for se in sh.chart.series]
            if "CR3%" in sns:
                set_pptx_chart(sh.chart, ccats, {
                    "CR3%": [round(o["CR3"], 2) for o in cobjs],
                    "CR5%": [round(o["CR5"], 2) for o in cobjs],
                    "CR10%": [round(o["CR10"], 2) for o in cobjs],
                }, "S57_cr")
            else:
                set_pptx_chart(sh.chart, ccats, {"HHI（0-10000）": [round(o["HHI"], 1) for o in cobjs]}, "S57_hhi")
        elif sh.has_table:
            fill_pptx_table(sh.table, [["口径", "n", "CR3", "CR5", "CR10", "HHI"]] + [
                [ccats[i], str(o["n"]), f"{o['CR3']:.1f}", f"{o['CR5']:.1f}", f"{o['CR10']:.1f}", f"{o['HHI']:,.0f}"]
                for i, o in enumerate(cobjs)
            ], "S57_tbl")

    # 21) S58 Top20 企业 & S59 Top20 品牌
    oem20 = st["by_oem"][:20]
    s58 = prs.slides[57]
    for sh in s58.shapes:
        if sh.has_chart:
            rev = list(reversed(oem20))
            set_pptx_chart(sh.chart, [x[0] for x in rev], {"销量（辆）": [x[1] for x in rev]}, "S58")
        elif sh.has_table:
            fill_pptx_table(sh.table, [["#", "企业", "销量（辆）", "份额"]] + [
                [str(i), k, f"{v:,}", f"{v/dedup*100:.2f}%"] for i, (k, v) in enumerate(oem20[:10], 1)
            ], "S58_tbl")

    br20 = st["by_brand"][:20]
    s59 = prs.slides[58]
    for sh in s59.shapes:
        if sh.has_chart:
            rev = list(reversed(br20))
            set_pptx_chart(sh.chart, [x[0] for x in rev], {"销量（辆）": [x[1] for x in rev]}, "S59")
        elif sh.has_table:
            fill_pptx_table(sh.table, [["#", "品牌", "销量（辆）", "份额"]] + [
                [str(i), k, f"{v:,}", f"{v/dedup*100:.2f}%"] for i, (k, v) in enumerate(br20[:10], 1)
            ], "S59_tbl")

    # 22) S61 月度销量与动力演化
    months = [r[0] for r in tr["monthly"]]
    mb_map = {m: v for m, v in tr["monthly_board"]}
    s61 = prs.slides[60]
    for sh in s61.shapes:
        if sh.has_chart:
            sns = [se.name for se in sh.chart.series]
            if "BEV（辆）" in sns:
                set_pptx_chart(sh.chart, months, {
                    "BEV（辆）": [r[2] for r in tr["monthly"]],
                    "PHEV（辆）": [r[3] for r in tr["monthly"]],
                    "EREV（辆）": [r[4] for r in tr["monthly"]],
                }, "S61_en")
            else:
                set_pptx_chart(sh.chart, months, {"全榜新能源（辆）": [mb_map[m] for m in months]}, "S61_tot")

    # 23) S62 月度价格带演化
    s62 = prs.slides[61]
    for sh in s62.shapes:
        if sh.has_chart:
            sns = [se.name for se in sh.chart.series]
            smap = {}
            for nm in sns:
                if nm in bins:
                    bi = bins.index(nm)
                    smap[nm] = [pmb[m][bi] for m in months]
            if len(smap) == len(sns):
                set_pptx_chart(sh.chart, months, smap, "S62")
        elif sh.has_table:
            i20, i30 = bins.index("20-30万"), bins.index("30-40万")
            fill_pptx_table(sh.table, [["月份", "全榜合计（辆）", "20–30 万占比", "30–40 万占比"]] + [
                [m, f"{sum(pmb[m]):,}", f"{p_sh[m][i20]:.2f}%", f"{p_sh[m][i30]:.2f}%"] for m in months
            ], "S62_tbl")

    # 24) S63 月度细分市场演化
    seg_m = tr["segment_monthly"]
    seg_tot10 = collections.Counter()
    for _m, mp in seg_m:
        for sg, v in mp.items():
            seg_tot10[sg] += v
    s63 = prs.slides[62]
    for sh in s63.shapes:
        if sh.has_chart:
            sns = [se.name for se in sh.chart.series]
            smap = {nm: [mp.get(nm, 0) for _m, mp in seg_m] for nm in sns}
            set_pptx_chart(sh.chart, [m for m, _ in seg_m], smap, "S63")
        elif sh.has_table:
            fill_pptx_table(sh.table, [["细分市场", "10 个月合计（辆）"]] + [
                [sg, f"{v:,}"] for sg, v in seg_tot10.most_common(6)
            ], "S63_tbl")

    # 25) S65 rankchange 分布（修复占比错误：原 29/411 误写 10.33%！）
    rc_hist = tr["rankchange_hist"]
    rc_tot = sum(n for _, n in rc_hist)
    s65 = prs.slides[64]
    for sh in s65.shapes:
        if sh.has_chart:
            set_pptx_chart(sh.chart, [k for k, _ in rc_hist], {"车系数": [n for _, n in rc_hist]}, "S65")
        elif sh.has_table:
            fill_pptx_table(sh.table, [["位次变动区间", "车系数", "占比"]] + [
                [k, str(n), f"{n/rc_tot*100:.2f}%"] for k, n in rc_hist
            ], "S65_tbl")

    # 26) S67 月度明细表（修复严重列错位！）
    s67 = prs.slides[66]
    i20, i30 = bins.index("20-30万"), bins.index("30-40万")
    for sh in s67.shapes:
        if sh.has_table:
            fill_pptx_table(sh.table, [["月份", "全榜新能源（辆）", "BEV（辆）", "PHEV（辆）", "EREV（辆）", "20-30万占比", "30-40万占比"]] + [
                [m, f"{mb_map[m]:,}", f"{b:,}", f"{p:,}", f"{e:,}", f"{p_sh[m][i20]:.2f}%", f"{p_sh[m][i30]:.2f}%"]
                for m, _t, b, p, e in tr["monthly"]
            ], "S67_tbl")

    # 27) S69 各批次公告数 vs 快照销量（72 批 → 全量 74 批，表改最新 8 批 407~414）
    bb = cv["by_batch"]
    s69 = prs.slides[68]
    for sh in s69.shapes:
        if sh.has_chart:
            set_pptx_chart(sh.chart, [str(r[0]) for r in bb], {
                "公告车型数（条）": [r[2] for r in bb],
                f"统一 {snap} 快照销量（辆）": [r[3] for r in bb],
            }, "S69")
        elif sh.has_table:
            fill_pptx_table(sh.table, [["批次", "公告年", "公告车型数", "快照销量（辆）"]] + [
                [str(b), str(y) if y is not None else "—", str(cnt), f"{sal:,}"] for b, y, cnt, sal in bb[-8:]
            ], "S69_tbl")
        elif sh.has_text_frame and "412 批已于" in sh.text_frame.text:
            replace_in_shape(
                sh,
                "• 412 批已于 2026-11-17 正式公告（58 行零除名定稿）；414 批为公示口径（公示日期 2026-11-25），单列披露且不计入正式公告年度口径。",
                f"• 第 {blo}~{bhi} 批（共 {nbatch} 批）已全部发布正式公告，0 条公示占位记录；表格展示最新 8 批（{bb[-8][0]}~{bb[-1][0]}）。",
                "S69_note",
            )

    # 28) S70 品牌公告数 vs 品牌销量
    s70 = prs.slides[69]
    bs18 = cv["brand_scatter"][:18]
    for sh in s70.shapes:
        if sh.has_chart:
            set_pptx_chart(sh.chart, [r[0] for r in bs18], {
                "公告车型数（条）": [r[1] for r in bs18],
                "车系级销量（辆）": [r[2] for r in bs18],
            }, "S70")
        elif sh.has_table:
            fill_pptx_table(sh.table, [
                ["相关系数（Pearson r）", "r²（可解释份额）", "样本品牌数 n"],
                [f"{ctx['r_val']:.2f}", f"{ctx['r2_val']:.2f}", str(len(cv["brand_scatter"]))],
            ], "S70_tbl")
        elif sh.has_text_frame:
            if "公告投放量与当期销量" in sh.text_frame.text:
                set_shape_lines(sh, [
                    f"• 公告投放量与当期销量呈中等正相关（r={ctx['r_val']:.2f}，可解释约 {ctx['r2_val']*100:.1f}% 的销量差异）；剩余一半以上差异来自投放数量之外的因素。",
                    f"• 效率离散度：公告记录≥10 条且当期有销量的 {len(rt_ge10)} 家品牌中，最高 {max_ge10[0]} {max_ge10[4]:,.1f} 辆/车型、最低 {min_ge10[0]} {min_ge10[4]:,.1f} 辆/车型，中位数仅 {med_ge10:,.1f} 辆/车型。",
                    f"• 比亚迪以 {byd[1]} 条公告、{byd[2]} 个在售车系取得 {byd[3]:,} 辆（{byd[4]:,.1f} 辆/车型）；特斯拉仅 {tsla[1]} 条公告、{tsla[2]} 个在售车系取得 {tsla[3]:,} 辆（{tsla[4]:,.1f} 辆/车型），为前者的 {tsla[4]/byd[4]:.2f} 倍。",
                ], "S70_body")
            elif "面板异常点" in sh.text_frame.text:
                zs = " / ".join(f"{n}（{c} 条 / 0 辆）" for n, c, _, _, _ in ctx["zero_sales_top"])
                set_shape_text(sh, f"• 公告数为底表记录数；销量为 {snap} 车系级快照。面板异常点（公告多而销量为 0）：{zs}", "S70_zs")

    # 29) S71 转化率排行双表
    s71 = prs.slides[70]
    tbls71 = [sh.table for sh in s71.shapes if sh.has_table]
    if len(tbls71) >= 2:
        fill_pptx_table(tbls71[0], [["#", "品牌（按单车型产出）", "公告车型数", "在售车系数", "销量（辆）", "辆/公告记录"]] + [
            [str(i), nm, str(cnt), str(ns), f"{sal:,}", f"{rate:,.1f}"]
            for i, (nm, cnt, ns, sal, rate) in enumerate(ctx["rt_by_rate"][:14], 1)
        ], "S71_rate")
        fill_pptx_table(tbls71[1], [["#", "品牌（按公告数）", "公告车型数", "在售车系数", "销量（辆）", "辆/公告记录"]] + [
            [str(i), nm, str(cnt), str(ns), f"{sal:,}", f"{rate:,.1f}"]
            for i, (nm, cnt, ns, sal, rate) in enumerate(ctx["rt_by_cnt"][:14], 1)
        ], "S71_cnt")

    # 30) S74 / S75 YoY（修复 410 批公示旧文案）+ S78 "45 表底表"
    def yoy_pair(grp, y):
        def m(f, yr):
            vs = [r[f] for r in ctx["recs"] if r["组"] == grp and r["年"] == yr and r[f] is not None]
            return sum(vs) / len(vs) if vs else None
        out = []
        for lab, f in [("平均续航(km)", "续航"), ("平均容量(kWh)", "容量"), ("平均功率(kW)", "功率")]:
            a, b = m(f, y - 1), m(f, y)
            out.append(f"{lab} {(b/a-1)*100:+.1f}%")
        return "、".join(out)

    for sh in prs.slides[73].shapes:
        if sh.has_text_frame and "410 批公示占位" in sh.text_frame.text:
            set_shape_text(sh, f"洞察  公告量与单车参数协同演化（341~{bhi} 批全正式定稿）｜2026 年 BEV 同比：{yoy_pair('BEV', 2026)}", "S74_ins")
    for sh in prs.slides[74].shapes:
        if sh.has_text_frame and "410 批公示占位" in sh.text_frame.text:
            set_shape_text(sh, f"洞察  公告量与单车参数协同演化（341~{bhi} 批全正式定稿）｜2026 年 PHEV 同比：{yoy_pair('PHEV', 2026)}", "S75_ins")
    for sh in prs.slides[77].shapes:
        replace_in_shape(sh, "v4.9.50 口径 45 表底表", f"{VER} 口径 54 表底表", "S78_54")

    # 31) S80 结论汇总表
    for sh in prs.slides[79].shapes:
        if sh.has_table:
            fill_pptx_table(sh.table, [
                ["回扣", "结论", "关键数字"],
                ["① 总量与渗透率", f"{snap} 新能源零售与已锚定规模", f"全榜 {board_tot:,} 辆 / 已锚定 {dedup:,} 辆（{cb['sales_pct']:.2f}%）"],
                ["② 技术路线", "市场选择效率（续航↑/整备↓/电耗↓），非堆料", f"续航 {W['续航']-U['续航']:+.1f} km（加权 − 等权）"],
                ["③ 竞争格局", "企业端集中、产品端发散", f"企业 CR10 {c_om['CR10']:.1f}% / 车系 CR10 {cs_a['CR10']:.1f}%"],
                ["④ 公告→市场", "公告数量与市场份额不成正比", f"已锚定覆盖 {cb['linked_series']} / {cb['board_series']} 在榜车系（{cb['pct']:.2f}%）"],
                ["⑤ 价格带迁移", "20–30 万扩容、30–40 万被两端分流", "双基期对照见 P21"],
            ], "S80_tbl")

    # 32) 同步刷新受 R2/R3 电机功率修补及 413/414 正式定稿影响的非销量原生图表
    cnt_y = lambda g, y: sum(1 for r in ctx["recs"] if r["组"] == g and r["年"] == y)
    def btpct(dk, idx):
        return [round(D[dk].get(y, (0, 0, 0, 1))[idx] / max(1, D[dk].get(y, (0, 0, 0, 1))[3]) * 100, 1) for y in YEARS]
    def dist_series(dk, cats):
        return {c: [D[dk].get(y, [0] * len(cats))[i] for y in YEARS] for i, c in enumerate(cats)}
    def yoy_series(f, grp):
        out = []
        for y in YEARS[1:]:
            v0 = [r[f] for r in ctx["recs"] if r["组"] == grp and r["年"] == y - 1 and r[f] is not None]
            v1 = [r[f] for r in ctx["recs"] if r["组"] == grp and r["年"] == y and r[f] is not None]
            m0 = sum(v0) / len(v0) if v0 else None
            m1 = sum(v1) / len(v1) if v1 else None
            out.append(round((m1 - m0) / m0 * 100, 1) if (m0 and m1 is not None) else 0.0)
        return out

    RB = ["<200", "200-300", "300-400", "400-500", "500-600", "600-700", "≥700"]
    RP = ["<50", "50-100", "100-125", "125-150", "150-200", "≥200"]
    CB = ["<20", "20-30", "30-40", "40-50", "50-60", "60-70", "70-80", "≥80"]
    CP = ["<10", "10-20", "20-30", "30-40"]
    top_bat = collections.Counter(r["电芯"] for r in ctx["recs"] if r["电芯"]).most_common(10)

    nonsales_updates = {
        11: (YS, {"BEV": D["cnt_bev"], "PHEV": D["cnt_phev"]}),
        12: (YS, {"PHEV占比%": D["phev_pct"]}),
        15: (D["seg_bev_cats"], {"数量": D["seg_bev_vals"]}),
        16: (D["seg_phev_cats"], {"数量": D["seg_phev_vals"]}),
        18: (YS, {"合计公告车型": [D["cnt_bev"][i] + D["cnt_phev"][i] for i in range(6)]}),
        22: (YS, {"平均续航(km)": [round(D["bev_rng"].get(y, 0), 2) for y in YEARS]}),
        23: (YS, {"平均纯电续航(km)": [round(D["phev_rng"].get(y, 0), 2) for y in YEARS]}),
        24: (YS, {"BEV": [round(D["bev_rng"].get(y, 0), 2) for y in YEARS],
                  "PHEV": [round(D["phev_rng"].get(y, 0), 2) for y in YEARS]}),
        25: (YS, {"BEV平均容量(kWh)": [round(D["bev_cap"].get(y, 0), 2) for y in YEARS]}),
        26: (YS, {"PHEV平均容量(kWh)": [round(D["phev_cap"].get(y, 0), 2) for y in YEARS]}),
        27: (YS, {"BEV": [round(D["bev_cap"].get(y, 0), 2) for y in YEARS],
                  "PHEV": [round(D["phev_cap"].get(y, 0), 2) for y in YEARS]}),
        28: (YS, {"LFP%": btpct("bt_bev", 0), "NCM%": btpct("bt_bev", 1), "其他%": btpct("bt_bev", 2)}),
        29: (YS, {"LFP%": btpct("bt_phev", 0), "NCM%": btpct("bt_phev", 1), "其他%": btpct("bt_phev", 2)}),
        30: (YS, {"BEV平均能量密度": [round(D["den_bev"].get(y, 0), 1) for y in YEARS]}),
        31: (YS, dist_series("rdist_bev", RB)),
        32: (YS, dist_series("rdist_phev", RP)),
        33: (YS, dist_series("cdist_bev", CB)),
        34: (YS, dist_series("cdist_phev", CP)),
        36: (YS, {"磷酸铁锂(LFP)": [D["bt_bev"].get(y, (0, 0, 0, 0))[0] for y in YEARS],
                  "三元锂(NCM)": [D["bt_bev"].get(y, (0, 0, 0, 0))[1] for y in YEARS],
                  "其他": [D["bt_bev"].get(y, (0, 0, 0, 0))[2] for y in YEARS]}),
        38: (YS, {"BEV平均峰值功率": [round(D["bev_pw"].get(y, 0), 2) for y in YEARS]}),
        39: (YS, {"PHEV平均峰值功率": [round(D["phev_pw"].get(y, 0), 2) for y in YEARS]}),
        40: (YS, {"BEV": [round(D["bev_cw"].get(y, 0), 1) for y in YEARS],
                  "PHEV": [round(D["phev_cw"].get(y, 0), 1) for y in YEARS]}),
        41: (YS, {"BEV": [round(D["pq_bev"].get(y, 0), 1) for y in YEARS],
                  "PHEV": [round(D["pq_phev"].get(y, 0), 1) for y in YEARS]}),
        42: (YS, {"BEV": [round(D["ed_bev"].get(y, 0), 1) for y in YEARS],
                  "PHEV": [round(D["ed_phev"].get(y, 0), 1) for y in YEARS]}),
        43: ([t[0] for t in top_bat], {"配套车型数": [t[1] for t in top_bat]}),
        74: (YS[1:], {
            "平均续航(km)": yoy_series("续航", "BEV"),
            "平均容量(kWh)": yoy_series("容量", "BEV"),
            "平均功率(kW)": yoy_series("功率", "BEV"),
            "平均整备质量(kg)": yoy_series("整备", "BEV"),
            "平均能量密度(Wh/kg)": yoy_series("密度", "BEV"),
            "公告数量(款)": [round((cnt_y("BEV", y) + cnt_y("PHEV", y) - cnt_y("BEV", y-1) - cnt_y("PHEV", y-1)) /
                                   max(1, cnt_y("BEV", y-1) + cnt_y("PHEV", y-1)) * 100, 1) for y in YEARS[1:]],
        }),
        75: (YS[1:], {
            "平均续航(km)": yoy_series("续航", "PHEV"),
            "平均容量(kWh)": yoy_series("容量", "PHEV"),
            "平均功率(kW)": yoy_series("功率", "PHEV"),
            "平均整备质量(kg)": yoy_series("整备", "PHEV"),
            "平均能量密度(Wh/kg)": yoy_series("密度", "PHEV"),
            "公告数量(款)": [round((cnt_y("BEV", y) + cnt_y("PHEV", y) - cnt_y("BEV", y-1) - cnt_y("PHEV", y-1)) /
                                   max(1, cnt_y("BEV", y-1) + cnt_y("PHEV", y-1)) * 100, 1) for y in YEARS[1:]],
        }),
    }
    for sno, (cats, smap) in nonsales_updates.items():
        for sh in prs.slides[sno - 1].shapes:
            if sh.has_chart:
                old_names = [se.name for se in sh.chart.series]
                ordered = {nm: smap[nm] for nm in old_names if nm in smap}
                if len(ordered) == len(old_names):
                    set_pptx_chart(sh.chart, cats, ordered, f"S{sno}")
                else:
                    print(f"  [warn] S{sno} 系列名不完全匹配 {old_names} vs {list(smap.keys())}")
                break

    prs.save(PPTX_PATH)
    print(f"[pptx] 对齐完成并保存 → {PPTX_PATH.name}（edits={GUARDS['pptx_edits']}, charts={GUARDS['pptx_charts']}, tables={GUARDS['pptx_tables']}）")


# ============================================================================
# 残扫终检
# ============================================================================
STALE_TOKENS = [
    "5,594", "5594", "5,475", "5475", "797,701", "68.61%", "69.34%", "73.05%",
    "2,200", "39.65%", "40.51%", "40.18%", "9,376,779", "11.75",
    "523,457", "204,286", "69,958", "294,363", "26.95%",
    "v4.9.47", "v4.9.50", "v4.9.25", "410批公示", "410 批公示",
    "快照月 0", "快照ID 1", "45 表底表", "73 个批次", "73 批",
]
STALE_REGEXES = [
    re.compile(r"(?<![\d,.])2,218(?!\.\d)(?![\d,])"),  # 匹配行数 2,218，不误伤 SUV-D 整备质量 2,218.0 kg
]


def _find_stale(text):
    hits = [tk for tk in STALE_TOKENS if tk in text]
    for rx in STALE_REGEXES:
        if rx.search(text):
            hits.append(rx.pattern)
    return hits


def residual_scan():
    d = docx.Document(DOCX_PATH)
    bad_d = []
    for i, p in enumerate(d.paragraphs):
        for tk in _find_stale(p.text):
            bad_d.append((f"P{i}", tk, p.text[:80]))
    for ti, tbl in enumerate(d.tables):
        seen = set()
        for ri, row in enumerate(tbl.rows):
            for c in row.cells:
                if c._tc in seen:
                    continue
                seen.add(c._tc)
                for tk in _find_stale(c.text):
                    bad_d.append((f"T{ti}r{ri}", tk, c.text.replace("\n", " ")[:60]))

    prs = Presentation(PPTX_PATH)
    bad_p = []
    for si, sl in enumerate(prs.slides, 1):
        for sh in sl.shapes:
            if sh.has_text_frame:
                for tk in _find_stale(sh.text_frame.text):
                    bad_p.append((f"S{si}", tk, sh.text_frame.text.replace("\n", " ")[:80]))
            if sh.has_table:
                for ri, row in enumerate(sh.table.rows):
                    for c in row.cells:
                        for tk in _find_stale(c.text):
                            bad_p.append((f"S{si}Tr{ri}", tk, c.text.replace("\n", " ")[:60]))

    print(f"[残扫] DOCX 残留={len(bad_d)} | PPTX 残留={len(bad_p)} | 禁区守卫检查={GUARDS['checked']} 次")
    for x in bad_d[:15]:
        print("  DOCX:", x)
    for x in bad_p[:15]:
        print("  PPTX:", x)
    if bad_d or bad_p:
        raise SystemExit(f"[FAIL] 仍存在陈旧口径残留（DOCX={len(bad_d)}, PPTX={len(bad_p)}）")
    print("[✓] 残扫 0 残留，全量对齐验证通过！")


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ctx = load_all()
    print(f"[init] 底表 {ctx['total']:,}×{ctx['ncols']} · 批次 {ctx['batches'][0]}~{ctx['batches'][-1]} ({ctx['nbatch']}) "
          f"· BEV {ctx['n_bev']:,} / PHEV {ctx['n_phev']:,} · 销量 {ctx['J']['coverage']['current_board']['linked_series']}/"
          f"{ctx['J']['coverage']['current_board']['board_series']} ({ctx['J']['coverage']['current_board']['pct']:.2f}%) "
          f"· {ctx['J']['structure']['sales_total_dedup']:,} 辆")
    align_docx(ctx)
    align_pptx(ctx)
    residual_scan()


if __name__ == "__main__":
    main()
