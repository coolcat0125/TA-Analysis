# -*- coding: utf-8 -*-
"""v4.9.67 R5：消化 verify_consistency.py 残余告警与 BEV/哪吒 历史共识残留清理（零猜测取证）。

三大 100% 证据闭环模块（严格遵守 AGENTS.md 与四大原则）：
  W4_DOC3 (13 行 / 13 格)：
    依据《减免车辆购置税的新能源汽车车型目录（第38批·正式）》414_doc3_tax_purchase38.txt
    （脚注显式标注"插电式混合动力汽车燃料消耗量仅包括传统燃料/不含电能折算"，
    且与 b412/b413/b414 车船税目录 42/42 重叠型号 100% 逐值相等），
    将 13 条双空 W4 行的官方传统燃料消耗量写入「B状态油耗(L/100km)」
    （不写「综合油耗(L/100km)」，严守 AGENTS 2026-11-28 规则）。
    预计 W4: 39 → 26。

  W5_G32 (31 行 / 128 格)：
    清理 343 批 31 条 THZ700*BEVS*（27 条哪吒N01 + 4 条哪吒V）因占位键
    `(企业=合众, 通用名称='纯电动轿车', BEV)` 组n=32 误灌的哪吒U参数：
      - 轴距(mm)=2770 → (置空)（31 格，直接消除全部 27 条 W5：27 → 0）
      - 车长(mm)=4760（由假轴距 2770×1.72 推导）→ (置空)（4 条哪吒V）
      - 电机型号=TZ180XS070 → (置空)（31 格）
      - 前电机/电机总功率 (120 / 270，后者系 120+假rp150)：
          * THZ7000BEVS111 / 112 经 E1102/E0915 官方唯一确证改为 40 / 40 kW（4 格）
          * 其余 29 行 → (置空)（58 格）

  BEV_RESID (610 行 / 636 格)：
    清理全表 BEV 行残留的物理不可能燃油/发动机字段，统一置语义占位 `不适用(BEV)`
    （对齐现有 3,877/3,877 综合油耗/排量/发动机型号与 2,716/3,877 已占位基线）：
      - B状态油耗(L/100km)：610 格（586 格占位共识 '4.36' + 24 格 PHEV→BEV 遗留值）
      - 发动机功率(kW)：14 格（v4.9.50 PHEV→BEV 遗留）
      - 发动机生产企业：12 格（含 414|MR6511BEV100 电机企串列）

不擅改（显式留档，零猜测）：
  - W2:1（359|DD7000BEVWRA）：b358 doc4 确证 rng=180 / cw=900 / cap=16.32，
    但 E1102/E0915 均未收录 13.1 电耗值，无官方依据改值，维持留档。
  - W4 其余 26 行（历史批次 18 + 414 未入税目录 5 + 411/412 4 - 含 402|None 1）：
    本地官方源无燃料数据，维持留档。

用法：
  python -X utf8 fix_warns_v4967.py --check
  python -X utf8 fix_warns_v4967.py --apply --expect-sha <sha256>
"""
import argparse
import hashlib
import json
import re
import shutil
import sys
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import PatternFill

HERE = Path(__file__).resolve().parent
WS = HERE.parent
ROOT = WS.parents[1]
WB = WS / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
ENERGY_1102 = ROOT / "01_当前数据" / "能耗数据" / "工信部新能源车型能耗数据_20261102.xlsx"
DOC3_414 = Path(r"D:\#AI\00 Project\17 TA analysis\02-数据底表\data\nev-announcements\raw\b414\414_doc3_tax_purchase38.txt")
ARCHIVE = WS / "archive"
OUT_REPORT = WS / "audit-output" / "v4967_warns_fix_report.json"

SHEET_MAIN = "NEV公告参数汇总"
SHEET_LEDGER = "变更记录"
SHEET_ERR = "错误纠正台账"
NA_BEV = "不适用(BEV)"
MISSING = {"", "/", "-", "--", "—", "N/A", "NA", "0", "未填报", "无", "无信息",
           "待查", "待核实", "待确认", "未知", "？", "?", "None", "未提供", "不适用"}


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def norm_m(v) -> str:
    return re.sub(r"\s+", "", str(v or "")).upper()


def is_empty(v) -> bool:
    return v is None or str(v).strip() in MISSING


def vals_equal(a, b) -> bool:
    if a is None and b is None:
        return True
    if a is None or b is None:
        return False
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) < 1e-6
    return str(a).strip() == str(b).strip()


def parse_doc3_phev_fuel(path: Path) -> tuple[dict[str, str], bool]:
    """解析 414_doc3_tax_purchase38.txt 插电式混合动力乘用车段传统燃料消耗量。"""
    txt = path.read_text(encoding="utf-8", errors="replace")
    has_note = "插电式混合动力汽车燃料消耗量仅包括传统燃料/不含电能折算" in txt
    res: dict[str, str] = {}
    in_phev = False
    in_pass = False
    for line in txt.splitlines():
        s = line.strip()
        if "二、插电式混合动力汽车" in s:
            in_phev = True
            in_pass = False
            continue
        if in_phev and "（一）乘用车" in s:
            in_pass = True
            continue
        if in_phev and in_pass and s.startswith(("（二）", "三、", "注：")):
            if s.startswith(("（二）", "三、")):
                break
            continue
        if in_phev and in_pass and s and s[0].isdigit() and "\t" in line:
            cols = [c.strip() for c in line.split("\t")]
            # 12 cols: 序号 企业 型号 通用名称 产品名称 续航 燃料消耗量 排量 整备 电池质量 电池能量 备注
            if len(cols) >= 11:
                model = norm_m(cols[2])
                fuel_raw = cols[6].strip()
                if model and fuel_raw and fuel_raw not in ("-", "/"):
                    if re.fullmatch(r"\d+(?:\.\d+)?(?:/\d+(?:\.\d+)?)*", fuel_raw):
                        res[model] = fuel_raw
    return res, has_note


def parse_fuel_value(s: str):
    if "/" in s:
        return s
    val = float(s)
    if not (0.1 <= val <= 30.0):
        raise ValueError(f"Fuel value out of guard [0.1, 30.0]: {s}")
    return round(val, 2)


def load_e1102_single_motor(path: Path) -> dict[str, float]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb["新能源车型能耗"]
    rows = ws.iter_rows(values_only=True)
    hdr = list(next(rows))
    im = hdr.index("车辆型号")
    ip = hdr.index("驱动电机峰值功率(kW)")
    by_m = defaultdict(set)
    for r in rows:
        m = norm_m(r[im])
        p = str(r[ip]).strip() if r[ip] is not None else ""
        if m and p:
            by_m[m].add(p)
    wb.close()
    out = {}
    for m, evs in by_m.items():
        if len(evs) == 1:
            s = next(iter(evs))
            if "/" not in s and ":" not in s:
                s2 = re.sub(r"\s*kW\s*$", "", s.strip(), flags=re.I)
                try:
                    out[m] = float(s2)
                except ValueError:
                    pass
    return out


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--expect-sha", default="")
    args = ap.parse_args()
    if not (args.check or args.apply):
        ap.error("请指定 --check 或 --apply")

    wb_sha = sha256(WB)
    print(f"[i] 当前工作簿 SHA-256: {wb_sha}")
    if args.apply:
        if not args.expect_sha:
            raise SystemExit("[FATAL] --apply 必须指定 --expect-sha")
        if wb_sha.lower() != args.expect_sha.lower():
            raise SystemExit(f"[FATAL] SHA 不匹配！期望 {args.expect_sha}，实际 {wb_sha}")

    if not DOC3_414.exists():
        raise SystemExit(f"[FATAL] 缺官方文件：{DOC3_414}")
    doc3_fuel, has_note = parse_doc3_phev_fuel(DOC3_414)
    if not has_note:
        raise SystemExit("[FATAL] 414_doc3 未找到 B 状态燃料消耗量语义脚注！")
    print(f"[i] 414_doc3 解析 PHEV 乘用车燃料消耗量 {len(doc3_fuel)} 款（脚注校验 OK）")

    e1102_single = load_e1102_single_motor(ENERGY_1102)

    wb = openpyxl.load_workbook(WB)
    ws = wb[SHEET_MAIN]
    hdr = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
    idx = {h: i + 1 for i, h in enumerate(hdr)}

    # Collect 组n=32 keys from 变更记录
    wsl_ro = wb[SHEET_LEDGER]
    g32_keys = set()
    g32_len_derived = set()
    for r in wsl_ro.iter_rows(min_row=2, values_only=True):
        if len(r) < 9:
            continue
        b = str(r[1] or "").strip()
        m = norm_m(r[2])
        fld = str(r[4] or "").strip()
        chg = str(r[5] or "")
        src = str(r[8] or "")
        if "组n=32" in src and fld == "轴距(mm)" and m:
            g32_keys.add((b, m))
        if chg == "轴距估算" and "2770×系数1.72" in src and m:
            g32_len_derived.add((b, m))

    edits = []  # (row_no, col_name, old_val, new_val, group, chg_type, reason, clear_fill)

    # Track main rows for inspection
    for r in range(2, ws.max_row + 1):
        b_raw = ws.cell(row=r, column=idx["批次"]).value
        m_raw = ws.cell(row=r, column=idx["产品型号"]).value
        b = str(b_raw or "").strip()
        m = norm_m(m_raw)
        pt = str(ws.cell(row=r, column=idx["动力类型"]).value or "").strip()
        is_bev = ("BEV" in pt) or ("纯电" in pt)
        is_phev = ("PHEV" in pt) or ("插" in pt)

        # --- Module 1: W4_DOC3 (batch 414 PHEV with both oil & B状态油耗 empty) ---
        if b == "414" and is_phev and m in doc3_fuel:
            oil = ws.cell(row=r, column=idx["综合油耗(L/100km)"]).value
            boil = ws.cell(row=r, column=idx["B状态油耗(L/100km)"]).value
            if is_empty(oil) and is_empty(boil):
                raw_f = doc3_fuel[m]
                val_f = parse_fuel_value(raw_f)
                edits.append((
                    r, "B状态油耗(L/100km)", boil, val_f,
                    "W4_DOC3", "官方目录补缺(B状态油耗)",
                    f"414_doc3 购置税目录第38批·正式（仅传统燃料/不含电能折算={raw_f} L/100km）",
                    False,
                ))

        # --- Module 2: W5_G32 (343 batch THZ 组n=32 fake 哪吒U consensus) ---
        if (b, m) in g32_keys:
            wb_val = ws.cell(row=r, column=idx["轴距(mm)"]).value
            if str(wb_val or "").strip() in ("2770", "2770.0"):
                edits.append((
                    r, "轴距(mm)", wb_val, None,
                    "W5_G32", "占位键企业车系共识污染清理",
                    f"v4.9.67：343批占位键(合众,'纯电动轿车',BEV)组n=32误灌哪吒U轴距 2770（消除 W5）→ 置空",
                    True,
                ))
            len_val = ws.cell(row=r, column=idx["车长(mm)"]).value
            if (b, m) in g32_len_derived and str(len_val or "").strip() in ("4760", "4760.0"):
                edits.append((
                    r, "车长(mm)", len_val, None,
                    "W5_G32", "占位键企业车系共识污染清理",
                    f"v4.9.67：车长 4760 系由假轴距 2770×1.72 估算（非实测）→ 置空",
                    True,
                ))
            mm_val = ws.cell(row=r, column=idx["电机型号"]).value
            if str(mm_val or "").strip() == "TZ180XS070":
                edits.append((
                    r, "电机型号", mm_val, None,
                    "W5_G32", "占位键企业车系共识污染清理",
                    f"v4.9.67：343批占位键组n=32误灌哪吒U电机型号 TZ180XS070 → 置空",
                    True,
                ))
            fp_val = ws.cell(row=r, column=idx["前电机功率/扭矩"]).value
            tp_val = ws.cell(row=r, column=idx["电机总功率/扭矩"]).value
            ep = e1102_single.get(m)
            if ep is not None and 5.0 <= ep <= 500.0:
                ep_num = int(round(ep)) if abs(ep - round(ep)) < 1e-6 else round(ep, 2)
                if str(fp_val or "").strip() in ("120", "120.0"):
                    edits.append((
                        r, "前电机功率/扭矩", fp_val, ep_num,
                        "W5_G32", "官方能耗库确证纠偏",
                        f"v4.9.67：占位键组n=32误灌 120kW，按 E1102/E0915 唯一型号确证改为 {ep_num}kW",
                        False,
                    ))
                if str(tp_val or "").strip() in ("270", "270.0"):
                    edits.append((
                        r, "电机总功率/扭矩", tp_val, ep_num,
                        "W5_G32", "官方能耗库确证纠偏",
                        f"v4.9.67：占位键组n=32+416叠加误灌 270kW，按 E1102/E0915 唯一型号确证改为 {ep_num}kW",
                        False,
                    ))
            else:
                if str(fp_val or "").strip() in ("120", "120.0"):
                    edits.append((
                        r, "前电机功率/扭矩", fp_val, None,
                        "W5_G32", "占位键企业车系共识污染清理",
                        f"v4.9.67：343批占位键组n=32误灌哪吒U前电机 120kW，无官方唯一证据 → 置空",
                        True,
                    ))
                if str(tp_val or "").strip() in ("270", "270.0"):
                    edits.append((
                        r, "电机总功率/扭矩", tp_val, None,
                        "W5_G32", "占位键企业车系共识污染清理",
                        f"v4.9.67：343批占位键组n=32(120)+组n=416(rp=150)叠加误灌总功率 270kW，无官方唯一证据 → 置空",
                        True,
                    ))

        # --- Module 3: BEV_RESID (impossible B状态油耗 / 发动机功率 / 发动机生产企业 on BEV) ---
        if is_bev:
            for col_name in ("B状态油耗(L/100km)", "发动机功率(kW)", "发动机生产企业"):
                v = ws.cell(row=r, column=idx[col_name]).value
                sv = "" if v is None else str(v).strip()
                if sv and not sv.startswith("不适用"):
                    edits.append((
                        r, col_name, v, NA_BEV,
                        "BEV_RESID", "BEV语义占位规范化",
                        f"v4.9.67：BEV 无内燃机/无 B 状态油耗，清除残留值 {v!r}（占位共识或 v4.9.50 PHEV→BEV 遗留）→ {NA_BEV}",
                        True,
                    ))

    # Deduplicate safety check
    seen_rc = set()
    for e in edits:
        rc = (e[0], e[1])
        if rc in seen_rc:
            raise SystemExit(f"[FATAL] 重复编辑目标 {rc}")
        seen_rc.add(rc)

    rows_touched = sorted({e[0] for e in edits})
    by_grp_edits = dict(sorted(Counter(e[4] for e in edits).items()))
    by_grp_rows = {g: len({e[0] for e in edits if e[4] == g}) for g in by_grp_edits}
    by_col = dict(sorted(Counter(e[1] for e in edits).items()))
    print(f"[i] 组n=32 检出键: {len(g32_keys)} | 假车长衍生键: {len(g32_len_derived)}")
    print(f"[i] 计划变更: {len(rows_touched)} 行 / {len(edits)} 格")
    print(f"    按组行数: {by_grp_rows}")
    print(f"    按组格数: {by_grp_edits}")
    print(f"    按列格数: {by_col}")

    report = {
        "version": "v4.9.67",
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "sources": [DOC3_414.name, ENERGY_1102.name, "变更记录(组n=32)"],
        "pre_sha256": wb_sha,
        "rows_touched": len(rows_touched),
        "total_edits": len(edits),
        "by_group_rows": by_grp_rows,
        "by_group_edits": by_grp_edits,
        "by_column": by_col,
        "edits": [
            {
                "row": r,
                "batch": ws.cell(row=r, column=idx["批次"]).value,
                "model": ws.cell(row=r, column=idx["产品型号"]).value,
                "col": col_name,
                "old": old_v,
                "new": new_v,
                "group": grp,
                "reason": reason,
            }
            for (r, col_name, old_v, new_v, grp, _, reason, _) in edits
        ],
    }

    if not args.apply:
        OUT_REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[i] --check 通过（未写入），明细落盘 → {OUT_REPORT.name}")
        return

    # 1. Pre-write backup
    ARCHIVE.mkdir(parents=True, exist_ok=True)
    bak = ARCHIVE / f"v4.9.67_pre-warns-fix_backup_{datetime.now():%Y%m%d}.xlsx"
    n = 1
    while bak.exists():
        bak = ARCHIVE / f"v4.9.67_pre-warns-fix_backup_{datetime.now():%Y%m%d}_{n}.xlsx"
        n += 1
    shutil.copy2(WB, bak)
    print(f"[+] 备份 → archive/{bak.name} ({bak.stat().st_size:,} B, sha={sha256(bak)[:12]})")

    # 2. Apply edits & append to 变更记录 + 错误纠正台账
    no_fill = PatternFill(fill_type=None)
    wsl = wb[SHEET_LEDGER]
    mx = 0
    for r in range(2, wsl.max_row + 1):
        v = wsl.cell(row=r, column=1).value
        if isinstance(v, (int, float)):
            mx = max(mx, int(v))

    wse = wb[SHEET_ERR] if SHEET_ERR in wb.sheetnames else None
    mx_e = 0
    if wse is not None:
        for r in range(2, wse.max_row + 1):
            v = wse.cell(row=r, column=1).value
            if isinstance(v, (int, float)):
                mx_e = max(mx_e, int(v))

    seq = mx
    seq_e = mx_e
    ledger_rows = []
    err_rows = []
    for (r, col_name, old_v, new_v, grp, chg_type, reason, clear_fill) in edits:
        cell = ws.cell(row=r, column=idx[col_name])
        cell.value = new_v
        if clear_fill:
            cell.fill = no_fill
        b = ws.cell(row=r, column=idx["批次"]).value
        m = ws.cell(row=r, column=idx["产品型号"]).value
        pt = ws.cell(row=r, column=idx["动力类型"]).value
        seq += 1
        ledger_rows.append([
            seq, b, m, pt, col_name, chg_type,
            "(空)" if old_v is None else old_v,
            "(置空)" if new_v is None else new_v,
            reason,
        ])
        if wse is not None and grp != "W4_DOC3":
            seq_e += 1
            err_rows.append([
                seq_e, r, b, m, col_name,
                "(空)" if old_v is None else old_v,
                "(置空)" if new_v is None else new_v,
                grp, reason,
            ])

    rl = wsl.max_row
    for i, lr in enumerate(ledger_rows):
        for j, v in enumerate(lr):
            wsl.cell(row=rl + 1 + i, column=1 + j).value = v

    if wse is not None and err_rows:
        re0 = wse.max_row
        for i, er in enumerate(err_rows):
            for j, v in enumerate(er):
                wse.cell(row=re0 + 1 + i, column=1 + j).value = v

    wb.save(WB)
    new_sha = sha256(WB)
    report["post_sha256"] = new_sha
    report["backup"] = f"archive/{bak.name}"
    report["ledger_added"] = len(ledger_rows)
    report["err_ledger_added"] = len(err_rows)
    OUT_REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    # 3. Post-write cell-level zip diff check against backup
    wb_b = openpyxl.load_workbook(bak, read_only=True, data_only=True)
    wb_a = openpyxl.load_workbook(WB, read_only=True, data_only=True)
    ws_b = wb_b[SHEET_MAIN]
    ws_a = wb_a[SHEET_MAIN]
    expected_map = {(r, idx[col_name]): (old_v, new_v) for (r, col_name, old_v, new_v, _, _, _, _) in edits}
    diffs = []
    for rno, (rb, ra) in enumerate(zip(ws_b.iter_rows(values_only=True), ws_a.iter_rows(values_only=True)), start=1):
        for cno, (vb, va) in enumerate(zip(rb, ra), start=1):
            if not vals_equal(vb, va):
                diffs.append((rno, cno, vb, va))
    wb_b.close()
    wb_a.close()
    unexpected = [d for d in diffs if (d[0], d[1]) not in expected_map]
    print(f"[✓] 写入完成！涉及 {len(rows_touched)} 行 / {len(edits)} 格，变更记录 +{len(ledger_rows)}，错误纠正台账 +{len(err_rows)}，差集 {len(diffs)}（计划外 {len(unexpected)}），新 sha={new_sha}")
    if len(diffs) != len(edits) or unexpected:
        raise SystemExit(f"[FATAL] 差集核验失败！diffs={len(diffs)} expected={len(edits)} unexpected={unexpected[:5]}")


if __name__ == "__main__":
    main()
