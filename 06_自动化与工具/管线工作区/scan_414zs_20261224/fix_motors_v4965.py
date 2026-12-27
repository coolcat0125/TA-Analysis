# -*- coding: utf-8 -*-
"""v4.9.65 电机功率异常专项修补（100% 基于工信部官方能耗库 20261102 唯一型号证据）。

修补四类确证缺陷：
  M1. 电机总功率/扭矩为官方多电机 P1/P2[/P3] 或带单位/标签原串（227 行精确命中唯一 e1102 值，
      如 176/291→467、288/425/425→1138、前:320/后:260320→900、180/90→270、150kW→150 等），
      汇总为纯数值总功率（不含扭矩，杜绝 parse_pt / first_number 将后电机功率误作扭矩或丢弃）。
  M2. 同步拆解 R1 单电机解析原样复制至前电机的 p1/p2 字符串，并纠偏被占位共识/媒体误配污染的
      前/后电机功率（对 PHEV/EREV 严格保守：保护双前电机之和如旅行者 C-DM fp=165=75+90，
      不对称三电机如 SQR6480CHEVT1J2 75/90/175 不猜前后轴分配）。
  M3. 官方能耗库单/三电机与误配专项纠偏（4 行：BYD6460ALBEV1、QCJ7000ANBEV2/3/4）。
  M4. 全表唯一扭矩矛盾行（411|MR7151DCHEV131，银河A7 单电机）清除通用名称共识误灌 rp='100/320'。

机制：SHA-256 守卫 + 写前备份 + 逐格写入《变更记录》与《错误纠正台账》+ 写后差集核验。
用法：
  python -X utf8 fix_motors_v4965.py --check
  python -X utf8 fix_motors_v4965.py --apply --expect-sha <sha256>
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
WS = HERE.parent
ROOT = WS.parents[1]
WB = WS / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
ENERGY_1102 = ROOT / "01_当前数据" / "能耗数据" / "工信部新能源车型能耗数据_20261102.xlsx"
ARCHIVE = WS / "archive"
OUT_REPORT = WS / "audit-output" / "v4965_motor_fix_report.json"

SHEET_MAIN = "NEV公告参数汇总"
SHEET_LEDGER = "变更记录"
SHEET_ERR = "错误纠正台账"
COL_FP = "前电机功率/扭矩"
COL_TP = "电机总功率/扭矩"
COL_RP = "后电机功率/扭矩"

PLACEHOLDER_RP_SET = {"150/310", "100/320", "70/155"}

# Explicit conservative overrides for PHEV/EREV rows where front/rear axle assignment is verified
PHEV_VERIFIED_FR = {
    (396, "MR7151DCHEV112"): (180, 90, "领克10 EM-P 官方 180/90；纠偏 DCD 错配 fp=310/rp=370"),
    (396, "MR7151DCHEV113"): (180, 90, "领克10 EM-P 官方 180/90；补齐 fp 并纠偏 DCD 错配 rp=300"),
    (409, "EQ6530AB5F2PHEV"): (150, 300, "岚图梦想家9 官方 150/300；纠偏 DCD 错配 rp=230"),
    (392, "SKE6520SSHEVA5S"): (165, 200, "问界M9 增程官方 165/200；纠偏 DCD 错配 fp=220"),
    (392, "SKE6520SSHEVA6S"): (165, 200, "问界M9 增程官方 165/200；纠偏 DCD 错配 fp=220"),
    (391, "MR6521DPHEV100"): (123, 230, "领克900 官方 123/230；清除占位共识 rp=100/320"),
    (391, "MR6521DPHEV101"): (160, 230, "领克900 官方 160/230；清除占位共识 rp=100/320"),
    (392, "SQR6500REEVEHY4"): (155, 227, "智界R7 增程官方 155/227；清除占位共识 rp=70/155"),
    (393, "SQR6500REEVEHY3"): (155, 227, "智界R7 增程官方 155/227；清除占位共识 rp=70/155"),
}


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def norm_m(v) -> str:
    return re.sub(r"\s+", "", str(v or "")).upper()


def clean_num(x: float):
    r = round(float(x), 2)
    return int(r) if abs(r - round(r)) < 1e-6 else r


def vals_equal(a, b) -> bool:
    if a is None and b is None:
        return True
    if a is None or b is None:
        return False
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) < 1e-6
    return str(a).strip() == str(b).strip()


def load_unique_e1102():
    wb = openpyxl.load_workbook(ENERGY_1102, read_only=True, data_only=True)
    ws = wb["新能源车型能耗"]
    rows = ws.iter_rows(values_only=True)
    hdr = list(next(rows))
    im = hdr.index("车辆型号")
    ip = hdr.index("驱动电机峰值功率(kW)")
    by_m = {}
    for r in rows:
        m = norm_m(r[im])
        p = str(r[ip]).strip() if r[ip] is not None else ""
        if m and p:
            by_m.setdefault(m, set()).add(p)
    wb.close()
    return {m: next(iter(vs)) for m, vs in by_m.items() if len(vs) == 1}


def parse_ev(ev: str):
    s = re.sub(r"(?:前|后|A|B)\s*[:：]?\s*", "/", ev)
    s = re.sub(r"\s*kW\s*", "", s, flags=re.I)
    return [float(z) for z in re.findall(r"\d+(?:\.\d+)?", s)]


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--expect-sha", default="")
    args = ap.parse_args()
    if not (args.check or args.apply):
        raise SystemExit("请指定 --check 或 --apply")

    wb_sha = sha256(WB)
    print(f"[i] 底表: {WB.name} | sha256={wb_sha}")
    if args.apply:
        if not args.expect_sha:
            raise SystemExit("[FATAL] --apply 必须携带 --expect-sha")
        if wb_sha.lower() != args.expect_sha.strip().lower():
            raise SystemExit(f"[FATAL] sha256 不匹配：实际 {wb_sha} != 期望 {args.expect_sha}")

    e1102 = load_unique_e1102()
    print(f"[i] 工信部能耗库 20261102 唯一型号功率条目: {len(e1102)}")

    wb = openpyxl.load_workbook(WB)
    ws = wb[SHEET_MAIN]
    headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    idx = {h: c for c, h in enumerate(headers, start=1) if h}

    edits = []  # (row, col_name, old_val, new_val, group, reason)

    def plan(r, col_name, new_val, grp, reason):
        old_val = ws.cell(row=r, column=idx[col_name]).value
        if vals_equal(old_val, new_val):
            return
        edits.append((r, col_name, old_val, new_val, grp, reason))

    # Track rows handled by M3/M4 so rules stay disjoint
    m3_models = {
        (403, "BYD6460ALBEV1"),
        (406, "QCJ7000ANBEV2"),
        (409, "QCJ7000ANBEV3"),
        (409, "QCJ7000ANBEV4"),
    }
    m4_models = {
        (411, "MR7151DCHEV131"),
    }

    for r in range(2, ws.max_row + 1):
        b_raw = ws.cell(row=r, column=idx["批次"]).value
        m_raw = ws.cell(row=r, column=idx["产品型号"]).value
        if b_raw is None or not m_raw:
            continue
        b_int = int(str(b_raw).strip()) if str(b_raw).strip().isdigit() else -1
        m = norm_m(m_raw)
        pt = str(ws.cell(row=r, column=idx["动力类型"]).value or "")
        is_bev = ("BEV" in pt) or ("纯电" in pt)
        fp_old = ws.cell(row=r, column=idx[COL_FP]).value
        tp_old = ws.cell(row=r, column=idx[COL_TP]).value
        rp_old = ws.cell(row=r, column=idx[COL_RP]).value
        fp_s = str(fp_old or "").strip()
        tp_s = str(tp_old or "").strip()
        rp_s = str(rp_old or "").strip()
        mm_s = str(ws.cell(row=r, column=idx["电机型号"]).value or "").strip()

        # M3 explicit special cases
        if (b_int, m) == (403, "BYD6460ALBEV1"):
            assert e1102.get(m) == "200", f"unexpected e1102 for {m}: {e1102.get(m)}"
            plan(r, COL_TP, 200, "M3", "工信部能耗库20261102唯一值 200 kW；纠偏 tp='120/126'")
            plan(r, COL_FP, None, "M3", "单电机官方 200 kW（不猜前后轴）；清除 DCD 误配 fp=160")
            plan(r, COL_RP, None, "M3", "单电机官方 200 kW；清除通用名称共识误灌 rp='140'")
            continue
        if (b_int, m) == (406, "QCJ7000ANBEV2"):
            assert e1102.get(m) == "270/310/310", f"unexpected e1102 for {m}: {e1102.get(m)}"
            plan(r, COL_FP, 270, "M3", "腾势Z9 三电机官方 270/310/310（TZ226QYA/TZ226XYB×2）；纠偏共识 fp='370'")
            plan(r, COL_RP, 620, "M3", "腾势Z9 三电机官方后双电机 310+310=620 kW；纠偏 DCD 错配 rp=680")
            continue
        if (b_int, m) in ((409, "QCJ7000ANBEV3"), (409, "QCJ7000ANBEV4")):
            ev = e1102.get(m)
            assert ev in ("320", "370"), f"unexpected e1102 for {m}: {ev}"
            plan(r, COL_FP, None, "M3", f"腾势Z9S 单电机官方 {ev} kW（不猜前后轴）；清除 DCD 误配 fp=500")
            plan(r, COL_RP, None, "M3", f"腾势Z9S 单电机官方 {ev} kW；清除 DCD 误配 rp=680")
            continue

        # M4 sole torque mismatch row
        if (b_int, m) == (411, "MR7151DCHEV131"):
            assert mm_s == "TZ220WY075" and fp_s == "175/262" and tp_s == "175/262" and rp_s == "100/320"
            plan(r, COL_RP, None, "M4", "银河A7 单电机(TZ220WY075, 175/262)；清除通用名称共识误灌 rp='100/320'")
            continue

        # M1 & M2: exact unique e1102 match where tp contains '/', ':', or 'kW'
        if not tp_s or "不适用" in tp_s:
            continue
        if not ("/" in tp_s or ":" in tp_s or "kw" in tp_s.lower()):
            continue
        ev = e1102.get(m)
        if not ev:
            continue
        ev_nums = parse_ev(ev)
        if not ev_nums or any(x <= 0 or x > 1500 for x in ev_nums):
            continue
        tp_clean = re.sub(r"\s*kW\s*", "", tp_s, flags=re.I)
        matched = (
            tp_s == ev
            or tp_clean == ev
            or (len(ev_nums) >= 2 and tp_s in (f"前/后:{ev}", "前:320/后:260320"))
        )
        if not matched:
            continue

        total_kw = clean_num(sum(ev_nums))
        if total_kw > 1500:
            continue

        # M1: total power normalization (always exact sum of official MIIT kW)
        plan(r, COL_TP, total_kw, "M1", f"工信部能耗库20261102驱动电机峰值功率 '{ev}' 汇总为 {total_kw} kW（原 '{tp_s}'）")

        # M2: front/rear split & pollution fix
        if len(ev_nums) == 1:
            continue
        elif len(ev_nums) == 2:
            p1, p2 = clean_num(ev_nums[0]), clean_num(ev_nums[1])
            if (b_int, m) in PHEV_VERIFIED_FR:
                vfp, vrp, vnote = PHEV_VERIFIED_FR[(b_int, m)]
                plan(r, COL_FP, vfp, "M2", vnote)
                plan(r, COL_RP, vrp, "M2", vnote)
            elif fp_s == tp_s:
                # Exact verbatim copy from R1单电机解析 (132 BEV + 14 PHEV)
                plan(r, COL_FP, p1, "M2", f"R1单电机解析误抄 '{tp_s}' 拆分为前电机 {p1} kW（工信部能耗库 '{ev}'）")
                if (not rp_s) or (rp_s in PLACEHOLDER_RP_SET) or (
                    re.fullmatch(r"\d+(?:\.\d+)?", rp_s) and abs(float(rp_s) - p2) > 1.5
                ):
                    plan(r, COL_RP, p2, "M2", f"工信部能耗库 '{ev}' 拆分为后电机 {p2} kW（原 {rp_old!r}）")
            elif is_bev:
                plan(r, COL_FP, p1, "M2", f"BEV 双电机工信部能耗库 '{ev}' 前电机对齐 {p1} kW（原 {fp_old!r}）")
                plan(r, COL_RP, p2, "M2", f"BEV 双电机工信部能耗库 '{ev}' 后电机对齐 {p2} kW（原 {rp_old!r}）")
            else:
                # Conservative PHEV/EREV: do not guess axle split, only clear proven placeholder rp pollution
                if rp_s in PLACEHOLDER_RP_SET:
                    plan(r, COL_RP, None, "M2", f"PHEV 双电机官方 '{ev}'；清除占位共识误灌 rp='{rp_s}'")
        elif len(ev_nums) == 3:
            if (b_int, m) == (374, "GAM7000BEVF0A"):
                plan(r, COL_FP, 320, "M2", "Hyper SSR 官方 '320/320/260' + 原串 '前:320/后:260320' → 前 320 kW")
                plan(r, COL_RP, 580, "M2", "Hyper SSR 官方 '320/320/260' + 原串 '前:320/后:260320' → 后 260+320=580 kW")
            elif abs(ev_nums[1] - ev_nums[2]) < 1e-6:
                p1 = clean_num(ev_nums[0])
                pr = clean_num(ev_nums[1] + ev_nums[2])
                plan(r, COL_FP, p1, "M2", f"对称三电机官方 '{ev}' 前电机对齐 {p1} kW（原 {fp_old!r}）")
                plan(r, COL_RP, pr, "M2", f"对称三电机官方 '{ev}' 后双电机合计 {pr} kW（原 {rp_old!r}）")
            # Asymmetric 3-motor (e.g. 401|SQR6480CHEVT1J2 '75/90/175'): leave fp/rp untouched

    rows_touched = sorted({e[0] for e in edits})
    by_grp = dict(sorted(Counter(e[4] for e in edits).items()))
    by_col = dict(sorted(Counter(e[1] for e in edits).items()))
    print(f"[i] 计划修正: {len(edits)} 格 / {len(rows_touched)} 行 | 分组={by_grp} | 列={by_col}")

    report = {
        "version": "v4.9.65",
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "source": str(ENERGY_1102.name),
        "pre_sha256": wb_sha,
        "total_edits": len(edits),
        "rows_touched": len(rows_touched),
        "by_group": by_grp,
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
            for (r, col_name, old_v, new_v, grp, reason) in edits
        ],
    }

    if not args.apply:
        OUT_REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[i] --check 通过（未写入），明细落盘 → {OUT_REPORT.name}")
        return

    # 1. Pre-write backup
    ARCHIVE.mkdir(parents=True, exist_ok=True)
    bak = ARCHIVE / f"v4.9.65_pre-motor-fix_backup_{datetime.now():%Y%m%d}.xlsx"
    n = 1
    while bak.exists():
        bak = ARCHIVE / f"v4.9.65_pre-motor-fix_backup_{datetime.now():%Y%m%d}_{n}.xlsx"
        n += 1
    shutil.copy2(WB, bak)
    print(f"[+] 备份 → archive/{bak.name} ({bak.stat().st_size:,} B, sha={sha256(bak)[:12]})")

    # 2. Apply edits & append to 变更记录 + 错误纠正台账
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
    for (r, col_name, old_v, new_v, grp, reason) in edits:
        ws.cell(row=r, column=idx[col_name]).value = new_v
        b = ws.cell(row=r, column=idx["批次"]).value
        m = ws.cell(row=r, column=idx["产品型号"]).value
        pt = ws.cell(row=r, column=idx["动力类型"]).value
        seq += 1
        ledger_rows.append([
            seq, b, m, pt, col_name, f"电机功率官方能耗库核实修正({grp})",
            "(空)" if old_v is None else old_v,
            "(置空)" if new_v is None else new_v,
            f"v4.9.65：{reason}",
        ])
        if wse is not None:
            seq_e += 1
            err_rows.append([
                seq_e, r, b, m, col_name,
                "(空)" if old_v is None else old_v,
                "(置空)" if new_v is None else new_v,
                grp, f"v4.9.65：{reason}",
            ])

    rl = wsl.max_row
    for i, lr in enumerate(ledger_rows):
        for j, v in enumerate(lr):
            wsl.cell(row=rl + 1 + i, column=1 + j).value = v

    if wse is not None:
        re0 = wse.max_row
        for i, er in enumerate(err_rows):
            for j, v in enumerate(er):
                wse.cell(row=re0 + 1 + i, column=1 + j).value = v

    wb.save(WB)
    new_sha = sha256(WB)
    report["post_sha256"] = new_sha
    report["backup"] = f"archive/{bak.name}"
    report["ledger_added"] = len(ledger_rows)
    OUT_REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    # 3. Post-write cell-level diff check against backup (zip row order!)
    wb_b = openpyxl.load_workbook(bak, read_only=True, data_only=True)
    wb_a = openpyxl.load_workbook(WB, read_only=True, data_only=True)
    ws_b = wb_b[SHEET_MAIN]
    ws_a = wb_a[SHEET_MAIN]
    expected_map = {(r, idx[col_name]): (old_v, new_v) for (r, col_name, old_v, new_v, _, _) in edits}
    diffs = []
    for rno, (rb, ra) in enumerate(zip(ws_b.iter_rows(values_only=True), ws_a.iter_rows(values_only=True)), start=1):
        for cno, (vb, va) in enumerate(zip(rb, ra), start=1):
            if not vals_equal(vb, va):
                diffs.append((rno, cno, vb, va))
    wb_b.close()
    wb_a.close()
    unexpected = [d for d in diffs if (d[0], d[1]) not in expected_map]
    print(f"[✓] 写入完成！修正 {len(edits)} 格（{len(rows_touched)} 行），变更记录 +{len(ledger_rows)}，差集 {len(diffs)}（计划外 {len(unexpected)}），新 sha={new_sha}")
    if len(diffs) != len(edits) or unexpected:
        raise SystemExit(f"[FATAL] 差集核验失败！diffs={len(diffs)} expected={len(edits)} unexpected={unexpected[:5]}")


if __name__ == "__main__":
    main()
