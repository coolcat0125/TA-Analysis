# -*- coding: utf-8 -*-
"""v4.9.66 R3：历史占位/跨车系/自倍增共识 rp 与媒体单电机重复 rp 专项清理（零猜测取证）。

四类 100% 取证污染（严格叠加三重多电机排除守卫：e1102 含 / 或 :、电机型号含多电机分隔符、
对账前 附件1原值 tp > fp + 5）：
  G1. 占位键通用名称共识（组n=416 / 组n=82，'纯电动轿车' 等泄漏键值误灌 '150/310'）→ 清空 rp，
      若 tp 曾被 '对账修正' 倍增则还原为《变更记录》原始 附件1原值。
  G2. 车型大类共识（共识补全 (企业,车型名称,动力类型) 跨 ≥2 个真实通用名称）→ 同 G1。
  G3. 同车系共识自倍增（e1102 唯一单电机 ep，fp≈ep≈orig_tp 且 |rp-fp|<=10）→ 同 G1。
  G4. 媒体参数单电机重复填 rp（e1102 唯一单电机 ep，fp≈ep 且 tp≈ep）→ 仅清空 rp，不动 fp/tp。

机制：SHA-256 守卫 + 写前备份 + 逐格写入《变更记录》与《错误纠正台账》+ 写后行序 zip 差集核验。
用法：
  python -X utf8 fix_rp_v4966.py --check
  python -X utf8 fix_rp_v4966.py --apply --expect-sha <sha256>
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
ARCHIVE = WS / "archive"
OUT_REPORT = WS / "audit-output" / "v4966_rp_clean_report.json"

SHEET_MAIN = "NEV公告参数汇总"
SHEET_LEDGER = "变更记录"
SHEET_ERR = "错误纠正台账"
COL_FP = "前电机功率/扭矩"
COL_TP = "电机总功率/扭矩"
COL_RP = "后电机功率/扭矩"
PLACEHOLDER_RE = re.compile(r"(纯电动|插电|混合动力|增程|多用途|运动型|越野|换电|轿车|乘用车)")
MULTI_MM_SEPS = ("/", "、", ",", "，", ";", "；", "+")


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


def parse_p(v):
    if v is None:
        return None
    s = str(v).strip()
    if not s or "不适用" in s:
        return None
    p0 = re.sub(r"\s*kW\s*$", "", s.split("/")[0].strip(), flags=re.I)
    try:
        return float(p0)
    except (ValueError, TypeError):
        return None


def vals_equal(a, b) -> bool:
    if a is None and b is None:
        return True
    if a is None or b is None:
        return False
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) < 1e-6
    return str(a).strip() == str(b).strip()


def load_e1102_map():
    wb = openpyxl.load_workbook(ENERGY_1102, read_only=True, data_only=True)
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
    return by_m


def e1102_unique_single(by_m, m: str):
    evs = by_m.get(m, set())
    if len(evs) != 1:
        return None
    s = next(iter(evs))
    if "/" in s or ":" in s:
        return None
    s2 = re.sub(r"\s*kW\s*$", "", s.strip(), flags=re.I)
    try:
        return float(s2)
    except ValueError:
        return None


def restore_value(orig_tp_str: str):
    s = str(orig_tp_str or "").strip()
    if not s or "不适用" in s:
        return None
    if "/" in s:
        p0 = parse_p(s)
        if p0 is None or not (5.0 <= p0 <= 2500.0):
            return None
        return s
    p0 = parse_p(s)
    if p0 is None or not (5.0 <= p0 <= 2500.0):
        return None
    return clean_num(p0)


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

    by_m = load_e1102_map()
    wb = openpyxl.load_workbook(WB)
    ws = wb[SHEET_MAIN]
    hdr = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    idx = {h: i + 1 for i, h in enumerate(hdr)}

    main_rows = {}
    for r in range(2, ws.max_row + 1):
        b = str(ws.cell(row=r, column=idx["批次"]).value or "").strip()
        m = norm_m(ws.cell(row=r, column=idx["产品型号"]).value)
        main_rows[(b, m)] = r

    cl = wb[SHEET_LEDGER]
    rp_hist = defaultdict(list)
    tp_hist = defaultdict(list)
    for r in cl.iter_rows(min_row=2, values_only=True):
        if len(r) < 9:
            continue
        fld = str(r[4] or "").strip()
        k = (str(r[1] or "").strip(), norm_m(r[2]))
        if fld == COL_RP:
            rp_hist[k].append((r[0], str(r[5] or ""), str(r[6] or ""), str(r[7] or ""), str(r[8] or "")))
        elif fld == COL_TP:
            tp_hist[k].append((r[0], str(r[5] or ""), str(r[6] or ""), str(r[7] or ""), str(r[8] or "")))

    def has_multi_signal(k, row_no: int, th):
        evs = by_m.get(k[1], set())
        if any("/" in s or ":" in s for s in evs):
            return "e1102_multi"
        mm = str(ws.cell(row=row_no, column=idx["电机型号"]).value or "").strip()
        if any(sep in mm for sep in MULTI_MM_SEPS):
            return "mm_multi"
        fp_n = parse_p(ws.cell(row=row_no, column=idx[COL_FP]).value)
        if th and th[-1][1] == "数据清洗更正" and "对账修正" in th[-1][4]:
            orig_tp_n = parse_p(th[-1][2])
            if orig_tp_n is not None and fp_n is not None and orig_tp_n > fp_n + 5.0:
                return "orig_tp_gt_fp"
        return None

    # Build (企业名称, src) -> distinct non-placeholder generic names for G2
    class_groups = defaultdict(set)
    for k, evs in rp_hist.items():
        row_no = main_rows.get(k)
        if not row_no:
            continue
        rp_val = ws.cell(row=row_no, column=idx[COL_RP]).value
        if rp_val is None or not str(rp_val).strip() or "不适用" in str(rp_val):
            continue
        if evs[-1][1] == "共识补全":
            gn = str(ws.cell(row=row_no, column=idx["通用名称"]).value or "").strip()
            ent = str(ws.cell(row=row_no, column=idx["企业名称"]).value or "").strip()
            if gn and not PLACEHOLDER_RE.search(gn):
                class_groups[(ent, evs[-1][4])].add(gn)

    edits = []  # (row_no, col_name, old_val, new_val, group, reason, clear_fill)
    skipped_multi = Counter()
    invalid_restore = []

    for k, evs in sorted(rp_hist.items(), key=lambda x: main_rows.get(x[0], 0)):
        row_no = main_rows.get(k)
        if not row_no:
            continue
        rp_val = ws.cell(row=row_no, column=idx[COL_RP]).value
        if rp_val is None or not str(rp_val).strip() or "不适用" in str(rp_val):
            continue
        last = evs[-1]
        chg, src = last[1], last[4]
        th = tp_hist.get(k, [])
        sig = has_multi_signal(k, row_no, th)
        if sig:
            skipped_multi[sig] += 1
            continue

        fp_val = ws.cell(row=row_no, column=idx[COL_FP]).value
        tp_val = ws.cell(row=row_no, column=idx[COL_TP]).value
        fp_n, rp_n, tp_n = parse_p(fp_val), parse_p(rp_val), parse_p(tp_val)
        ep = e1102_unique_single(by_m, k[1])
        was_rec = bool(th and th[-1][1] == "数据清洗更正" and "对账修正" in th[-1][4])
        orig_tp_str = th[-1][2] if was_rec else None
        orig_tp_n = parse_p(orig_tp_str) if was_rec else tp_n
        ent = str(ws.cell(row=row_no, column=idx["企业名称"]).value or "").strip()

        grp = None
        rp_reason = None
        do_restore_tp = False

        if chg == "通用名称共识" and ("组n=416" in src or "组n=82" in src):
            grp = "G1"
            rp_reason = f"占位键通用名称共识({src[:28]})误灌 rp={rp_val!r}，无多电机证据 → 置空"
            do_restore_tp = was_rec
        elif chg == "共识补全" and len(class_groups[(ent, src)]) >= 2:
            grp = "G2"
            rp_reason = f"跨车系车型大类共识({len(class_groups[(ent, src)])}车系)误灌 rp={rp_val!r}，无多电机证据 → 置空"
            do_restore_tp = was_rec
        elif chg in ("通用名称共识", "共识补全"):
            if (
                ep is not None
                and fp_n is not None
                and orig_tp_n is not None
                and abs(fp_n - ep) <= 1.0
                and abs(orig_tp_n - fp_n) <= 1.0
                and rp_n is not None
                and abs(rp_n - fp_n) <= 10.0
            ):
                grp = "G3"
                rp_reason = f"e1102 唯一单电机 {clean_num(ep)}kW=fp=orig_tp，同车系共识自倍增 rp={rp_val!r} → 置空"
                do_restore_tp = was_rec
        elif chg == "媒体参数补全":
            if (
                ep is not None
                and fp_n is not None
                and tp_n is not None
                and abs(fp_n - ep) <= 1.0
                and abs(tp_n - ep) <= 1.0
            ):
                grp = "G4"
                rp_reason = f"e1102 唯一单电机 {clean_num(ep)}kW=fp=tp，媒体参数重复填 rp={rp_val!r} → 置空"
                do_restore_tp = False

        if grp is None:
            continue

        edits.append((row_no, COL_RP, rp_val, None, grp, rp_reason, True))

        if do_restore_tp:
            rv = restore_value(orig_tp_str)
            if rv is None:
                invalid_restore.append((row_no, k, orig_tp_str, tp_val))
            elif not vals_equal(tp_val, rv):
                edits.append((
                    row_no,
                    COL_TP,
                    tp_val,
                    rv,
                    grp,
                    f"随 {grp} 清除伪 rp 还原对账修正前原值 {orig_tp_str!r}（现值 {tp_val!r}）",
                    False,
                ))

    rows_touched = sorted({e[0] for e in edits})
    by_grp_rows = dict(sorted(Counter(e[4] for e in edits if e[1] == COL_RP).items()))
    by_grp_edits = dict(sorted(Counter(e[4] for e in edits).items()))
    by_col = dict(sorted(Counter(e[1] for e in edits).items()))
    print(f"[i] 多电机守卫跳过: {dict(skipped_multi)}")
    print(f"[i] 计划清理: {len(rows_touched)} 行 / {len(edits)} 格 | rp行={by_grp_rows} | 格={by_grp_edits} | 列={by_col}")
    print(f"[i] 无效 orig_tp 还原项: {len(invalid_restore)}")
    if invalid_restore:
        for x in invalid_restore[:10]:
            print("  INVALID:", x)
        raise SystemExit("[FATAL] 存在无效 orig_tp 还原项，请人工复核！")

    report = {
        "version": "v4.9.66",
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "source": f"{ENERGY_1102.name} + 变更记录",
        "pre_sha256": wb_sha,
        "rows_touched": len(rows_touched),
        "total_edits": len(edits),
        "by_group_rows": by_grp_rows,
        "by_group_edits": by_grp_edits,
        "by_column": by_col,
        "skipped_multi": dict(skipped_multi),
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
            for (r, col_name, old_v, new_v, grp, reason, _) in edits
        ],
    }

    if not args.apply:
        OUT_REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[i] --check 通过（未写入），明细落盘 → {OUT_REPORT.name}")
        return

    # 1. Pre-write backup
    ARCHIVE.mkdir(parents=True, exist_ok=True)
    bak = ARCHIVE / f"v4.9.66_pre-rp-clean_backup_{datetime.now():%Y%m%d}.xlsx"
    n = 1
    while bak.exists():
        bak = ARCHIVE / f"v4.9.66_pre-rp-clean_backup_{datetime.now():%Y%m%d}_{n}.xlsx"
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
    for (r, col_name, old_v, new_v, grp, reason, clear_fill) in edits:
        cell = ws.cell(row=r, column=idx[col_name])
        cell.value = new_v
        if clear_fill:
            cell.fill = no_fill
        b = ws.cell(row=r, column=idx["批次"]).value
        m = ws.cell(row=r, column=idx["产品型号"]).value
        pt = ws.cell(row=r, column=idx["动力类型"]).value
        seq += 1
        ledger_rows.append([
            seq, b, m, pt, col_name, f"伪后电机共识/媒体重复清理({grp})",
            "(空)" if old_v is None else old_v,
            "(置空)" if new_v is None else new_v,
            f"v4.9.66：{reason}",
        ])
        if wse is not None:
            seq_e += 1
            err_rows.append([
                seq_e, r, b, m, col_name,
                "(空)" if old_v is None else old_v,
                "(置空)" if new_v is None else new_v,
                grp, f"v4.9.66：{reason}",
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
    expected_map = {(r, idx[col_name]): (old_v, new_v) for (r, col_name, old_v, new_v, _, _, _) in edits}
    diffs = []
    for rno, (rb, ra) in enumerate(zip(ws_b.iter_rows(values_only=True), ws_a.iter_rows(values_only=True)), start=1):
        for cno, (vb, va) in enumerate(zip(rb, ra), start=1):
            if not vals_equal(vb, va):
                diffs.append((rno, cno, vb, va))
    wb_b.close()
    wb_a.close()
    unexpected = [d for d in diffs if (d[0], d[1]) not in expected_map]
    print(f"[✓] 写入完成！清理 {len(rows_touched)} 行 / {len(edits)} 格，变更记录 +{len(ledger_rows)}，差集 {len(diffs)}（计划外 {len(unexpected)}），新 sha={new_sha}")
    if len(diffs) != len(edits) or unexpected:
        raise SystemExit(f"[FATAL] 差集核验失败！diffs={len(diffs)} expected={len(edits)} unexpected={unexpected[:5]}")


if __name__ == "__main__":
    main()
