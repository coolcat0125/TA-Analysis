# -*- coding: utf-8 -*-
"""sync_yhgscx_energy.py — 工信部《中国汽车能源消耗量查询系统》权威能耗同步工具（可复跑）

权威源：https://yhgscx.miit.gov.cn/fuel-consumption-web/mainPage
后端接口：POST https://yhgscx.miit.gov.cn/fuel-consumption-center/fuel-consumption-center/fcSearchCtr/queryNewList

用法：
  python -X utf8 sync_yhgscx_energy.py --pull [--build]
  python -X utf8 sync_yhgscx_energy.py --build
  python -X utf8 sync_yhgscx_energy.py --check
  python -X utf8 sync_yhgscx_energy.py --apply --expect-sha <sha256>
"""
import argparse
import glob
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl import Workbook

HERE = Path(__file__).resolve().parent
WS = HERE.parent
ROOT = WS.parents[1]
WB = WS / "NEV公告参数汇总表_合并版（341~412批）.xlsx"
ENERGY_DIR = ROOT / "01_当前数据" / "能耗数据"
OLD_ENERGY = ENERGY_DIR / "工信部新能源车型能耗数据_20261102.xlsx"
ARCHIVE = WS / "archive"
OUT_REPORT = WS / "audit-output" / "v4968_yhgscx_sync_report.json"

SNAPSHOT_DATE = "20261227"
PAGES_DIR = ROOT / "03_核查信息" / f"_yh_pages_{SNAPSHOT_DATE}"
OUT_ENERGY = ENERGY_DIR / f"工信部新能源车型能耗数据_{SNAPSHOT_DATE}.xlsx"

UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36"
BASE = "https://yhgscx.miit.gov.cn/fuel-consumption-center/fuel-consumption-center/fcSearchCtr"
SEARCH = {
    "oversrasName": "", "reportType": "", "vehicleType": "", "vehicleBrand": "",
    "displacement": "", "driveType": "", "usualName": "", "runingRange": "",
    "vehicleProduce": "", "vehicleNumber": "", "fuelType": "",
    "publicTimeStart": "", "publicTimeEnd": "",
}

VT = {"1": "乘用车（M1类）", "2": "轻型客车（M2类）", "3": "轻型货车（N1类）"}
TT = {"1": "手动", "2": "自动", "3": "无极变速", "4": "双离合", "5": "MT", "6": "AT",
      "7": "AMT", "8": "CVT", "9": "DCT", "10": "其它", "11": "中央减速器"}
RT = {"1": "新增", "2": "变更", "3": "更正"}
TBS = {"1": "NEDC", "2": "WLTC", "5": "CLTC"}

COLS1 = ["公告号", "备案号", "生产企业", "通用名称", "车辆型号", "车辆种类", "排量(ml)",
         "驱动电机峰值功率(kW)", "变速器类型", "续驶里程(km)", "电能消耗量(kW.h/100km)",
         "油电综合折算燃料消耗量(L/100km)", "启用日期"]
COLS2 = ["公告号", "备案号", "车辆型号", "产品名称", "综合燃料消耗量(L/100km)",
         "亏电状态油耗(L/100km)", "整备质量(kg)", "最大设计总质量(kg)", "最大净功率(kW)",
         "CO2排放(g/km)", "测试标准编码", "测试标准", "报告类型", "数据来源",
         "公告日期", "启用日期", "备案日期"]

SHEET_MAIN = "NEV公告参数汇总"
SHEET_LEDGER = "变更记录"
SHEET_ERR = "错误纠正台账"


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def s(v) -> str:
    return "" if v is None else str(v).strip()


def norm_m(v) -> str:
    return re.sub(r"\s+", "", s(v)).upper()


def num(v):
    if v is None:
        return None
    st = s(v)
    if not st or "不适用" in st or st in ("-", "—", "/", "None", "nan"):
        return None
    if "/" in st:
        st = st.split("/")[0].strip()
    m = re.match(r"^[-+]?\d+(?:\.\d+)?", st)
    if not m:
        return None
    try:
        return float(m.group(0))
    except (ValueError, TypeError):
        return None


def clean_num(x: float):
    r = round(float(x), 2)
    return int(r) if abs(r - round(r)) < 1e-6 else r


def ibatch(r):
    try:
        return int(str(r.get("announcementBatch")).strip())
    except Exception:
        return 0


def vals_equal(a, b) -> bool:
    if a is None and b is None:
        return True
    if a is None or b is None:
        return False
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) < 1e-6
    return str(a).strip() == str(b).strip()


def post_api(ep: str, payload: dict, timeout: int = 90):
    p = subprocess.run(
        [shutil.which("curl") or "curl.exe", "-s", "--http1.1", "--max-time", str(timeout), "-A", UA,
         "-H", "Content-Type: application/json;charset=UTF-8",
         "-H", "Referer: https://yhgscx.miit.gov.cn/fuel-consumption-web/mainPage",
         "-H", "Origin: https://yhgscx.miit.gov.cn",
         "-X", "POST", "--data-binary", "@-", f"{BASE}/{ep}"],
        input=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        capture_output=True,
    )
    txt = p.stdout.decode("utf-8", "replace")
    try:
        return json.loads(txt)
    except Exception:
        return {"_raw": txt[:200], "_rc": p.returncode}


def do_pull(page_size: int = 500):
    PAGES_DIR.mkdir(parents=True, exist_ok=True)
    first = post_api("queryNewList", dict(SEARCH, currentPage=1, pageSize=page_size))
    info = first.get("info") or {}
    total = info.get("totalSize")
    pages = info.get("pages")
    if not total or not pages:
        raise SystemExit(f"[FATAL] yhgscx 首请求失败: {json.dumps(first, ensure_ascii=False)[:300]}")
    print(f"[pull] totalSize={total} pages={pages} pageSize={info.get('pageSize')} -> {PAGES_DIR}")

    t0 = time.time()
    got = 0
    for pg in range(1, pages + 1):
        fp = PAGES_DIR / f"q{pg:05d}.json"
        if fp.exists() and fp.stat().st_size > 100:
            got += 1
            continue
        for attempt in range(5):
            d = post_api("queryNewList", dict(SEARCH, currentPage=pg, pageSize=page_size))
            lst = (d.get("info") or {}).get("list")
            if lst is not None:
                fp.write_text(json.dumps(lst, ensure_ascii=False), encoding="utf-8")
                got += 1
                break
            time.sleep(1.5 * (attempt + 1))
        else:
            raise SystemExit(f"[FATAL] 第 {pg} 页重试 5 次失败（已中断，可续跑）")
        if pg % 20 == 0 or pg == pages:
            print(f"  进度 {pg}/{pages}  已存 {got} 页  用时 {time.time()-t0:.0f}s", flush=True)
        time.sleep(0.15)

    total_read = sum(len(json.loads(fp.read_text(encoding="utf-8"))) for fp in sorted(PAGES_DIR.glob("q*.json")))
    print(f"[pull] 完成: {got}/{pages} 页, 记录总数 {total_read} vs 声明 totalSize {total}")
    if total_read != total:
        raise SystemExit(f"[FATAL] 记录数不一致: got={total_read} expected={total}")


def load_pages():
    files = sorted(PAGES_DIR.glob("q*.json"))
    if not files:
        raise SystemExit(f"[FATAL] 未找到分页缓存：{PAGES_DIR}（请先 --pull）")
    recs = []
    for f in files:
        recs.extend(json.loads(f.read_text(encoding="utf-8")))
    return recs, files


def do_build():
    recs, files = load_pages()
    live = [r for r in recs if not r.get("abandonTime") and str(r.get("reportStatus")) != "3"]
    prio = {"3": 0, "2": 1, "1": 2}
    best = {}
    for r in live:
        k = norm_m(r.get("vehicleModel"))
        if not k:
            continue
        sig = (ibatch(r), -prio.get(s(r.get("reportType")), 9),
               s(r.get("enableDate")), s(r.get("recordNumber")))
        cur = best.get(k)
        if cur is None or sig > cur[0]:
            best[k] = (sig, r)
    picked = sorted((v[1] for v in best.values()), key=lambda r: (ibatch(r), s(r.get("recordNumber"))))

    old_n, old_models = 0, set()
    if OLD_ENERGY.exists():
        owb = openpyxl.load_workbook(OLD_ENERGY, read_only=True, data_only=True)
        ows = owb["按型号最新"]
        oh = [c.value for c in next(ows.iter_rows(min_row=1, max_row=1))]
        im = oh.index("车辆型号")
        for r in ows.iter_rows(min_row=2, values_only=True):
            old_n += 1
            old_models.add(norm_m(r[im]))
        owb.close()
    new_models = {norm_m(r.get("vehicleModel")) for r in picked}
    dates = sorted(s(r.get("enableDate"))[:10] for r in live if s(r.get("enableDate")))

    def row12(r):
        return [
            ibatch(r), s(r.get("recordNumber")),
            s(r.get("enterpriseName")), s(r.get("usualName")), s(r.get("vehicleModel")),
            VT.get(s(r.get("vehicleType")), ""), num(r.get("displacement")),
            s(r.get("driveMotorPeakPower")), TT.get(s(r.get("transmissionType")), ""),
            num(r.get("drivingRange") if str(r.get("energyType")) == "8" else r.get("electricDrivingRange")),
            num(r.get("electricEnergyConsumption")),
            num(r.get("oilElectricFuelConsumption")), s(r.get("enableDate")),
        ]

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "新能源车型能耗"
    ws1.append(COLS1)
    for r in sorted(live, key=lambda r: (ibatch(r), s(r.get("recordNumber")))):
        ws1.append(row12(r))

    ws0 = wb.create_sheet("按型号最新")
    ws0.append(COLS1)
    for r in picked:
        ws0.append(row12(r))

    ws2 = wb.create_sheet("扩展字段")
    ws2.append(COLS2)
    for r in picked:
        ws2.append([
            ibatch(r), s(r.get("recordNumber")), s(r.get("vehicleModel")),
            s(r.get("productName")), num(r.get("synthesisFuelConsumption")),
            num(r.get("lackPowerFuelConsumption")), num(r.get("completeVehicleQuality")),
            num(r.get("maximumTotalDesignMass")), num(r.get("maximumNetPower")),
            num(r.get("co2Emission")), s(r.get("testBasisStandard")),
            TBS.get(s(r.get("testBasisStandard")), ""), RT.get(s(r.get("reportType")), ""),
            s(r.get("dataSource")), s(r.get("issueDate")), s(r.get("enableDate")),
            s(r.get("createTime"))[:10],
        ])

    ws3 = wb.create_sheet("采集与口径")
    meta = [
        ("数据源", "工信部 汽车燃料消耗量/新能源车型能耗 公示查询（https://yhgscx.miit.gov.cn/fuel-consumption-web/mainPage）"),
        ("接口", "POST /fuel-consumption-center/fuel-consumption-center/fcSearchCtr/queryNewList"),
        ("采集时间", datetime.now().astimezone().strftime("%Y-%m-%d %H:%M:%S %Z")),
        ("分页", f"pageSize=500，共 {len(files)} 页"),
        ("原始记录", len(recs)),
        ("有效记录", len(live)),
        ("剔除作废", len(recs) - len(live)),
        ("启用日期范围", f"{dates[0]} .. {dates[-1]}" if dates else ""),
        ("型号去重规则", "同 vehicleModel 取（公告号大→报告类型 更正>变更>新增→启用日期新→备案号大）"),
        ("成品行数", len(picked)),
        ("与 20261102 差异", f"旧 {old_n} 型号；新 {len(picked)} 型号；新增 {len(new_models - old_models)}，旧有新无 {len(old_models - new_models)}"),
        ("编码字典", json.dumps({"vehicleType": VT, "transmissionType": TT,
                               "reportType": RT, "testBasisStandard": TBS}, ensure_ascii=False)),
        ("口径声明", "2026-12-27 用户指定：后续所有能耗指标一律以 yhgscx.miit.gov.cn 最新数据为准。"),
    ]
    for k, v in meta:
        ws3.append([k, v])

    OUT_ENERGY.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_ENERGY)
    print(
        f"[build] 已生成 {OUT_ENERGY.name} ({OUT_ENERGY.stat().st_size:,} B) | "
        f"raw={len(recs)} live={len(live)} unique={len(picked)} "
        f"added_vs_1102={len(new_models - old_models)} removed={len(old_models - new_models)} "
        f"dates={dates[0] if dates else ''}..{dates[-1] if dates else ''}"
    )


def pick_unique_num(cands, attr: str, prefer_batch: int, bounds):
    lo, hi = bounds
    valid = []
    for c in cands:
        v = num(c.get(attr))
        if v is not None and lo <= v <= hi:
            valid.append((v, c))
    if not valid:
        return None, None, False
    same = [(v, c) for v, c in valid if ibatch(c) == prefer_batch]
    use = same if same else valid
    # Prefer latest reportType revision within same batch if all values agree or check distinct rounded values
    distinct = {round(v, 3) for v, _ in use}
    if len(distinct) == 1:
        # pick newest record for citation
        prio = {"3": 0, "2": 1, "1": 2}
        best = max(use, key=lambda x: (ibatch(x[1]), -prio.get(s(x[1].get("reportType")), 9), s(x[1].get("enableDate")), s(x[1].get("recordNumber"))))
        return clean_num(best[0]), best[1], True
    return None, None, False


def pick_unique_cycle(cands, prefer_batch: int):
    valid = []
    for c in cands:
        code = s(c.get("testBasisStandard"))
        cy = TBS.get(code)
        if cy:
            valid.append((cy, c))
    if not valid:
        return None, None, False
    same = [(cy, c) for cy, c in valid if ibatch(c) == prefer_batch]
    use = same if same else valid
    distinct = {cy for cy, _ in use}
    if len(distinct) == 1:
        prio = {"3": 0, "2": 1, "1": 2}
        best = max(use, key=lambda x: (ibatch(x[1]), -prio.get(s(x[1].get("reportType")), 9), s(x[1].get("enableDate")), s(x[1].get("recordNumber"))))
        return best[0], best[1], True
    return None, None, False


def do_sync(apply: bool, expect_sha: str):
    wb_sha = sha256(WB)
    print(f"[i] 当前工作簿 SHA-256: {wb_sha}")
    if apply:
        if not expect_sha:
            raise SystemExit("[FATAL] --apply 必须指定 --expect-sha")
        if wb_sha.lower() != expect_sha.lower():
            raise SystemExit(f"[FATAL] SHA 不匹配！期望 {expect_sha}，实际 {wb_sha}")

    recs, _ = load_pages()
    live = [r for r in recs if not r.get("abandonTime") and str(r.get("reportStatus")) != "3"]
    by_m = defaultdict(list)
    for r in live:
        k = norm_m(r.get("vehicleModel"))
        if k:
            by_m[k].append(r)
    print(f"[i] yhgscx 有效记录 {len(live)} 条 / 型号 {len(by_m)} 个")

    wb = openpyxl.load_workbook(WB)
    ws = wb[SHEET_MAIN]
    hdr = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    idx = {h: i + 1 for i, h in enumerate(hdr)}

    edits = []  # (row_no, col_name, old_val, new_val, group, reason)
    skipped = Counter()
    cycle_mismatches = []

    def add_edit(r, col_name, old_v, new_v, grp, reason):
        if vals_equal(old_v, new_v):
            return
        edits.append((r, col_name, old_v, new_v, grp, reason))

    for r in range(2, ws.max_row + 1):
        model = norm_m(ws.cell(row=r, column=idx["产品型号"]).value)
        if not model:
            skipped["missing_model"] += 1
            continue
        cands = by_m.get(model)
        if not cands:
            skipped["no_yhgscx_record"] += 1
            continue
        b_raw = ws.cell(row=r, column=idx["批次"]).value
        try:
            batch = int(str(b_raw).strip())
        except Exception:
            batch = 0

        pt = s(ws.cell(row=r, column=idx["动力类型"]).value)
        is_bev = ("BEV" in pt.upper() or "纯电" in pt)
        is_phev = (not is_bev) and any(k in pt.upper() or k in pt for k in ("PHEV", "EREV", "插电", "增程", "混合动力"))

        cur_cycle = s(ws.cell(row=r, column=idx["测试循环"]).value)
        cur_cycle_eff = "" if cur_cycle in ("", "未区分", "未知", "无", "/") else cur_cycle
        off_cycle, cy_rec, cy_uniq = pick_unique_cycle(cands, batch)
        ev_recs = set()

        # 1. 测试循环 (fill if empty or '未区分' placeholder)
        if not cur_cycle_eff and cy_uniq and off_cycle:
            add_edit(r, "测试循环", ws.cell(row=r, column=idx["测试循环"]).value, off_cycle,
                     "CYCLE_FILL", f"yhgscx 备案号 {s(cy_rec.get('recordNumber'))} testBasisStandard={off_cycle}")
            ev_recs.add(s(cy_rec.get("recordNumber")))
            eff_cycle = off_cycle
        else:
            eff_cycle = cur_cycle_eff or (off_cycle if cy_uniq else "")

        cycle_compat = (not cur_cycle_eff) or (not (cy_uniq and off_cycle)) or (cur_cycle_eff == off_cycle)

        # 2. 百公里电耗(kWh/100km)
        ec_val, ec_rec, ec_uniq = pick_unique_num(cands, "electricEnergyConsumption", batch, (3.0, 40.0))
        if ec_uniq and ec_val is not None:
            old_ec = ws.cell(row=r, column=idx["百公里电耗(kWh/100km)"]).value
            old_ec_n = num(old_ec)
            if old_ec_n is None:
                add_edit(r, "百公里电耗(kWh/100km)", old_ec, ec_val, "EC_FILL",
                         f"yhgscx 备案号 {s(ec_rec.get('recordNumber'))} 补空电耗={ec_val}")
            elif not cycle_compat:
                skipped["ec_cycle_mismatch"] += 1
                cycle_mismatches.append((r, batch, model, "百公里电耗", old_ec_n, ec_val, cur_cycle, off_cycle))
            elif abs(old_ec_n - ec_val) > max(0.05, abs(ec_val) * 0.005):
                add_edit(r, "百公里电耗(kWh/100km)", old_ec, ec_val, "EC_SYNC",
                         f"yhgscx 备案号 {s(ec_rec.get('recordNumber'))} 官方电耗对齐 {old_ec_n}→{ec_val}")

        # 3. B状态油耗(L/100km) — PHEV/EREV ONLY
        if is_phev:
            bf_val, bf_rec, bf_uniq = pick_unique_num(cands, "lackPowerFuelConsumption", batch, (1.0, 25.0))
            if bf_uniq and bf_val is not None:
                old_bf = ws.cell(row=r, column=idx["B状态油耗(L/100km)"]).value
                old_bf_n = num(old_bf)
                if old_bf_n is None:
                    add_edit(r, "B状态油耗(L/100km)", old_bf, bf_val, "BF_FILL",
                             f"yhgscx 备案号 {s(bf_rec.get('recordNumber'))} 补空亏电油耗={bf_val}")
                elif abs(old_bf_n - bf_val) > max(0.05, abs(bf_val) * 0.005):
                    add_edit(r, "B状态油耗(L/100km)", old_bf, bf_val, "BF_SYNC",
                             f"yhgscx 备案号 {s(bf_rec.get('recordNumber'))} 官方亏电油耗对齐 {old_bf_n}→{bf_val}")

            # 4. 综合油耗(L/100km) — PHEV/EREV ONLY, fill empty only (prefer lackPowerFuelConsumption for 亏电 consistency)
            old_fo = ws.cell(row=r, column=idx["综合油耗(L/100km)"]).value
            if num(old_fo) is None:
                if bf_uniq and bf_val is not None:
                    add_edit(r, "综合油耗(L/100km)", old_fo, bf_val, "FO_FILL",
                             f"yhgscx 备案号 {s(bf_rec.get('recordNumber'))} 补空综合油耗(亏电口径)={bf_val}")
                else:
                    sf_val, sf_rec, sf_uniq = pick_unique_num(cands, "synthesisFuelConsumption", batch, (0.1, 20.0))
                    if sf_uniq and sf_val is not None:
                        add_edit(r, "综合油耗(L/100km)", old_fo, sf_val, "FO_FILL_SYN",
                                 f"yhgscx 备案号 {s(sf_rec.get('recordNumber'))} 补空综合油耗={sf_val}")

        # 5. 纯电续航里程(km) & CLTC/WLTC 续航
        rng_val, rng_rec, rng_uniq = pick_unique_num(cands, "electricDrivingRange", batch, (5.0, 2000.0))
        if rng_uniq and rng_val is not None:
            old_r = ws.cell(row=r, column=idx["纯电续航里程(km)"]).value
            old_r_n = num(old_r)
            if old_r_n is None:
                add_edit(r, "纯电续航里程(km)", old_r, rng_val, "RNG_FILL",
                         f"yhgscx 备案号 {s(rng_rec.get('recordNumber'))} 补空续航={rng_val}")
                ev_recs.add(s(rng_rec.get("recordNumber")))
            elif not cycle_compat:
                skipped["rng_cycle_mismatch"] += 1
                cycle_mismatches.append((r, batch, model, "纯电续航", old_r_n, rng_val, cur_cycle, off_cycle))
            elif abs(old_r_n - rng_val) > max(1.0, abs(rng_val) * 0.005):
                add_edit(r, "纯电续航里程(km)", old_r, rng_val, "RNG_SYNC",
                         f"yhgscx 备案号 {s(rng_rec.get('recordNumber'))} 官方续航对齐 {old_r_n}→{rng_val}")
                ev_recs.add(s(rng_rec.get("recordNumber")))

            if cy_uniq and off_cycle in ("CLTC", "WLTC"):
                tcol = f"{off_cycle}续航(km)"
                old_t = ws.cell(row=r, column=idx[tcol]).value
                old_t_n = num(old_t)
                if old_t_n is None:
                    add_edit(r, tcol, old_t, rng_val, f"{off_cycle}_FILL",
                             f"yhgscx 备案号 {s(rng_rec.get('recordNumber'))} 补空{off_cycle}续航={rng_val}")
                    ev_recs.add(s(rng_rec.get("recordNumber")))
                elif abs(old_t_n - rng_val) > max(1.0, abs(rng_val) * 0.005):
                    add_edit(r, tcol, old_t, rng_val, f"{off_cycle}_SYNC",
                             f"yhgscx 备案号 {s(rng_rec.get('recordNumber'))} 官方{off_cycle}续航对齐 {old_t_n}→{rng_val}")
                    ev_recs.add(s(rng_rec.get("recordNumber")))

        # 6. 续航工况证据
        if ev_recs:
            old_ev = s(ws.cell(row=r, column=idx["续航工况证据"]).value)
            rec_id = sorted(ev_recs)[-1]
            cite = f"yhgscx.miit.gov.cn({rec_id})"
            if "yhgscx.miit.gov.cn" not in old_ev:
                new_ev = f"{old_ev}; {cite}" if old_ev else cite
                add_edit(r, "续航工况证据", ws.cell(row=r, column=idx["续航工况证据"]).value, new_ev,
                         "EV_CITE", f"标注官方能耗查询来源 {cite}")

    # Hard BEV fuel safety assertion
    bev_fuel_hits = []
    for (r, col_name, old_v, new_v, grp, reason) in edits:
        if col_name in ("综合油耗(L/100km)", "B状态油耗(L/100km)"):
            pt = s(ws.cell(row=r, column=idx["动力类型"]).value)
            if "BEV" in pt.upper() or "纯电" in pt:
                bev_fuel_hits.append((r, pt, col_name, new_v))
    if bev_fuel_hits:
        raise SystemExit(f"[FATAL] 安全守卫拦截：试图给 BEV 写入油耗值 {bev_fuel_hits[:5]}")

    rows_touched = sorted({e[0] for e in edits})
    by_grp = dict(sorted(Counter(e[4] for e in edits).items()))
    by_col = dict(sorted(Counter(e[1] for e in edits).items()))
    print(f"[i] 计划同步: {len(rows_touched)} 行 / {len(edits)} 格")
    print(f"[i] 分组统计: {by_grp}")
    print(f"[i] 分列统计: {by_col}")
    print(f"[i] 跳过统计: {dict(skipped)}")
    print(f"[i] BEV 油耗写入检查: 0 项（安全通过）")

    report = {
        "version": "v4.9.68",
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "source": "https://yhgscx.miit.gov.cn/fuel-consumption-web/mainPage",
        "snapshot": OUT_ENERGY.name,
        "pre_sha256": wb_sha,
        "rows_touched": len(rows_touched),
        "total_edits": len(edits),
        "by_group": by_grp,
        "by_column": by_col,
        "skipped": dict(skipped),
        "cycle_mismatch_count": len(cycle_mismatches),
        "cycle_mismatch_samples": cycle_mismatches[:30],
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

    if not apply:
        OUT_REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[i] --check 通过（未写入），明细 → {OUT_REPORT.name}")
        return

    if not edits:
        print("[i] 零变更格（已与 yhgscx 最新数据完全一致），跳过写盘")
        report["post_sha256"] = wb_sha
        OUT_REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        return

    # 1. Pre-write backup
    ARCHIVE.mkdir(parents=True, exist_ok=True)
    bak = ARCHIVE / f"v4.9.68_pre-yhgscx-sync_backup_{datetime.now():%Y%m%d}.xlsx"
    n = 1
    while bak.exists():
        bak = ARCHIVE / f"v4.9.68_pre-yhgscx-sync_backup_{datetime.now():%Y%m%d}_{n}.xlsx"
        n += 1
    shutil.copy2(WB, bak)
    print(f"[+] 备份 → archive/{bak.name} ({bak.stat().st_size:,} B, sha={sha256(bak)[:12]})")

    # 2. Apply & log
    wsl = wb[SHEET_LEDGER]
    mx = max((int(v) for v in (wsl.cell(r, 1).value for r in range(2, wsl.max_row + 1)) if isinstance(v, (int, float))), default=0)
    wse = wb[SHEET_ERR] if SHEET_ERR in wb.sheetnames else None
    mx_e = max((int(v) for v in (wse.cell(r, 1).value for r in range(2, wse.max_row + 1)) if isinstance(v, (int, float))), default=0) if wse else 0

    seq, seq_e = mx, mx_e
    ledger_rows, err_rows = [], []
    for (r, col_name, old_v, new_v, grp, reason) in edits:
        ws.cell(row=r, column=idx[col_name]).value = new_v
        b = ws.cell(row=r, column=idx["批次"]).value
        m = ws.cell(row=r, column=idx["产品型号"]).value
        pt = ws.cell(row=r, column=idx["动力类型"]).value
        seq += 1
        ledger_rows.append([
            seq, b, m, pt, col_name, f"yhgscx权威能耗同步({grp})",
            "(空)" if old_v is None else old_v,
            "(置空)" if new_v is None else new_v,
            f"v4.9.68：{reason}",
        ])
        if wse is not None and not grp.endswith("_CITE"):
            seq_e += 1
            err_rows.append([
                seq_e, r, b, m, col_name,
                "(空)" if old_v is None else old_v,
                "(置空)" if new_v is None else new_v,
                grp, f"v4.9.68：{reason}",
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
    report["err_ledger_added"] = len(err_rows)
    OUT_REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    # 3. Post-write zip row-order diff verification
    wb_b = openpyxl.load_workbook(bak, read_only=True, data_only=True)
    wb_a = openpyxl.load_workbook(WB, read_only=True, data_only=True)
    ws_b, ws_a = wb_b[SHEET_MAIN], wb_a[SHEET_MAIN]
    expected_map = {(r, idx[col_name]) for (r, col_name, _, _, _, _) in edits}
    diffs = []
    for rno, (rb, ra) in enumerate(zip(ws_b.iter_rows(values_only=True), ws_a.iter_rows(values_only=True)), start=1):
        for cno, (vb, va) in enumerate(zip(rb, ra), start=1):
            if not vals_equal(vb, va):
                diffs.append((rno, cno, vb, va))
    wb_b.close()
    wb_a.close()
    unexpected = [d for d in diffs if (d[0], d[1]) not in expected_map]
    print(f"[✓] 写入完成！同步 {len(rows_touched)} 行 / {len(edits)} 格，变更记录 +{len(ledger_rows)}，差集 {len(diffs)}（计划外 {len(unexpected)}），新 sha={new_sha}")
    if len(diffs) != len(edits) or unexpected:
        raise SystemExit(f"[FATAL] 差集核验失败！diffs={len(diffs)} expected={len(edits)} unexpected={unexpected[:5]}")


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("--pull", action="store_true")
    ap.add_argument("--build", action="store_true")
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--expect-sha", default="")
    ap.add_argument("--page-size", type=int, default=500)
    args = ap.parse_args()
    if not (args.pull or args.build or args.check or args.apply):
        ap.error("请至少指定 --pull / --build / --check / --apply 之一")
    if args.pull:
        do_pull(args.page_size)
    if args.build:
        do_build()
    if args.check:
        do_sync(False, "")
    if args.apply:
        do_sync(True, args.expect_sha)


if __name__ == "__main__":
    main()
