"""Data loader for Audit Monthly Report (Data Audit.xlsx / Google Sheets)."""
from __future__ import annotations

import io
import math
import re
import urllib.request
from datetime import datetime, date
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

THAI_MONTHS_FULL = [
    "", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
    "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม",
]
THAI_MONTHS_SHORT = [
    "", "ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.",
    "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค.",
]


def extract_sheet_id(url_or_id: str) -> str:
    m = re.search(r"/d/([a-zA-Z0-9-_]+)", url_or_id)
    return m.group(1) if m else url_or_id.strip()


def fetch_google_sheet_bytes(url_or_id: str, timeout: int = 30) -> bytes:
    """Download a Google Sheet as .xlsx bytes via its export endpoint."""
    sheet_id = extract_sheet_id(url_or_id)
    export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    req = urllib.request.Request(export_url, headers={"User-Agent": "AuditSlideSystem/1.0"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def _to_ym(val: Any) -> Optional[str]:
    if isinstance(val, (datetime, date)):
        return f"{val.year:04d}-{val.month:02d}"
    if isinstance(val, str):
        m = re.match(r"(\d{4})-(\d{2})", val.strip())
        if m:
            return f"{m.group(1)}-{m.group(2)}"
    return None


def _num(val: Any, default: float = 0.0) -> float:
    if val is None or val == "" or isinstance(val, bool):
        return default
    try:
        f = float(val)
        return 0.0 if math.isnan(f) else f
    except (ValueError, TypeError):
        return default


def _num_opt(val: Any) -> Optional[float]:
    if val is None or val == "" or isinstance(val, bool):
        return None
    try:
        f = float(val)
        return None if math.isnan(f) else f
    except (ValueError, TypeError):
        return None


def thai_month_full(ym: str) -> str:
    y, m = map(int, ym.split("-"))
    return f"{THAI_MONTHS_FULL[m]} {y + 543}"


def thai_month_short(ym: str) -> str:
    y, m = map(int, ym.split("-"))
    return f"{THAI_MONTHS_SHORT[m]} {(y + 543) % 100:02d}"


def thai_month_compact(ym: str) -> str:
    y, m = map(int, ym.split("-"))
    return f"{THAI_MONTHS_FULL[m]}{(y + 543) % 100:02d}"


def prev_month(ym: str, steps: int = 1) -> str:
    y, m = map(int, ym.split("-"))
    total = y * 12 + (m - 1) - steps
    return f"{total // 12:04d}-{total % 12 + 1:02d}"


def mom_change(curr: float, prev: float, prev_ym: str) -> Dict[str, Any]:
    if prev <= 0:
        return {"direction": "flat", "pct": 0.0, "label": f"เทียบเดือน{thai_month_full(prev_ym)}", "pct_text": "0.00%"}
    diff = curr - prev
    pct = abs(diff) / prev * 100.0
    if diff < 0:
        label = f"ลดลงจากเดือน{thai_month_full(prev_ym)}"
        direction = "down"
    elif diff > 0:
        label = f"เพิ่มขึ้นจากเดือน{thai_month_full(prev_ym)}"
        direction = "up"
    else:
        label = f"เท่ากับเดือน{thai_month_full(prev_ym)}"
        direction = "flat"
    return {"direction": direction, "pct": pct, "label": label, "pct_text": f"{pct:.2f}%"}


def _month_col_map(ws, header_row: int = 5) -> Dict[str, int]:
    mapping: Dict[str, int] = {}
    for c in range(2, ws.max_column + 1):
        ym = _to_ym(ws.cell(header_row, c).value)
        if ym:
            mapping[ym] = c
    return mapping


def _find_month_header(ws, default_row: int = 5, max_scan: int = 15) -> Tuple[int, Dict[str, int]]:
    """Auto-detect the first row containing month headers (YYYY-MM) so inserted top rows never break parsing."""
    best = _month_col_map(ws, default_row)
    if best:
        return default_row, best
    for r in range(1, min(max_scan, ws.max_row) + 1):
        m = _month_col_map(ws, r)
        if len(m) >= 2:
            return r, m
    for r in range(1, min(max_scan, ws.max_row) + 1):
        m = _month_col_map(ws, r)
        if m:
            return r, m
    return default_row, {}


def _find_row_by_label(ws, keyword: str, start_row: int = 1, end_row: Optional[int] = None) -> Optional[int]:
    """Find the first row whose column A contains keyword."""
    last = min(end_row or ws.max_row, ws.max_row)
    for r in range(start_row, last + 1):
        val = str(ws.cell(r, 1).value or "").strip()
        if keyword in val:
            return r
    return None


def list_available_months(source: bytes | str) -> Tuple[List[str], Optional[str]]:
    """Return (available YYYY-MM list, default selected YYYY-MM from 00 ตั้งค่ารายงาน!B5)."""
    wb = openpyxl.load_workbook(io.BytesIO(source) if isinstance(source, bytes) else source, data_only=True)
    default_ym = _to_ym(wb["00 ตั้งค่ารายงาน"]["B5"].value)
    ws_p = wb["01 Product-Day"]
    hdr_p, col_map = _find_month_header(ws_p, default_row=5)
    off_p = hdr_p - 5
    tot_row = _find_row_by_label(ws_p, "รวม 3 ประเภท", hdr_p + 1, hdr_p + 10) or (9 + off_p)
    months = []
    for ym, c in col_map.items():
        if _num(ws_p.cell(tot_row, c).value) > 0 or ym == default_ym:
            months.append(ym)
    if not months:
        months = list(col_map.keys())
    return months, default_ym or (months[-1] if months else None)


def load_report_data(source: bytes | str, target_ym: Optional[str] = None) -> Dict[str, Any]:
    """Parse all 10 tabs of Data Audit.xlsx for the selected month."""
    wb = openpyxl.load_workbook(io.BytesIO(source) if isinstance(source, bytes) else source, data_only=True)

    ws0 = wb["00 ตั้งค่ารายงาน"]
    selected_ym = target_ym or _to_ym(ws0["B5"].value) or "2026-11"
    m_prev1 = prev_month(selected_ym, 1)
    m_prev2 = prev_month(selected_ym, 2)
    three_months = [m_prev2, m_prev1, selected_ym]

    # Presenters from 00 ตั้งค่ารายงาน (row 10 months, row 11-12 names)
    m0_cols = _month_col_map(ws0, header_row=10)
    c0 = m0_cols.get(selected_ym, 4)
    presenter1 = str(ws0.cell(11, c0).value or ws0.cell(11, 4).value or "").strip()
    presenter2 = str(ws0.cell(12, c0).value or ws0.cell(12, 4).value or "").strip()

    # --- 01 Product-Day ---
    ws1 = wb["01 Product-Day"]
    h1, m1 = _find_month_header(ws1, default_row=5)
    off1 = h1 - 5
    c1 = m1.get(selected_ym)

    def _p1(row: int, ym: str) -> float:
        col = m1.get(ym)
        return _num(ws1.cell(row, col).value) if col else 0.0

    daily_start = 19 + off1
    for r_scan in range(h1 + 10, min(h1 + 25, ws1.max_row) + 1):
        v_day = ws1.cell(r_scan, 1).value
        if v_day in (1, 1.0, "1", "1.0"):
            daily_start = r_scan
            break

    daily_vals: List[int] = []
    if c1:
        for r in range(daily_start, daily_start + 31):
            day_label = ws1.cell(r, 1).value
            if day_label is None or not str(day_label).replace(".", "").isdigit():
                break
            v = _num_opt(ws1.cell(r, c1).value)
            if v is not None:
                daily_vals.append(int(round(v)))
    if not daily_vals:
        daily_vals = [0] * 30

    p1_class_row = _find_row_by_label(ws1, "Class ไม่ตรง", h1 + 1, h1 + 6) or (6 + off1)
    p1_hq_row = _find_row_by_label(ws1, "HQ สูญหาย", h1 + 1, h1 + 6) or (7 + off1)
    p1_ex_row = _find_row_by_label(ws1, "รถยกเว้น", h1 + 1, h1 + 6) or (8 + off1)
    p1_tot_row = _find_row_by_label(ws1, "รวม 3 ประเภท", h1 + 1, h1 + 8) or (9 + off1)
    p1_prev_row = _find_row_by_label(ws1, "งานของเดือนก่อนหน้า", h1 + 5, h1 + 14) or (12 + off1)
    p1_curr_row = _find_row_by_label(ws1, "งานของเดือนปัจจุบัน", h1 + 5, h1 + 14) or (13 + off1)
    p1_stat_row = _find_row_by_label(ws1, "ตรวจสอบ", h1 + 5, h1 + 16) or (15 + off1)

    p1_total = int(round(_p1(p1_tot_row, selected_ym)))
    p1_class = int(round(_p1(p1_class_row, selected_ym)))
    p1_hq = int(round(_p1(p1_hq_row, selected_ym)))
    p1_exempt = int(round(_p1(p1_ex_row, selected_ym)))
    p1_prev_work = int(round(_p1(p1_prev_row, selected_ym)))
    p1_curr_work = int(round(_p1(p1_curr_row, selected_ym)))
    p1_status = str(ws1.cell(p1_stat_row, c1).value or "รอข้อมูล") if c1 else "รอข้อมูล"
    p1_3m = [int(round(_p1(p1_tot_row, ym))) for ym in three_months]
    nonzero_daily = [v for v in daily_vals if v > 0] or [0]
    p1_avg = round(p1_total / max(len(daily_vals), 1))
    p1_min = min(nonzero_daily)
    p1_max = max(daily_vals)

    # --- 02 Class ไม่ตรง ---
    ws2 = wb["02 Class ไม่ตรง"]
    h2, m2 = _find_month_header(ws2, default_row=5)
    off2 = h2 - 5
    c2 = m2.get(selected_ym)

    def _c2(row: int) -> int:
        return int(round(_num(ws2.cell(row, c2).value))) if c2 else 0

    c2_r2_r7 = [
        ("R2 ไม่ติดแผ่นป้าย", _c2(6 + off2)),
        ("R3 เลือนลาง", _c2(7 + off2)),
        ("R4 มีสิ่งบดบัง", _c2(8 + off2)),
        ("R5 ดัดแปลง", _c2(9 + off2)),
        ("R6 รถไม่ให้ใช้ทาง", _c2(10 + off2)),
        ("R7 Txn ซ้ำ / คล่อมเลน", _c2(11 + off2)),
    ]
    c2_others = [
        ("ป้ายแดง", _c2(13 + off2)),
        ("TC/QC", _c2(14 + off2)),
        ("เพื่อขาย/ซ่อม", _c2(15 + off2)),
        ("ตำรวจ", _c2(16 + off2)),
        ("ฑูต", _c2(17 + off2)),
    ]
    c2_non_member = _c2(19 + off2)
    c2_member = _c2(20 + off2)
    c2_mem_tot = c2_non_member + c2_member
    c2_non_pct = (c2_non_member / c2_mem_tot * 100.0) if c2_mem_tot > 0 else 0.0
    c2_mem_pct = (c2_member / c2_mem_tot * 100.0) if c2_mem_tot > 0 else 0.0
    c2_3m = [int(round(_p1(p1_class_row, ym))) for ym in three_months]
    c2_total = p1_class
    c2_stat_row = _find_row_by_label(ws2, "ตรวจสอบ", h2 + 10, ws2.max_row) or (23 + off2)
    c2_status = str(ws2.cell(c2_stat_row, c2).value or ("ยอดตรง" if c2_total > 0 else "รอข้อมูล")) if c2 else "รอข้อมูล"

    # --- 03 HQ สูญหาย ---
    ws3 = wb["03 HQ สูญหาย"]
    h3, m3 = _find_month_header(ws3, default_row=5)
    off3 = h3 - 5
    c3 = m3.get(selected_ym)
    hq_found = [int(round(_num(ws3.cell(6 + off3, m3[ym]).value))) if ym in m3 else 0 for ym in three_months]
    hq_not_found = [int(round(_num(ws3.cell(7 + off3, m3[ym]).value))) if ym in m3 else 0 for ym in three_months]
    hq_totals = [hq_found[i] + hq_not_found[i] for i in range(3)]
    hq_stat_row = _find_row_by_label(ws3, "ตรวจสอบ", h3 + 1, ws3.max_row) or (10 + off3)
    hq_status = str(ws3.cell(hq_stat_row, c3).value or "รอข้อมูล") if c3 else "รอข้อมูล"

    # --- 04 รถยกเว้น ---
    ws4 = wb["04 รถยกเว้น"]
    h4, m4 = _find_month_header(ws4, default_row=5)
    off4 = h4 - 5
    c4 = m4.get(selected_ym)
    ex_sum_row = _find_row_by_label(ws4, "จำนวนรายการรวม", h4 + 1, ws4.max_row) or (17 + off4)
    raw_ex_items = []
    for r in range(h4 + 1, ex_sum_row):
        lbl = str(ws4.cell(r, 1).value or "").strip()
        if not lbl or "รวม" in lbl:
            continue
        val = int(round(_num(ws4.cell(r, c4).value))) if c4 else 0
        if val > 0:
            raw_ex_items.append((lbl, val))
    ex_items = sorted(raw_ex_items, key=lambda kv: -kv[1])
    ex_3m = [int(round(_p1(p1_ex_row, ym))) for ym in three_months]
    ex_total = p1_exempt
    ex_stat_row = _find_row_by_label(ws4, "ตรวจสอบ", h4 + 1, ws4.max_row) or (19 + off4)
    ex_status = str(ws4.cell(ex_stat_row, c4).value or "รอข้อมูล") if c4 else "รอข้อมูล"

    # --- 05 Dispute ---
    ws5 = wb["05 Dispute"]
    h5, m5 = _find_month_header(ws5, default_row=5)
    off5 = h5 - 5
    c5 = m5.get(selected_ym)
    disp_normal = [int(round(_num(ws5.cell(6 + off5, m5[ym]).value))) if ym in m5 else 0 for ym in three_months]
    disp_exempt = [int(round(_num(ws5.cell(7 + off5, m5[ym]).value))) if ym in m5 else 0 for ym in three_months]
    disp_totals = [disp_normal[i] + disp_exempt[i] for i in range(3)]
    disp_status = "พร้อม" if disp_totals[2] > 0 else "รอข้อมูล"

    # --- 06 TXN Manual ---
    ws6 = wb["06 TXN Manual"]
    h6, m6 = _find_month_header(ws6, default_row=5)
    off6 = h6 - 5
    c6 = m6.get(selected_ym)
    txn_lost = [int(round(_num(ws6.cell(6 + off6, m6[ym]).value))) if ym in m6 else 0 for ym in three_months]
    txn_wrong = [int(round(_num(ws6.cell(7 + off6, m6[ym]).value))) if ym in m6 else 0 for ym in three_months]
    txn_tow = [int(round(_num(ws6.cell(8 + off6, m6[ym]).value))) if ym in m6 else 0 for ym in three_months]
    txn_totals = [txn_lost[i] + txn_wrong[i] + txn_tow[i] for i in range(3)]
    txn_stat_row = _find_row_by_label(ws6, "ตรวจสอบ", h6 + 1, ws6.max_row) or (10 + off6)
    txn_status = str(ws6.cell(txn_stat_row, c6).value or "รอข้อมูล") if c6 else "รอข้อมูล"

    # --- 07 ชดเชยส่วนต่าง ---
    ws7 = wb["07 ชดเชยส่วนต่าง"]
    comp_avg67_curr = int(round(_num(ws7.cell(7, 2).value)))
    comp_avg67_back = int(round(_num(ws7.cell(7, 3).value)))
    comp_avg68_curr = int(round(_num(ws7.cell(8, 2).value)))
    comp_avg68_back = int(round(_num(ws7.cell(8, 3).value)))
    target_year = int(selected_ym.split("-")[0])
    selected_m_idx = int(selected_ym.split("-")[1]) - 1
    comp_months_curr: List[Optional[int]] = [None] * 12
    comp_months_back: List[Optional[int]] = [None] * 12
    for r in range(12, ws7.max_row + 1):
        ym = _to_ym(ws7.cell(r, 1).value)
        if ym and ym.startswith(f"{target_year:04d}-"):
            m_idx = int(ym.split("-")[1]) - 1
            if m_idx > selected_m_idx:
                continue
            v_curr = _num_opt(ws7.cell(r, 2).value)
            v_back = _num_opt(ws7.cell(r, 3).value)
            if v_curr is not None:
                comp_months_curr[m_idx] = int(round(v_curr))
            if v_back is not None:
                comp_months_back[m_idx] = int(round(v_back))
    # Latest two available months for MoM text
    avail_comp = [(i, (comp_months_curr[i] or 0) + (comp_months_back[i] or 0))
                  for i in range(12) if comp_months_curr[i] is not None or comp_months_back[i] is not None]
    if len(avail_comp) >= 2:
        prev_ci, prev_cv = avail_comp[-2]
        curr_ci, curr_cv = avail_comp[-1]
        comp_mom = mom_change(curr_cv, prev_cv, f"{target_year:04d}-{prev_ci+1:02d}")
    else:
        comp_mom = {"direction": "flat", "pct": 0.0, "label": f"เทียบเดือน{thai_month_full(m_prev1)}", "pct_text": "0.00%"}
    comp_status = "พร้อม" if avail_comp else "รอข้อมูล"

    # --- 08 SLA ประจำเดือน ---
    ws8 = wb["08 SLA ประจำเดือน"]
    sla_rows: List[Dict[str, Any]] = []
    sla_pass = 0
    sla_fail = 0
    sla_fine = 0.0
    for r in range(10, ws8.max_row + 1):
        ym = _to_ym(ws8.cell(r, 1).value)
        if ym == selected_ym:
            d_val = ws8.cell(r, 2).value
            day_num = d_val.day if isinstance(d_val, (datetime, date)) else len(sla_rows) + 1
            status_str = str(ws8.cell(r, 3).value or "").strip()
            fine = _num(ws8.cell(r, 4).value)
            is_pass = "ภายใน" in status_str or "pass" in status_str.lower()
            is_fail = "เกิน" in status_str or "not pass" in status_str.lower()
            if is_pass:
                sla_pass += 1
            elif is_fail:
                sla_fail += 1
            sla_fine += fine
            sla_rows.append({"day": day_num, "status": status_str, "pass": is_pass, "fail": is_fail, "fine": fine})
    sla_status = "พร้อม" if sla_rows else "รอข้อมูล"

    # --- 09 Performance Team ---
    ws9 = wb["09 Performance Team"]
    team_rows: List[Dict[str, Any]] = []
    for r in range(6, ws9.max_row + 1):
        ym = _to_ym(ws9.cell(r, 1).value)
        name = str(ws9.cell(r, 2).value or "").strip()
        if ym == selected_ym and name:
            c_cls = int(round(_num(ws9.cell(r, 3).value)))
            c_hq = int(round(_num(ws9.cell(r, 4).value)))
            c_ex = int(round(_num(ws9.cell(r, 5).value)))
            c_txn = int(round(_num(ws9.cell(r, 6).value)))
            c_dp = int(round(_num(ws9.cell(r, 7).value)))
            c_de = int(round(_num(ws9.cell(r, 8).value)))
            c_df = int(round(_num(ws9.cell(r, 9).value)))
            total = int(round(_num(ws9.cell(r, 10).value))) or (c_cls + c_hq + c_ex + c_txn + c_dp + c_de + c_df)
            work_days = int(round(_num(ws9.cell(r, 11).value)))
            avg_day = int(round(_num(ws9.cell(r, 12).value))) if _num(ws9.cell(r, 12).value) > 0 else (
                round(total / work_days) if work_days > 0 else 0
            )
            team_rows.append({
                "name": name, "class_err": c_cls, "hq": c_hq, "exempt": c_ex,
                "txn_manual": c_txn, "disp_price": c_dp, "disp_exempt": c_de,
                "disp_fine": c_df, "total": total, "work_days": work_days, "avg_day": avg_day,
            })
    team_status = "พร้อม" if team_rows else "รอข้อมูล"

    readiness = [
        {"slide": "04", "topic": "01 Product/Day", "status": p1_status, "value": f"{p1_total:,} เคส"},
        {"slide": "06", "topic": "02 Class ไม่ตรง", "status": c2_status, "value": f"{c2_total:,} เคส"},
        {"slide": "08", "topic": "03 HQ สูญหาย", "status": hq_status, "value": f"{hq_totals[2]:,} เคส"},
        {"slide": "10", "topic": "04 รถยกเว้น", "status": ex_status, "value": f"{ex_total:,} เคส"},
        {"slide": "12", "topic": "05 Dispute", "status": disp_status, "value": f"{disp_totals[2]:,} เคส"},
        {"slide": "14", "topic": "06 TXN Manual", "status": txn_status, "value": f"{txn_totals[2]:,} เคส"},
        {"slide": "16", "topic": "07 ชดเชยส่วนต่าง", "status": comp_status, "value": f"{len(avail_comp)} เดือน"},
        {"slide": "18", "topic": "08 SLA ประจำเดือน", "status": sla_status, "value": f"Pass {sla_pass}/{len(sla_rows)} วัน"},
        {"slide": "20", "topic": "09 Performance Team", "status": team_status, "value": f"{len(team_rows)} คน"},
    ]

    return {
        "month_ym": selected_ym,
        "month_full": thai_month_full(selected_ym),
        "month_short": thai_month_short(selected_ym),
        "month_compact": thai_month_compact(selected_ym),
        "prev1_ym": m_prev1,
        "prev1_compact": thai_month_compact(m_prev1),
        "three_months_ym": three_months,
        "three_months_short": [thai_month_short(m) for m in three_months],
        "presenters": [presenter1, presenter2],
        "readiness": readiness,
        "product_day": {
            "total": p1_total, "class_err": p1_class, "hq": p1_hq, "exempt": p1_exempt,
            "prev_work": p1_prev_work, "curr_work": p1_curr_work,
            "daily": daily_vals, "avg_day": p1_avg, "min_day": p1_min, "max_day": p1_max,
            "three_months": p1_3m, "mom": mom_change(p1_3m[2], p1_3m[1], m_prev1),
        },
        "class_err": {
            "total": c2_total, "r2_r7": c2_r2_r7, "others": c2_others,
            "non_member": c2_non_member, "member": c2_member,
            "non_member_pct": c2_non_pct, "member_pct": c2_mem_pct,
            "three_months": c2_3m, "mom": mom_change(c2_3m[2], c2_3m[1], m_prev1),
        },
        "hq": {
            "total": hq_totals[2], "found": hq_found, "not_found": hq_not_found,
            "totals": hq_totals, "mom": mom_change(hq_totals[2], hq_totals[1], m_prev1),
        },
        "exempt": {
            "total": ex_total, "items": ex_items, "three_months": ex_3m,
            "mom": mom_change(ex_3m[2], ex_3m[1], m_prev1),
        },
        "dispute": {
            "total": disp_totals[2], "normal": disp_normal, "exempt": disp_exempt,
            "totals": disp_totals, "mom": mom_change(disp_totals[2], disp_totals[1], m_prev1),
        },
        "txn_manual": {
            "total": txn_totals[2], "lost": txn_lost, "wrong": txn_wrong, "tow": txn_tow,
            "totals": txn_totals, "mom": mom_change(txn_totals[2], txn_totals[1], m_prev1),
        },
        "compensation": {
            "avg67_curr": comp_avg67_curr, "avg67_back": comp_avg67_back,
            "avg68_curr": comp_avg68_curr, "avg68_back": comp_avg68_back,
            "months_curr": comp_months_curr, "months_back": comp_months_back,
            "mom": comp_mom,
        },
        "sla": {
            "pass": sla_pass, "fail": sla_fail, "fine": sla_fine, "rows": sla_rows,
        },
        "team": team_rows,
    }