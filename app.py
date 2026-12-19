"""
app.py — Audit Monthly Report Web Dashboard & Auto-PPTX Generator
Run locally: streamlit run app.py
"""
from __future__ import annotations

import io
from pathlib import Path

import pandas as pd
import streamlit as st

import data_loader
import pptx_engine

# ---------------------------------------------------------------------------
# Page Config & Soft Corporate CSS
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Audit Monthly Slide Generator",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

DEFAULT_SHEET_URL = (
    "https://docs.google.com/spreadsheets/d/1rdsFKUVCz3O9v3RSe6E_B6lE9zSUA8TT3e_UprNLMcE/edit?gid=298703508#gid=298703508"
)
BASE_DIR = Path(__file__).resolve().parent
DEFAULT_TEMPLATE_PATH = BASE_DIR / "templates" / "Audit_Present_Soft_Corporate_V2_Prompt(2).pptx"

st.markdown(
    """
    <style>
      @import url('https://fonts.googleapis.com/css2?family=Prompt:wght@300;400;500;600;700&display=swap');
      html, body, [class*="css"] { font-family: 'Prompt', sans-serif !important; }
      .hero-box {
        background: linear-gradient(135deg, #F0F9FC 0%, #E7F6F3 100%);
        border: 1px solid #CDE5EC;
        border-radius: 16px;
        padding: 20px 26px;
        margin-bottom: 18px;
      }
      .hero-title { font-size: 1.65rem; font-weight: 700; color: #123347; margin: 0; }
      .hero-sub { font-size: 0.95rem; color: #4A6A7C; margin-top: 4px; }
      .status-card {
        background: #FFFFFF;
        border: 1px solid #DCEAF0;
        border-radius: 12px;
        padding: 14px 16px;
        margin-bottom: 10px;
        box-shadow: 0 2px 6px rgba(18, 51, 71, 0.04);
      }
      .status-title { font-size: 0.85rem; color: #567384; font-weight: 500; }
      .status-val { font-size: 1.35rem; color: #123347; font-weight: 700; margin: 4px 0; }
      .badge-ok {
        display: inline-block; padding: 2px 10px; border-radius: 999px;
        background: #E2F7F3; color: #0B8B7C; font-size: 0.78rem; font-weight: 600;
      }
      .badge-warn {
        display: inline-block; padding: 2px 10px; border-radius: 999px;
        background: #FDF0EC; color: #C2543B; font-size: 0.78rem; font-weight: 600;
      }
      .badge-wait {
        display: inline-block; padding: 2px 10px; border-radius: 999px;
        background: #EEF3F7; color: #5D7485; font-size: 0.78rem; font-weight: 600;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Cached Google Sheet Fetcher
# ---------------------------------------------------------------------------
@st.cache_data(ttl=120, show_spinner=False)
def _cached_fetch_sheet(url: str) -> bytes:
    return data_loader.fetch_google_sheet_bytes(url)


# ---------------------------------------------------------------------------
# Sidebar Controls
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("### ⚙️ ตั้งค่าแหล่งข้อมูล")
    source_mode = st.radio(
        "วิธีดึงข้อมูลรายงาน",
        ["เชื่อมต่อ Google Sheet อัตโนมัติ", "อัปโหลดไฟล์ Excel (.xlsx)"],
        index=0,
    )

    excel_bytes: bytes | None = None
    if source_mode == "เชื่อมต่อ Google Sheet อัตโนมัติ":
        sheet_url = st.text_input("ลิงก์ Google Sheet (Data Audit)", value=DEFAULT_SHEET_URL)
        col_r1, col_r2 = st.columns([1, 1])
        with col_r1:
            if st.button("🔄 รีเฟรชข้อมูล", use_container_width=True):
                _cached_fetch_sheet.clear()
        try:
            with st.spinner("กำลังดึงข้อมูลล่าสุดจาก Google Sheet..."):
                excel_bytes = _cached_fetch_sheet(sheet_url)
            st.success("เชื่อมต่อ Google Sheet สำเร็จ")
        except Exception as e:
            st.error(
                f"ไม่สามารถดึงไฟล์จาก Google Sheet ได้: {e}\n\n"
                "💡 ตรวจสอบว่าแชร์ไฟล์แบบ 'ทุกคนที่มีลิงก์ดูได้' หรือสลับไปใช้โหมดอัปโหลดไฟล์ .xlsx แทน"
            )
    else:
        up_xlsx = st.file_uploader("เลือกไฟล์ Data Audit (.xlsx)", type=["xlsx"])
        if up_xlsx is not None:
            excel_bytes = up_xlsx.getvalue()

    st.divider()
    st.markdown("### 🎨 ไฟล์ Template PowerPoint")
    use_custom_tmpl = st.checkbox("อัปโหลด Template .pptx ใหม่เอง (ถ้าต้องการ)", value=False)
    template_bytes: bytes | None = None
    if use_custom_tmpl:
        up_pptx = st.file_uploader("เลือกไฟล์ Template (.pptx)", type=["pptx"])
        if up_pptx is not None:
            template_bytes = up_pptx.getvalue()
    else:
        if DEFAULT_TEMPLATE_PATH.exists():
            template_bytes = DEFAULT_TEMPLATE_PATH.read_bytes()
            st.caption(f"✅ ใช้ Master Template: `{DEFAULT_TEMPLATE_PATH.name}`")
        else:
            st.warning("ไม่พบไฟล์ Master Template ในโฟลเดอร์ `templates/` กรุณาอัปโหลดไฟล์ .pptx")
            up_pptx = st.file_uploader("เลือกไฟล์ Template (.pptx)", type=["pptx"])
            if up_pptx is not None:
                template_bytes = up_pptx.getvalue()

# ---------------------------------------------------------------------------
# Main Content
# ---------------------------------------------------------------------------
if not excel_bytes:
    st.markdown(
        '<div class="hero-box"><div class="hero-title">📊 Audit Monthly Report System</div>'
        '<div class="hero-sub">เชื่อมต่อ Google Sheet หรืออัปโหลดไฟล์ Excel ทางด้านซ้ายเพื่อพรีวิวและสร้าง PowerPoint อัตโนมัติ</div></div>',
        unsafe_allow_html=True,
    )
    st.stop()

available_months, default_ym = data_loader.list_available_months(io.BytesIO(excel_bytes))
if not available_months:
    st.error("ไม่พบคอลัมน์เดือนในไฟล์ข้อมูล กรุณาตรวจสอบแท็บ `01 Product-Day`")
    st.stop()

with st.sidebar:
    st.divider()
    st.markdown("### 📅 เลือกเดือนที่ต้องการทำสไลด์")
    month_labels = {ym: f"{data_loader.thai_month_full(ym)} ({ym})" for ym in available_months}
    default_idx = available_months.index(default_ym) if default_ym in available_months else len(available_months) - 1
    selected_ym = st.selectbox(
        "เดือนรายงาน",
        options=available_months,
        index=default_idx,
        format_func=lambda ym: month_labels[ym],
    )

report = data_loader.load_report_data(io.BytesIO(excel_bytes), selected_ym)

# Header Banner
presenters_str = "  •  ".join([p for p in report["presenters"] if p]) or "—"
st.markdown(
    f"""
    <div class="hero-box">
      <div class="hero-title">📊 Audit Monthly Report — {report['month_full']}</div>
      <div class="hero-sub">ผู้จัดทำรายงาน: {presenters_str} &nbsp;|&nbsp; เปรียบเทียบย้อนหลัง 3 เดือน: {' / '.join(report['three_months_short'])}</div>
    </div>
    """,
    unsafe_allow_html=True,
)

# 1-Click PPTX Export Bar
col_exp1, col_exp2 = st.columns([2.2, 1.2])
with col_exp1:
    ok_count = sum(1 for r in report["readiness"] if r["status"] in ("ยอดตรง", "พร้อม"))
    total_topics = len(report["readiness"])
    st.info(
        f"**สถานะความพร้อมของข้อมูล:** พร้อมใช้งาน **{ok_count} / {total_topics}** หัวข้อ  "
        f"(กดปุ่มด้านขวาเพื่อสร้างไฟล์ PowerPoint 21 สไลด์ ธีม Soft Corporate + ฟอนต์ Prompt ครบทุกหน้า)"
    )

with col_exp2:
    if template_bytes:
        try:
            pptx_bytes = pptx_engine.generate_pptx_bytes(template_bytes, report)
            yr_be = int(selected_ym.split("-")[0]) + 543
            mo_num = selected_ym.split("-")[1]
            out_name = f"Audit_Monthly_Report_{yr_be}_{mo_num}.pptx"
            st.download_button(
                label=f"⬇️ ดาวน์โหลด PowerPoint ({report['month_short']})",
                data=pptx_bytes,
                file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary",
                use_container_width=True,
            )
        except Exception as e:
            st.error(f"เกิดข้อผิดพลาดขณะสร้างไฟล์ PPTX: {e}")
    else:
        st.warning("กรุณาระบุไฟล์ Template .pptx ทางด้านซ้ายก่อนดาวน์โหลด")

# ---------------------------------------------------------------------------
# Readiness Grid (9 Topics)
# ---------------------------------------------------------------------------
st.markdown("#### ✅ ตรวจสอบความพร้อมข้อมูลก่อนออกสไลด์ (9 หัวข้อหลัก)")
cols = st.columns(3)
for idx, item in enumerate(report["readiness"]):
    st_txt = item["status"]
    if st_txt in ("ยอดตรง", "พร้อม"):
        badge = f'<span class="badge-ok">✓ {st_txt}</span>'
    elif "ไม่ตรง" in st_txt or "ผิด" in st_txt:
        badge = f'<span class="badge-warn">⚠ {st_txt}</span>'
    else:
        badge = f'<span class="badge-wait">• {st_txt}</span>'
    with cols[idx % 3]:
        st.markdown(
            f"""
            <div class="status-card">
              <div class="status-title">สไลด์ {item['slide']} • {item['topic']}</div>
              <div class="status-val">{item['value']}</div>
              {badge}
            </div>
            """,
            unsafe_allow_html=True,
        )

# ---------------------------------------------------------------------------
# Detailed Preview Tabs
# ---------------------------------------------------------------------------
tab1, tab2, tab3 = st.tabs(["📈 01 Product/Day", "🗂️ 02–06 หมวดงานหลัก", "💰 07–09 ชดเชย / SLA / Team"])

with tab1:
    pd_data = report["product_day"]
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("รวม 3 ประเภท", f"{pd_data['total']:,}", f"{'-' if pd_data['mom']['direction']=='down' else '+'}{pd_data['mom']['pct_text']}")
    m2.metric("งานเดือนก่อนหน้า", f"{pd_data['prev_work']:,}")
    m3.metric("งานเดือนปัจจุบัน", f"{pd_data['curr_work']:,}")
    m4.metric("เฉลี่ย / Min / Max ต่อวัน", f"{pd_data['avg_day']:,}", f"Min {pd_data['min_day']} / Max {pd_data['max_day']}")

    c_left, c_right = st.columns([2, 1])
    with c_left:
        st.markdown(f"**จำนวนรายการรายวัน ({report['month_full']})**")
        daily_df = pd.DataFrame(
            {"วันที่": list(range(1, len(pd_data["daily"]) + 1)), "จำนวนรายการ": pd_data["daily"]}
        ).set_index("วันที่")
        st.bar_chart(daily_df, color="#429ED4")
    with c_right:
        st.markdown("**เปรียบเทียบย้อนหลัง 3 เดือน**")
        m3_df = pd.DataFrame(
            {"เดือน": report["three_months_short"], "จำนวนรายการ": pd_data["three_months"]}
        ).set_index("เดือน")
        st.bar_chart(m3_df, color="#12B2A0")

with tab2:
    c1, c2 = st.columns(2)
    with c1:
        st.markdown(f"##### 02 Class ไม่ตรง — รวม {report['class_err']['total']:,} เคส")
        df_r = pd.DataFrame(report["class_err"]["r2_r7"], columns=["ประเภท R2–R7", "จำนวน"])
        st.dataframe(df_r, hide_index=True, use_container_width=True)
        st.caption(
            f"Non-Member: {report['class_err']['non_member']:,} ({report['class_err']['non_member_pct']:.1f}%)  |  "
            f"Member: {report['class_err']['member']:,} ({report['class_err']['member_pct']:.1f}%)"
        )
    with c2:
        st.markdown(f"##### 03 HQ สูญหาย — รวม {report['hq']['total']:,} เคส")
        df_hq = pd.DataFrame(
            {
                "เดือน": report["three_months_short"],
                "พบในระบบ": report["hq"]["found"],
                "ไม่พบในระบบ": report["hq"]["not_found"],
                "รวม": report["hq"]["totals"],
            }
        )
        st.dataframe(df_hq, hide_index=True, use_container_width=True)

        st.markdown(f"##### 04 รถยกเว้น — รวม {report['exempt']['total']:,} เคส")
        df_ex = pd.DataFrame(report["exempt"]["items"], columns=["หน่วยงาน", "จำนวน"])
        st.dataframe(df_ex, hide_index=True, use_container_width=True)

    c3, c4 = st.columns(2)
    with c3:
        st.markdown(f"##### 05 Dispute — รวม {report['dispute']['total']:,} เคส")
        df_dp = pd.DataFrame(
            {
                "เดือน": report["three_months_short"],
                "Dispute (ปกติ)": report["dispute"]["normal"],
                "Dispute (ยกเว้น)": report["dispute"]["exempt"],
                "รวม": report["dispute"]["totals"],
            }
        )
        st.dataframe(df_dp, hide_index=True, use_container_width=True)
    with c4:
        st.markdown(f"##### 06 TXN Manual — รวม {report['txn_manual']['total']:,} เคส")
        df_tm = pd.DataFrame(
            {
                "เดือน": report["three_months_short"],
                "รถสูญหาย": report["txn_manual"]["lost"],
                "อนุมัติผิด": report["txn_manual"]["wrong"],
                "รถลากจูง": report["txn_manual"]["tow"],
                "รวม": report["txn_manual"]["totals"],
            }
        )
        st.dataframe(df_tm, hide_index=True, use_container_width=True)

with tab3:
    comp = report["compensation"]
    st.markdown("##### 07 ชดเชยส่วนต่าง (รายเดือน)")
    thai_m = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]
    df_comp = pd.DataFrame(
        {
            "เดือน": thai_m,
            "ณ เดือนตรวจสอบ": comp["months_curr"],
            "ย้อนหลัง": comp["months_back"],
        }
    )
    st.dataframe(df_comp, hide_index=True, use_container_width=True)

    st.markdown("##### 08 SLA ประจำเดือน")
    s1, s2, s3 = st.columns(3)
    s1.metric("ภายใน 24 ชม. (Pass)", f"{report['sla']['pass']} วัน")
    s2.metric("เกิน 24 ชม. (Not Pass)", f"{report['sla']['fail']} วัน")
    s3.metric("รวมค่าปรับ", f"{report['sla']['fine']:,.0f} บาท" if report["sla"]["fine"] > 0 else "—")

    st.markdown("##### 09 Performance Team")
    if report["team"]:
        df_team = pd.DataFrame(report["team"]).rename(
            columns={
                "name": "เจ้าหน้าที่",
                "class_err": "Class ไม่ตรง",
                "hq": "สูญหาย",
                "exempt": "ยกเว้น",
                "txn_manual": "TXN Manual",
                "disp_price": "Dispute ปรับราคา",
                "disp_exempt": "Dispute ยกเว้น",
                "disp_fine": "Dispute พินัย",
                "total": "รวม",
                "work_days": "วันทำงาน",
                "avg_day": "เฉลี่ย/วัน",
            }
        )
        st.dataframe(df_team, hide_index=True, use_container_width=True)
    else:
        st.info("ยังไม่มีข้อมูล Performance Team ในเดือนนี้")