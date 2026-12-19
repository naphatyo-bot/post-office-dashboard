import pandas as pd
import streamlit as st

st.set_page_config(page_title="วิเคราะห์รายได้-รายจ่าย ปณ.", layout="wide")

# แต่งสีการ์ด KPI และสไตล์หน้าเว็บ
st.markdown(
    """
    <style>
    .kpi-card {
        background: #ffffff;
        border: 1px solid #e6e9ef;
        border-radius: 12px;
        padding: 16px 18px;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.05);
    }
    .kpi-blue { border-left: 6px solid #2563eb; }
    .kpi-amber { border-left: 6px solid #d97706; }
    .kpi-green { border-left: 6px solid #059669; }
    .kpi-red { border-left: 6px solid #dc2626; }
    .kpi-label { font-size: 0.9rem; color: #475569; margin-bottom: 4px; }
    .kpi-value { font-size: 1.75rem; font-weight: 700; color: #0f172a; line-height: 1.2; }
    .kpi-sub { font-size: 0.85rem; margin-top: 6px; color: #64748b; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("วิเคราะห์รายได้-รายจ่าย ที่ทำการไปรษณีย์")
st.caption("เปรียบเทียบผลต่างเป็น % พร้อมไฮไลต์สีตามสถานะกำไร/ขาดทุน")

uploaded_file = st.file_uploader("อัปโหลดไฟล์ Excel (.xlsx) หรือ CSV", type=["xlsx", "csv"])
if uploaded_file is None:
    st.info("กรุณาอัปโหลดไฟล์ที่มีคอลัมน์: ลำดับ, รหัสไปรษณีย์, ที่ทำการ, รายได้, รายจ่าย")
    st.stop()

if uploaded_file.name.endswith(".csv"):
    df = pd.read_csv(uploaded_file)
else:
    preview = pd.read_excel(uploaded_file, header=None, nrows=5)
    header_row = 0
    for idx, row in preview.iterrows():
        text = " ".join(row.dropna().astype(str))
        if "ที่ทำการ" in text and "รายได้" in text:
            header_row = idx
            break
    uploaded_file.seek(0)
    df = pd.read_excel(uploaded_file, header=header_row)

df.columns = df.columns.astype(str).str.strip()
df = df.dropna(how="all")

for col in ["รหัสไปรษณีย์", "รายได้", "รายจ่าย"]:
    if col in df.columns:
        df[col] = pd.to_numeric(df[col], errors="coerce")

if "ที่ทำการ" in df.columns:
    df["ที่ทำการ"] = df["ที่ทำการ"].astype(str).str.strip()

if {"รายได้", "รายจ่าย"}.issubset(df.columns):
    df["กำไรสุทธิ"] = df["รายได้"] - df["รายจ่าย"]
    df["% ส่วนต่าง"] = df.apply(
        lambda r: (r["กำไรสุทธิ"] / r["รายได้"] * 100) if pd.notna(r["รายได้"]) and r["รายได้"] != 0 else 0.0,
        axis=1,
    )
    df["% รายจ่าย/รายได้"] = df.apply(
        lambda r: (r["รายจ่าย"] / r["รายได้"] * 100) if pd.notna(r["รายได้"]) and r["รายได้"] != 0 else 0.0,
        axis=1,
    )

# ตัวกรอง
col_f1, col_f2 = st.columns([2, 1])
filtered = df.copy()
if "ที่ทำการ" in filtered.columns:
    office_options = sorted(filtered["ที่ทำการ"].dropna().unique().tolist())
    with col_f1:
        selected_offices = st.multiselect("เลือกที่ทำการไปรษณีย์", office_options)
    with col_f2:
        sort_by = st.selectbox(
            "เรียงลำดับตาม",
            ["% ส่วนต่าง (มาก → น้อย)", "% ส่วนต่าง (น้อย → มาก)", "รายได้ (มาก → น้อย)", "ลำดับเดิม"],
        )
    if selected_offices:
        filtered = filtered[filtered["ที่ทำการ"].isin(selected_offices)]

    if "% ส่วนต่าง" in filtered.columns:
        if sort_by == "% ส่วนต่าง (มาก → น้อย)":
            filtered = filtered.sort_values("% ส่วนต่าง", ascending=False)
        elif sort_by == "% ส่วนต่าง (น้อย → มาก)":
            filtered = filtered.sort_values("% ส่วนต่าง", ascending=True)
        elif sort_by == "รายได้ (มาก → น้อย)" and "รายได้" in filtered.columns:
            filtered = filtered.sort_values("รายได้", ascending=False)

# การ์ด KPI มีสี
total_rev = filtered["รายได้"].sum() if "รายได้" in filtered else 0
total_exp = filtered["รายจ่าย"].sum() if "รายจ่าย" in filtered else 0
total_profit = filtered["กำไรสุทธิ"].sum() if "กำไรสุทธิ" in filtered else 0
total_margin = (total_profit / total_rev * 100) if total_rev != 0 else 0
profit_cls = "kpi-green" if total_profit >= 0 else "kpi-red"

c1, c2, c3, c4 = st.columns(4)
c1.markdown(f'<div class="kpi-card kpi-blue"><div class="kpi-label">รายได้รวม</div><div class="kpi-value">{total_rev:,.0f}</div><div class="kpi-sub">บาท</div></div>', unsafe_allow_html=True)
c2.markdown(f'<div class="kpi-card kpi-amber"><div class="kpi-label">รายจ่ายรวม</div><div class="kpi-value">{total_exp:,.0f}</div><div class="kpi-sub">บาท</div></div>', unsafe_allow_html=True)
c3.markdown(f'<div class="kpi-card {profit_cls}"><div class="kpi-label">กำไรสุทธิรวม</div><div class="kpi-value">{total_profit:,.0f}</div><div class="kpi-sub">รายได้ − รายจ่าย</div></div>', unsafe_allow_html=True)
c4.markdown(f'<div class="kpi-card {profit_cls}"><div class="kpi-label">% ส่วนต่างภาพรวม</div><div class="kpi-value">{total_margin:+.2f}%</div><div class="kpi-sub">เทียบกับรายได้รวม</div></div>', unsafe_allow_html=True)

st.write("")

# แจ้งเตือนสาขาที่ติดลบ
if {"ที่ทำการ", "กำไรสุทธิ"}.issubset(filtered.columns):
    loss_offices = filtered[filtered["กำไรสุทธิ"] < 0]["ที่ทำการ"].tolist()
    if loss_offices:
        st.error(f"สาขาที่รายจ่ายสูงกว่ารายได้ (ติดลบ): {', '.join(loss_offices)}")

# แท็บแสดงผล
tab1, tab2, tab3 = st.tabs(["ตารางระบายสี % ส่วนต่าง", "กราฟ % ส่วนต่างรายสาขา", "เปรียบเทียบรายได้ vs รายจ่าย"])

def color_margin(val):
    if pd.isna(val):
        return ""
    if val < 0:
        return "background-color: #fee2e2; color: #991b1b; font-weight: 700;"
    if val < 20:
        return "background-color: #fef3c7; color: #92400e; font-weight: 600;"
    return "background-color: #dcfce7; color: #166534; font-weight: 600;"

with tab1:
    styled = filtered.style.format(
        {
            "รายได้": "{:,.0f}",
            "รายจ่าย": "{:,.0f}",
            "กำไรสุทธิ": "{:+,.0f}",
            "% ส่วนต่าง": "{:+.2f}%",
            "% รายจ่าย/รายได้": "{:.2f}%",
        }
    )
    if "% ส่วนต่าง" in filtered.columns:
        styled = styled.map(color_margin, subset=["% ส่วนต่าง"])
    st.dataframe(styled, use_container_width=True, hide_index=True)

with tab2:
    if {"ที่ทำการ", "% ส่วนต่าง"}.issubset(filtered.columns):
        margin_chart = filtered.set_index("ที่ทำการ")[["% ส่วนต่าง"]]
        st.bar_chart(margin_chart, color="#059669")

with tab3:
    if {"ที่ทำการ", "รายได้", "รายจ่าย"}.issubset(filtered.columns):
        comp_chart = filtered.set_index("ที่ทำการ")[["รายได้", "รายจ่าย"]]
        st.bar_chart(comp_chart)

# ปุ่มดาวน์โหลด CSV ที่คำนวณ % ส่วนต่างแล้ว
csv_data = filtered.to_csv(index=False).encode("utf-8-sig")
st.download_button(
    label="ดาวน์โหลดตารางพร้อม % ส่วนต่าง (CSV)",
    data=csv_data,
    file_name="สรุปรายได้_รายจ่าย_ส่วนต่าง.csv",
    mime="text/csv",
)
