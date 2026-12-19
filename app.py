import pandas as pd
import streamlit as st

st.set_page_config(page_title="วิเคราะห์รายได้-รายจ่าย ปณ.", layout="wide")
st.title("วิเคราะห์รายได้-รายจ่าย ที่ทำการไปรษณีย์")

uploaded_file = st.file_uploader("อัปโหลดไฟล์ Excel (.xlsx) หรือ CSV", type=["xlsx", "csv"])
if uploaded_file is None:
    st.info("กรุณาอัปโหลดไฟล์ที่มีคอลัมน์: ลำดับ, รหัสไปรษณีย์, ที่ทำการ, รายได้, รายจ่าย")
    st.stop()

if uploaded_file.name.endswith(".csv"):
    df = pd.read_csv(uploaded_file)
else:
    # ตรวจหาแถวหัวตารางอัตโนมัติ (รองรับกรณีมีแถวว่างด้านบนแบบไฟล์ ปณ.)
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

# ตัวกรองปี (แสดงเฉพาะเมื่อไฟล์มีคอลัมน์ปีหรือวันที่)
year_cols = [c for c in df.columns if "ปี" in c or "date" in c.lower() or "วันที่" in c]
filtered = df.copy()

if year_cols:
    year_col = year_cols[0]
    parsed = pd.to_datetime(filtered[year_col], errors="coerce").dt.year
    years = parsed.fillna(pd.to_numeric(filtered[year_col], errors="coerce"))
    year_options = sorted(years.dropna().astype(int).unique().tolist())
    selected_years = st.multiselect("เลือกปี", year_options, default=year_options)
    if selected_years:
        filtered = filtered[years.isin(selected_years)]

# ตัวกรองที่ทำการไปรษณีย์
if "ที่ทำการ" in filtered.columns:
    office_options = sorted(filtered["ที่ทำการ"].dropna().unique().tolist())
    selected_offices = st.multiselect("เลือกที่ทำการไปรษณีย์", office_options)
    if selected_offices:
        filtered = filtered[filtered["ที่ทำการ"].isin(selected_offices)]

# สรุปตัวเลขหลัก
c1, c2, c3 = st.columns(3)
c1.metric("รายได้รวม", f"{filtered['รายได้'].sum():,.0f}" if "รายได้" in filtered else "-")
c2.metric("รายจ่ายรวม", f"{filtered['รายจ่าย'].sum():,.0f}" if "รายจ่าย" in filtered else "-")
c3.metric("กำไรสุทธิรวม", f"{filtered['กำไรสุทธิ'].sum():,.0f}" if "กำไรสุทธิ" in filtered else "-")

st.dataframe(filtered, use_container_width=True)

if {"ที่ทำการ", "รายได้", "รายจ่าย"}.issubset(filtered.columns):
    chart_df = filtered.set_index("ที่ทำการ")[["รายได้", "รายจ่าย"]]
    st.bar_chart(chart_df)
