import pandas as pd
import streamlit as st

st.set_page_config(page_title="ตัวกรองข้อมูลสาขา", layout="wide")
st.title("วิเคราะห์ข้อมูลตามปีและที่ทำการไปรษณีย์")

uploaded_file = st.file_uploader("อัปโหลดไฟล์ Excel (.xlsx) หรือ CSV", type=["xlsx", "csv"])
if uploaded_file is None:
    st.info("กรุณาอัปโหลดไฟล์ที่มีคอลัมน์ date และ post_office")
    st.stop()

if uploaded_file.name.endswith(".csv"):
    df = pd.read_csv(uploaded_file)
else:
    df = pd.read_excel(uploaded_file)

# ทำความสะอาดชื่อคอลัมน์และข้อความเบื้องต้น
df.columns = df.columns.str.strip()
df["year"] = pd.to_datetime(df["date"], errors="coerce").dt.year
df["post_office"] = df["post_office"].astype(str).str.strip()

def filter_data(data: pd.DataFrame, years: list, offices: list) -> pd.DataFrame:
    out = data.copy()
    if years:
        out = out[out["year"].isin(years)]
    if offices:
        out = out[out["post_office"].isin(offices)]
    return out

year_options = sorted(df["year"].dropna().unique().astype(int).tolist())
office_options = sorted(df["post_office"].dropna().unique().tolist())

selected_years = st.multiselect("เลือกปี", year_options, default=year_options[-1:] if year_options else [])
selected_offices = st.multiselect("เลือกที่ทำการไปรษณีย์", office_options)

filtered_df = filter_data(df, selected_years, selected_offices)

st.write(f"พบข้อมูล {len(filtered_df)} แถว")
st.dataframe(filtered_df, use_container_width=True)
