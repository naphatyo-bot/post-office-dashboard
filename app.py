import hmac
from io import BytesIO
from pathlib import Path
import altair as alt
import pandas as pd
import streamlit as st

st.set_page_config(page_title="ระบบวิเคราะห์รายได้-รายจ่าย ปณ.", layout="wide")

DATA_DIR = Path("data")
DATA_DIR.mkdir(exist_ok=True)
SHARED_DATA_FILE = DATA_DIR / "latest_data.xlsx"

# สไตล์ฟอนต์ทันสมัย ขนาดกระชับ การ์ดล็อกอิน และการ์ด KPI
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Thai:wght@400;500;600;700&display=swap');

    :root {
        --font-thai: 'IBM Plex Sans Thai', 'Noto Sans Thai', 'Segoe UI', system-ui, -apple-system, sans-serif;
    }

    html, body, .stApp, [data-testid="stAppViewContainer"], .stMarkdown, p, label, input, button {
        font-family: var(--font-thai) !important;
    }

    .block-container {
        padding-top: 1.5rem !important;
        padding-bottom: 2.5rem !important;
    }

    h1, [data-testid="stHeading"] h1 {
        font-size: 1.35rem !important;
        font-weight: 700 !important;
        line-height: 1.3 !important;
        letter-spacing: -0.01em !important;
        color: #0f172a !important;
        margin-bottom: 0.25rem !important;
    }

    [data-testid="stCaptionContainer"], .stCaption {
        font-size: 0.8rem !important;
        color: #64748b !important;
        line-height: 1.45 !important;
    }

    /* การ์ดล็อกอินแบบกระชับอยู่ตรงกลาง */
    .login-header {
        max-width: 520px;
        margin: 1.5rem auto 0.75rem auto;
    }
    .login-header .login-title {
        font-size: 1.35rem;
        font-weight: 700;
        color: #0f172a;
        letter-spacing: -0.01em;
        margin-bottom: 4px;
    }
    .login-header .login-sub {
        font-size: 0.8rem;
        color: #64748b;
        line-height: 1.45;
    }

    [data-testid="stForm"] {
        max-width: 520px !important;
        margin: 0 auto !important;
        background: #ffffff !important;
        border: 1px solid #e2e8f0 !important;
        border-radius: 12px !important;
        padding: 1.25rem 1.35rem !important;
        box-shadow: 0 4px 16px rgba(15, 23, 42, 0.04) !important;
    }

    .stTextInput input {
        font-size: 0.875rem !important;
        padding: 0.45rem 0.7rem !important;
        border-radius: 8px !important;
    }

    .stTextInput label {
        font-size: 0.82rem !important;
        font-weight: 500 !important;
        color: #334155 !important;
    }

    .stButton > button, .stDownloadButton > button, [data-testid="stFormSubmitButton"] > button {
        font-size: 0.85rem !important;
        font-weight: 600 !important;
        border-radius: 8px !important;
        padding: 0.4rem 0.95rem !important;
    }

    /* การ์ด KPI */
    .kpi-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 10px;
        padding: 12px 14px;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
    }
    .kpi-blue { border-left: 4px solid #2563eb; }
    .kpi-amber { border-left: 4px solid #d97706; }
    .kpi-green { border-left: 4px solid #059669; }
    .kpi-red { border-left: 4px solid #dc2626; }
    .kpi-label { font-size: 0.78rem; color: #64748b; margin-bottom: 2px; }
    .kpi-value { font-size: 1.3rem; font-weight: 700; color: #0f172a; line-height: 1.25; }
    .kpi-sub { font-size: 0.74rem; margin-top: 4px; color: #94a3b8; }

    [data-testid="stDataFrame"] {
        font-size: 0.84rem !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def normalize_code_series(series: pd.Series) -> pd.Series:
    """แปลงรหัสไปรษณีย์/รหัสจังหวัดให้เป็นสตริงสะอาด กันเลขศูนย์นำหน้าหายและทศนิยม .0"""
    raw = series.astype(str).str.strip()
    num = pd.to_numeric(series, errors="coerce")
    num_str = num.fillna(-1).astype("int64").astype(str)
    cleaned = raw.where(raw.str.fullmatch(r"\d{5}"), num_str)
    return cleaned.where(cleaned != "-1", "")


def load_dataframe_from_source(source, is_csv: bool = False) -> pd.DataFrame:
    if is_csv:
        if hasattr(source, "seek"):
            source.seek(0)
        df = pd.read_csv(source)
    else:
        if hasattr(source, "seek"):
            source.seek(0)
        preview = pd.read_excel(source, header=None, nrows=6)
        header_row = 0
        for idx, row in preview.iterrows():
            text = " ".join(row.dropna().astype(str))
            if "ที่ทำการ" in text and "รายได้" in text:
                header_row = idx
                break
        if hasattr(source, "seek"):
            source.seek(0)
        df = pd.read_excel(source, header=header_row)

    df.columns = df.columns.astype(str).str.strip()
    df = df.dropna(how="all")

    if "รหัสไปรษณีย์" in df.columns:
        df["_zip"] = normalize_code_series(df["รหัสไปรษณีย์"])
    if "รหัสจังหวัด" in df.columns:
        df["_prov"] = normalize_code_series(df["รหัสจังหวัด"])

    for col in ["รายได้", "รายจ่าย"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    if "ที่ทำการ" in df.columns:
        df["ที่ทำการ"] = df["ที่ทำการ"].astype(str).str.strip()

    if {"รายได้", "รายจ่าย"}.issubset(df.columns):
        df["กำไรสุทธิ"] = df["รายได้"] - df["รายจ่าย"]
        df["% ส่วนต่าง"] = df.apply(
            lambda r: (r["กำไรสุทธิ"] / r["รายได้"] * 100)
            if pd.notna(r["รายได้"]) and r["รายได้"] != 0
            else 0.0,
            axis=1,
        )
        df["% รายจ่าย/รายได้"] = df.apply(
            lambda r: (r["รายจ่าย"] / r["รายได้"] * 100)
            if pd.notna(r["รายได้"]) and r["รายได้"] != 0
            else 0.0,
            axis=1,
        )
    return df


def to_excel_bytes(dataframe: pd.DataFrame, sheet_name: str = "สรุปข้อมูล") -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        dataframe.to_excel(writer, index=False, sheet_name=sheet_name)
    return output.getvalue()


def get_admin_password() -> str:
    if "ADMIN_PASSWORD" in st.secrets:
        return str(st.secrets["ADMIN_PASSWORD"])
    return "1234"


def login_screen() -> dict | None:
    st.markdown(
        """
        <div class="login-header">
            <div class="login-title">เข้าสู่ระบบวิเคราะห์รายได้-รายจ่าย ที่ทำการไปรษณีย์</div>
            <div class="login-sub">
                ผู้ดูแล: admin / 1234 | จังหวัดหรือสาขา: ใช้รหัสไปรษณีย์เป็นทั้งชื่อผู้ใช้และรหัสผ่าน
                (เช่น 46000 / 46000 หรือ 46110 / 46110)
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    with st.form("login_form"):
        username = st.text_input("ชื่อผู้ใช้ (Username)").strip()
        password = st.text_input("รหัสผ่าน (Password)", type="password").strip()
        submitted = st.form_submit_button("เข้าสู่ระบบ")

    if not submitted:
        return None

    if not username or not password:
        st.error("กรุณากรอกชื่อผู้ใช้และรหัสผ่าน")
        return None

    if username.lower() == "admin":
        if hmac.compare_digest(password, get_admin_password()):
            return {"role": "admin", "code": None, "username": "admin"}
        st.error("รหัสผ่านผู้ดูแลไม่ถูกต้อง")
        return None

    if username == password:
        return {"role": "office", "code": username, "username": username}

    st.error("รหัสผ่านไม่ถูกต้อง (สำหรับจังหวัด/สาขา ให้ใช้รหัสเดียวกับชื่อผู้ใช้)")
    return None


# ---------------- ตรวจสถานะล็อกอิน ----------------
if "auth_user" not in st.session_state:
    st.session_state.auth_user = None

if st.session_state.auth_user is None:
    logged = login_screen()
    if logged is None:
        st.stop()
    st.session_state.auth_user = logged
    st.rerun()

auth_user = st.session_state.auth_user
is_admin = auth_user["role"] == "admin"

with st.sidebar:
    st.write(f"ผู้ใช้: **{auth_user['username']}**")
    role_label = (
        "ผู้ดูแลระบบ (อัปโหลดได้ + เห็นทั้งหมด)"
        if is_admin
        else f"โหมดดูอย่างเดียว (รหัส {auth_user['code']})"
    )
    st.write(role_label)
    if st.button("ออกจากระบบ"):
        st.session_state.auth_user = None
        st.rerun()

# ---------------- ส่วนหัว ----------------
st.title("วิเคราะห์รายได้-รายจ่าย ที่ทำการไปรษณีย์")
st.caption("เปรียบเทียบผลต่างเป็น % พร้อมระบายสีตามสถานะ และแยกสิทธิ์ตามรหัสจังหวัด/สาขาย่อย")

# ---------------- อัปโหลดไฟล์ (เฉพาะ admin เท่านั้น) ----------------
if "shared_df" not in st.session_state:
    st.session_state.shared_df = None
if "last_uploaded_sig" not in st.session_state:
    st.session_state.last_uploaded_sig = None

if is_admin:
    with st.expander(
        "อัปเดตไฟล์ข้อมูลกลาง (เฉพาะผู้ดูแลระบบ)",
        expanded=(not SHARED_DATA_FILE.exists() and st.session_state.shared_df is None),
    ):
        uploaded_file = st.file_uploader(
            "อัปโหลดไฟล์ Excel (.xlsx) หรือ CSV เพื่ออัปเดตข้อมูลให้ทุกจังหวัดและสาขา",
            type=["xlsx", "csv"],
            key="admin_shared_uploader",
        )
        if uploaded_file is not None:
            sig = f"{uploaded_file.name}:{uploaded_file.size}"
            try:
                is_csv = uploaded_file.name.lower().endswith(".csv")
                preview_df = load_dataframe_from_source(uploaded_file, is_csv=is_csv)
                export_cols = [c for c in preview_df.columns if c not in {"_zip", "_prov"}]
                excel_payload = to_excel_bytes(preview_df[export_cols], sheet_name="ข้อมูลกลาง")

                try:
                    SHARED_DATA_FILE.write_bytes(excel_payload)
                except Exception as disk_err:
                    st.warning(f"บันทึกไฟล์ลงดิสก์ไม่สำเร็จ (ใช้งานในหน่วยความจำชั่วคราว): {disk_err}")

                st.session_state.shared_df = preview_df.copy()
                if st.session_state.last_uploaded_sig != sig:
                    st.session_state.last_uploaded_sig = sig
                st.success(f"อัปเดตไฟล์ข้อมูลกลางเรียบร้อยแล้ว ({len(preview_df)} แถว)")
            except Exception as e:
                st.error(f"อ่านหรือบันทึกไฟล์ไม่สำเร็จ: {e}")

if st.session_state.shared_df is not None:
    df = st.session_state.shared_df.copy()
elif SHARED_DATA_FILE.exists():
    df = load_dataframe_from_source(SHARED_DATA_FILE, is_csv=False)
    st.session_state.shared_df = df.copy()
else:
    if is_admin:
        st.info("ยังไม่มีไฟล์ข้อมูลกลางในระบบ กรุณาอัปโหลดไฟล์ Excel หรือ CSV ด้านบน")
    else:
        st.warning("ยังไม่มีข้อมูลในระบบ กรุณาติดต่อผู้ดูแลระบบ (admin) เพื่ออัปโหลดไฟล์")
    st.stop()

# ---------------- กรองสิทธิ์ตามผู้ใช้ ----------------
filtered = df.copy()
code = auth_user["code"]

if is_admin:
    col_f1, col_f2, col_f3 = st.columns([1.2, 1.8, 1])
    if "_prov" in filtered.columns:
        prov_opts = sorted([p for p in filtered["_prov"].dropna().unique().tolist() if p])
        with col_f1:
            sel_prov = st.multiselect("กรองรหัสจังหวัด", prov_opts)
        if sel_prov:
            filtered = filtered[filtered["_prov"].isin(sel_prov)]
    if "ที่ทำการ" in filtered.columns:
        office_opts = sorted(filtered["ที่ทำการ"].dropna().unique().tolist())
        with col_f2:
            sel_offices = st.multiselect("กรองที่ทำการไปรษณีย์", office_opts)
        if sel_offices:
            filtered = filtered[filtered["ที่ทำการ"].isin(sel_offices)]
    with col_f3:
        sort_by = st.selectbox(
            "เรียงลำดับ",
            ["% ส่วนต่าง (มาก → น้อย)", "% ส่วนต่าง (น้อย → มาก)", "รายได้ (มาก → น้อย)", "ลำดับเดิม"],
        )
else:
    has_zip = "_zip" in filtered.columns
    has_prov = "_prov" in filtered.columns
    is_province_code = code.endswith("000") and len(code) == 5
    prefix_2 = code[:2] if is_province_code else None

    if has_prov and (filtered["_prov"] == code).any():
        filtered = filtered[filtered["_prov"] == code]
        st.info(f"สิทธิ์ระดับจังหวัด ({code}): ดูได้อย่างเดียว — แสดงทุกสาขาย่อยในสังกัด")
        if "ที่ทำการ" in filtered.columns:
            sub_opts = sorted(filtered["ที่ทำการ"].dropna().unique().tolist())
            pick = st.multiselect("เลือกเจาะดูสาขาย่อย (เว้นว่าง = ทั้งจังหวัด)", sub_opts)
            if pick:
                filtered = filtered[filtered["ที่ทำการ"].isin(pick)]
    elif is_province_code and has_zip and filtered["_zip"].str.startswith(prefix_2).any():
        filtered = filtered[filtered["_zip"].str.startswith(prefix_2)]
        st.info(f"สิทธิ์ระดับจังหวัด ({code}, เทียบหมวด {prefix_2}xxx): ดูได้อย่างเดียว — แสดงทุกสาขาย่อยในกลุ่ม")
        if "ที่ทำการ" in filtered.columns:
            sub_opts = sorted(filtered["ที่ทำการ"].dropna().unique().tolist())
            pick = st.multiselect("เลือกเจาะดูสาขาย่อย (เว้นว่าง = ทั้งกลุ่ม)", sub_opts)
            if pick:
                filtered = filtered[filtered["ที่ทำการ"].isin(pick)]
    elif has_zip and (filtered["_zip"] == code).any():
        filtered = filtered[filtered["_zip"] == code]
        st.info(f"สิทธิ์ระดับสาขา ({code}): ดูได้อย่างเดียว — แสดงเฉพาะข้อมูลของสาขานี้")
    else:
        st.warning(f"ไม่พบข้อมูลที่ตรงกับรหัส {code} ในไฟล์ข้อมูลกลาง")
        st.stop()

    sort_by = st.selectbox(
        "เรียงลำดับ",
        ["% ส่วนต่าง (มาก → น้อย)", "% ส่วนต่าง (น้อย → มาก)", "รายได้ (มาก → น้อย)", "ลำดับเดิม"],
    )

if "% ส่วนต่าง" in filtered.columns:
    if sort_by == "% ส่วนต่าง (มาก → น้อย)":
        filtered = filtered.sort_values("% ส่วนต่าง", ascending=False)
    elif sort_by == "% ส่วนต่าง (น้อย → มาก)":
        filtered = filtered.sort_values("% ส่วนต่าง", ascending=True)
    elif sort_by == "รายได้ (มาก → น้อย)" and "รายได้" in filtered.columns:
        filtered = filtered.sort_values("รายได้", ascending=False)

# ---------------- การ์ด KPI ----------------
total_rev = filtered["รายได้"].sum() if "รายได้" in filtered else 0
total_exp = filtered["รายจ่าย"].sum() if "รายจ่าย" in filtered else 0
total_profit = filtered["กำไรสุทธิ"].sum() if "กำไรสุทธิ" in filtered else 0
total_margin = (total_profit / total_rev * 100) if total_rev != 0 else 0
profit_cls = "kpi-green" if total_profit >= 0 else "kpi-red"

c1, c2, c3, c4 = st.columns(4)
c1.markdown(
    f'<div class="kpi-card kpi-blue"><div class="kpi-label">รายได้รวม</div>'
    f'<div class="kpi-value">{total_rev:,.0f}</div><div class="kpi-sub">บาท</div></div>',
    unsafe_allow_html=True,
)
c2.markdown(
    f'<div class="kpi-card kpi-amber"><div class="kpi-label">รายจ่ายรวม</div>'
    f'<div class="kpi-value">{total_exp:,.0f}</div><div class="kpi-sub">บาท</div></div>',
    unsafe_allow_html=True,
)
c3.markdown(
    f'<div class="kpi-card {profit_cls}"><div class="kpi-label">กำไรสุทธิรวม</div>'
    f'<div class="kpi-value">{total_profit:,.0f}</div><div class="kpi-sub">รายได้ − รายจ่าย</div></div>',
    unsafe_allow_html=True,
)
c4.markdown(
    f'<div class="kpi-card {profit_cls}"><div class="kpi-label">% ส่วนต่างภาพรวม</div>'
    f'<div class="kpi-value">{total_margin:+.2f}%</div><div class="kpi-sub">เทียบกับรายได้รวม</div></div>',
    unsafe_allow_html=True,
)

st.write("")

if {"ที่ทำการ", "กำไรสุทธิ"}.issubset(filtered.columns):
    loss_offices = filtered[filtered["กำไรสุทธิ"] < 0]["ที่ทำการ"].tolist()
    if loss_offices:
        st.error(f"สาขาที่ติดลบ: {', '.join(loss_offices)}")

# ---------------- แท็บแสดงผล ----------------
def color_margin(val):
    if pd.isna(val):
        return ""
    if val < 0:
        return "background-color: #fee2e2; color: #991b1b; font-weight: 700;"
    if val < 20:
        return "background-color: #fef3c7; color: #92400e; font-weight: 600;"
    return "background-color: #dcfce7; color: #166534; font-weight: 600;"


display_cols = [c for c in filtered.columns if c not in {"_zip", "_prov"}]

tab1, tab2, tab3, tab4 = st.tabs([
    "ตารางระบายสี % ส่วนต่าง",
    "กราฟ % ส่วนต่าง (แนวนอน)",
    "เปรียบเทียบรายได้ vs รายจ่าย (แนวนอน)",
    "กราฟเส้น % ส่วนต่าง",
])

with tab1:
    fmt = {}
    for col, pattern in [
        ("รายได้", "{:,.0f}"),
        ("รายจ่าย", "{:,.0f}"),
        ("กำไรสุทธิ", "{:+,.0f}"),
        ("% ส่วนต่าง", "{:+.2f}%"),
        ("% รายจ่าย/รายได้", "{:.2f}%"),
    ]:
        if col in display_cols:
            fmt[col] = pattern

    styled = filtered[display_cols].style.format(fmt)
    if "% ส่วนต่าง" in display_cols:
        styled = styled.map(color_margin, subset=["% ส่วนต่าง"])
    st.dataframe(styled, use_container_width=True, hide_index=True)

with tab2:
    if {"ที่ทำการ", "% ส่วนต่าง"}.issubset(filtered.columns):
        chart_df = filtered[["ที่ทำการ", "% ส่วนต่าง"]].copy()
        chart_df["สถานะ"] = chart_df["% ส่วนต่าง"].apply(
            lambda v: "ติดลบ (<0%)" if v < 0 else ("เฝ้าระวัง (<20%)" if v < 20 else "ดี (>=20%)")
        )
        chart_height = max(320, len(chart_df) * 32)

        bars = (
            alt.Chart(chart_df)
            .mark_bar(cornerRadiusEnd=4)
            .encode(
                y=alt.Y(
                    "ที่ทำการ:N",
                    sort=alt.EncodingSortField(field="% ส่วนต่าง", order="descending"),
                    title="ที่ทำการ",
                    axis=alt.Axis(
                        labelFont="IBM Plex Sans Thai, Noto Sans Thai, sans-serif",
                        labelFontSize=12,
                        labelFontWeight=700,
                        labelColor="#0f172a",
                        labelLimit=200,
                    ),
                ),
                x=alt.X("% ส่วนต่าง:Q", title="% ส่วนต่าง"),
                color=alt.Color(
                    "สถานะ:N",
                    scale=alt.Scale(
                        domain=["ติดลบ (<0%)", "เฝ้าระวัง (<20%)", "ดี (>=20%)"],
                        range=["#dc2626", "#d97706", "#059669"],
                    ),
                    legend=alt.Legend(title="ระดับ % ส่วนต่าง"),
                ),
                tooltip=["ที่ทำการ", alt.Tooltip("% ส่วนต่าง:Q", format="+.2f"), "สถานะ"],
            )
            .properties(height=chart_height)
        )
        zero_rule = (
            alt.Chart(pd.DataFrame({"x": [0]}))
            .mark_rule(color="#64748b", strokeDash=[4, 4])
            .encode(x="x:Q")
        )
        st.altair_chart(bars + zero_rule, use_container_width=True)

with tab3:
    if {"ที่ทำการ", "รายได้", "รายจ่าย"}.issubset(filtered.columns):
        melted = filtered.melt(
            id_vars=["ที่ทำการ"],
            value_vars=["รายได้", "รายจ่าย"],
            var_name="ประเภท",
            value_name="จำนวนเงิน",
        )
        chart_height = max(340, len(filtered) * 42)
        grouped_h = (
            alt.Chart(melted)
            .mark_bar(cornerRadiusEnd=3)
            .encode(
                y=alt.Y(
                    "ที่ทำการ:N",
                    sort=None,
                    title="ที่ทำการ",
                    axis=alt.Axis(
                        labelFont="IBM Plex Sans Thai, Noto Sans Thai, sans-serif",
                        labelFontSize=12,
                        labelFontWeight=700,
                        labelColor="#0f172a",
                        labelLimit=200,
                    ),
                ),
                yOffset="ประเภท:N",
                x=alt.X("จำนวนเงิน:Q", title="บาท"),
                color=alt.Color(
                    "ประเภท:N",
                    scale=alt.Scale(domain=["รายได้", "รายจ่าย"], range=["#2563eb", "#d97706"]),
                ),
                tooltip=["ที่ทำการ", "ประเภท", alt.Tooltip("จำนวนเงิน:Q", format=",.0f")],
            )
            .properties(height=chart_height)
        )
        st.altair_chart(grouped_h, use_container_width=True)

with tab4:
    if {"ที่ทำการ", "% ส่วนต่าง"}.issubset(filtered.columns):
        line_df = filtered[["ที่ทำการ", "% ส่วนต่าง"]].dropna().copy()
        line_df["ลำดับ"] = range(1, len(line_df) + 1)
        line_df["สถานะ"] = line_df["% ส่วนต่าง"].apply(
            lambda v: "ติดลบ (<0%)" if v < 0 else ("เฝ้าระวัง (<20%)" if v < 20 else "ดี (>=20%)")
        )

        # สลับแถวเว้นระยะเล็กน้อยเฉพาะป้ายชื่อแกน X ไม่ได้ตัดข้อมูล เพื่อให้ตัวอักษรแนวนอนไม่ชนกัน
        line_df["แถวป้าย"] = [0 if i % 2 == 0 else 1 for i in range(len(line_df))]

        x_order = line_df["ที่ทำการ"].tolist()
        x_axis = alt.Axis(
            labelAngle=0,
            labelAlign="center",
            labelBaseline="top",
            labelFont="IBM Plex Sans Thai, Noto Sans Thai, sans-serif",
            labelFontSize=12,
            labelFontWeight=700,
            labelColor="#0f172a",
            labelLimit=160,
            labelOverlap=False,
            titleFont="IBM Plex Sans Thai, Noto Sans Thai, sans-serif",
            titleFontSize=13,
            titleFontWeight=700,
            titlePadding=14,
        )
        x_enc = alt.X("ที่ทำการ:N", sort=x_order, title="ที่ทำการ", axis=x_axis)

        line_layer = (
            alt.Chart(line_df)
            .mark_line(color="#2563eb", strokeWidth=2.5, interpolate="monotone")
            .encode(x=x_enc, y=alt.Y("% ส่วนต่าง:Q", title="% ส่วนต่าง"))
        )
        area_layer = (
            alt.Chart(line_df)
            .mark_area(opacity=0.08, color="#2563eb")
            .encode(x=x_enc, y=alt.Y("% ส่วนต่าง:Q"))
        )
        point_layer = (
            alt.Chart(line_df)
            .mark_circle(size=95)
            .encode(
                x=x_enc,
                y=alt.Y("% ส่วนต่าง:Q"),
                color=alt.Color(
                    "สถานะ:N",
                    scale=alt.Scale(
                        domain=["ติดลบ (<0%)", "เฝ้าระวัง (<20%)", "ดี (>=20%)"],
                        range=["#dc2626", "#d97706", "#059669"],
                    ),
                    legend=alt.Legend(title="ระดับ % ส่วนต่าง"),
                ),
                tooltip=["ที่ทำการ", alt.Tooltip("% ส่วนต่าง:Q", format="+.2f"), "สถานะ"],
            )
        )
        zero_line = alt.Chart(pd.DataFrame({"y": [0]})).mark_rule(color="#dc2626", strokeDash=[4, 4]).encode(y="y:Q")
        target_line = alt.Chart(pd.DataFrame({"y": [20]})).mark_rule(color="#059669", strokeDash=[2, 4]).encode(y="y:Q")

        # หากมีมากกว่า 8 สาขา ให้ซ่อนป้ายซ้ำบางจุดด้วยข้อความแนวนอน 2 ชั้นแบบชัดเจน (ใช้ text layer แยกจากแกน X)
        st.altair_chart(
            (area_layer + line_layer + zero_line + target_line + point_layer)
            .properties(height=450)
            .configure_axisY(
                labelFont="IBM Plex Sans Thai, Noto Sans Thai, sans-serif",
                labelFontSize=12,
                labelFontWeight=600,
                titleFont="IBM Plex Sans Thai, Noto Sans Thai, sans-serif",
                titleFontSize=13,
                titleFontWeight=700,
            ),
            use_container_width=True,
        )

# ---------------- ปุ่ม Export Excel เฉพาะข้อมูลตามสิทธิ์ ----------------
excel_bytes = to_excel_bytes(filtered[display_cols], sheet_name="สรุปตามสิทธิ์")
st.download_button(
    label="Export Excel (.xlsx) ตามสิทธิ์ที่เห็น",
    data=excel_bytes,
    file_name=f"สรุป_{auth_user['username']}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
