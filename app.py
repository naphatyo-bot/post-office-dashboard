import hmac
from io import BytesIO
from pathlib import Path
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
        box-shadow: 0 4px 16px rgba(15, 23, 42, 0.
