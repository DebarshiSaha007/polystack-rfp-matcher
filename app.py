import os
import pandas as pd
import streamlit as st
from pypdf import PdfReader
from docx import Document
from google import genai

# ───────────────────────── CONFIG ─────────────────────────
EXCEL_PATH = "Polystack_Phase_1_Product_Portfolio_Configurator.xlsx"
TARGET_SHEETS = [
    "Portfolio Matrix",
    "RAM Reference",
    "Storage Reference",
    "SKU Code Logic",
]

st.set_page_config(
    page_title="Polystack AI — RFP Matcher",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ───────────────────────── CUSTOM AI THEME CSS ─────────────────────────
st.markdown(
    """
    <style>
    /* Import clean modern font */
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }

    /* Deep space dark gradient background */
    .stApp {
        background: radial-gradient(circle at 15% 15%, #111936 0%, #090d1a 55%, #060913 100%);
        color: #e6edf7;
    }

    /* Hide default top decoration bar */
    [data-testid="stHeader"] {
        background: rgba(9, 13, 26, 0.75);
        backdrop-filter: blur(10px);
    }

    /* Sidebar glass panel */
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, rgba(16, 24, 48, 0.96) 0%, rgba(10, 14, 28, 0.98) 100%);
        border-right: 1px solid rgba(99, 102, 241, 0.25);
    }

    /* Hero banner */
    .hero-card {
        background: linear-gradient(135deg, rgba(30, 41, 82, 0.72) 0%, rgba(15, 23, 42, 0.85) 100%);
        border: 1px solid rgba(56, 189, 248, 0.30);
        border-radius: 18px;
        padding: 28px 32px;
        margin-bottom: 22px;
        box-shadow: 0 12px 40px rgba(0, 0, 0, 0.45), inset 0 1px 0 rgba(255, 255, 255, 0.08);
    }
    .hero-badge {
        display: inline-block;
        padding: 4px 12px;
        border-radius: 999px;
        font-size: 0.75rem;
        font-weight: 600;
        letter-spacing: 0.04em;
        background: rgba(56, 189, 248, 0.14);
        color: #38bdf8;
        border: 1px solid rgba(56, 189, 248, 0.35);
        margin-bottom: 12px;
    }
    .hero-title {
        font-size: 2.15rem;
        font-weight: 800;
        margin: 0;
        background: linear-gradient(90deg, #ffffff 0%, #38bdf8 55%, #818cf8 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
    }
    .hero-sub {
        color: #94a3b8;
        font-size: 1rem;
        margin-top: 8px;
        margin-bottom: 0;
    }

    /* KPI Metric Cards */
    .kpi-card {
        background: rgba(15, 23, 42, 0.75);
        border: 1px solid rgba(148, 163, 184, 0.18);
        border-radius: 14px;
        padding: 16px 20px;
        transition: transform 0.2s ease, border-color 0.2s ease;
    }
    .kpi-card:hover {
        transform: translateY(-2px);
        border-color: rgba(56, 189, 248, 0.45);
    }
    .kpi-label {
        font-size: 0.78rem;
        text-transform: uppercase;
        letter-spacing: 0.06em;
        color: #94a3b8;
        margin-bottom: 4px;
    }
    .kpi-value {
        font-size: 1.35rem;
        font-weight: 700;
        color: #f8fafc;
    }
    .kpi-accent {
        color: #38bdf8;
    }

    /* Glass upload & result containers */
    .glass-panel {
        background: rgba(15, 23, 42, 0.65);
        border: 1px solid rgba(99, 102, 241, 0.28);
        border-radius: 16px;
        padding: 22px 24px;
        margin-top: 12px;
        box-shadow: 0 8px 30px rgba(0, 0, 0, 0.35);
    }

    /* File uploader styling */
    [data-testid="stFileUploader"] {
        background: rgba(30, 41, 59, 0.45);
        border: 1.5px dashed rgba(56, 189, 248, 0.45);
        border-radius: 14px;
        padding: 12px;
    }

    /* Primary Gradient Button */
    div.stButton > button[kind="primary"] {
        background: linear-gradient(90deg, #0ea5e9 0%, #6366f1 100%);
        color: #ffffff;
        border: none;
        border-radius: 12px;
        padding: 0.7rem 1.4rem;
        font-weight: 600;
        font-size: 1rem;
        box-shadow: 0 6px 20px rgba(56, 189, 248, 0.35);
        transition: all 0.2s ease;
        width: 100%;
    }
    div.stButton > button[kind="primary"]:hover {
        transform: translateY(-1px);
        box-shadow: 0 10px 28px rgba(99, 102, 241, 0.50);
    }

    /* Download Button */
    div.stDownloadButton > button {
        background: rgba(30, 41, 59, 0.85);
        color: #e2e8f0;
        border: 1px solid rgba(56, 189, 248, 0.4);
        border-radius: 10px;
        font-weight: 500;
    }

    /* Tabs */
    .stTabs [data-baseweb="tab-list"] {
        gap: 10px;
    }
    .stTabs [data-baseweb="tab"] {
        background: rgba(15, 23, 42, 0.7);
        border: 1px solid rgba(148, 163, 184, 0.2);
        border-radius: 10px;
        padding: 8px 18px;
        color: #cbd5e1;
        font-weight: 500;
    }
    .stTabs [aria-selected="true"] {
        background: linear-gradient(90deg, rgba(14, 165, 233, 0.22), rgba(99, 102, 241, 0.22)) !important;
        border-color: #38bdf8 !important;
        color: #ffffff !important;
    }

    /* Markdown tables in AI output */
    table {
        width: 100%;
        border-collapse: collapse;
        margin: 14px 0;
        background: rgba(15, 23, 42, 0.75);
        border-radius: 10px;
        overflow: hidden;
    }
    th {
        background: rgba(56, 189, 248, 0.16);
        color: #38bdf8;
        padding: 10px;
        text-align: left;
        border-bottom: 1px solid rgba(56, 189, 248, 0.35);
    }
    td {
        padding: 9px 10px;
        border-bottom: 1px solid rgba(148, 163, 184, 0.15);
        color: #e2e8f0;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ───────────────────────── DATA HELPERS ─────────────────────────
@st.cache_data
def load_sheets_dict(path: str) -> dict:
    xls = pd.ExcelFile(path)
    data = {}
    for sheet in TARGET_SHEETS:
        if sheet in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet).dropna(how="all")
            data[sheet] = df
    return data


def build_portfolio_context(sheets_dict: dict) -> str:
    sections = []
    for sheet, df in sheets_dict.items():
        sections.append(f"### SHEET: {sheet}\n{df.to_csv(index=False)}")
    return "\n\n".join(sections)


def extract_rfp_text(uploaded_file) -> str:
    filename = uploaded_file.name.lower()
    if filename.endswith(".pdf"):
        reader = PdfReader(uploaded_file)
        pages = []
        for idx, page in enumerate(reader.pages, 1):
            text = page.extract_text() or ""
            pages.append(f"--- Page {idx} ---\n{text}")
        return "\n\n".join(pages)
    if filename.endswith(".docx"):
        doc = Document(uploaded_file)
        paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
        tables = []
        for t in doc.tables:
            for row in t.rows:
                tables.append(" | ".join(cell.text.strip() for cell in row.cells))
        return "\n".join(paragraphs + ["\n--- Tables ---"] + tables)
    return ""


# Safely load API key from Streamlit Secrets (live) or fallback to empty (local)
try:
    secret_key = st.secrets.get("GEMINI_API_KEY", "")
except Exception:
    secret_key = ""

excel_exists = os.path.exists(EXCEL_PATH)
sheets_data = load_sheets_dict(EXCEL_PATH) if excel_exists else {}

# ───────────────────────── SIDEBAR ─────────────────────────
with st.sidebar:
    st.markdown("### ⚡ Polystack AI Control")
    st.caption("Phase 1 Presales & RFP Engine")
    st.divider()

    if secret_key:
        api_key = secret_key
        st.success("API Key loaded securely")
    else:
        api_key = st.text_input(
            "Gemini API Key",
            value=os.getenv("GEMINI_API_KEY", ""),
            type="password",
            placeholder="Paste your AI Studio key...",
        )

    model_name = st.selectbox(
            "AI Model",
            options=["gemini-3.5-flash-lite", "gemini-3.5-flash", "gemini-3.5-pro"],
            index=0,
            help="Flash-Lite is fast & free-tier friendly; Pro is great for very complex RFPs.",
        )

    st.divider()
    st.markdown("*Knowledge Base Status*")
    if excel_exists:
        st.success(f"Connected ({len(sheets_data)} core sheets)")
        for name in sheets_data:
            st.caption(f"✓ {name} ({len(sheets_data[name])} rows)")
    else:
        st.error(f"Missing {EXCEL_PATH}")

# ───────────────────────── HERO HEADER ─────────────────────────
st.markdown(
    """
    <div class="hero-card">
        <div class="hero-badge">● AI-POWERED PRESALES COPILOT</div>
        <h1 class="hero-title">Polystack Phase 1 — RFP Product Matcher</h1>
        <p class="hero-sub">
            Upload any customer RFP (PDF or DOCX). Our AI extracts hardware requirements,
            validates RAM & RAID rules, and generates the exact Polystack SKU with a full compliance matrix.
        </p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ───────────────────────── KPI STRIP ─────────────────────────
k1, k2, k3, k4 = st.columns(4)
with k1:
    st.markdown(
        f"""<div class="kpi-card">
            <div class="kpi-label">Portfolio Sheets</div>
            <div class="kpi-value kpi-accent">{len(sheets_data)} / {len(TARGET_SHEETS)}</div>
        </div>""",
        unsafe_allow_html=True,
    )
with k2:
    st.markdown(
        f"""<div class="kpi-card">
            <div class="kpi-label">Active Engine</div>
            <div class="kpi-value">{model_name.replace('gemini-', 'Gemini ').title()}</div>
        </div>""",
        unsafe_allow_html=True,
    )
with k3:
    st.markdown(
        """<div class="kpi-card">
            <div class="kpi-label">Supported Inputs</div>
            <div class="kpi-value">PDF & DOCX</div>
        </div>""",
        unsafe_allow_html=True,
    )
with k4:
    status_label = "Ready" if (excel_exists and api_key) else "Needs Key"
    status_color = "#34d399" if (excel_exists and api_key) else "#fbbf24"
    st.markdown(
        f"""<div class="kpi-card">
            <div class="kpi-label">System Status</div>
            <div class="kpi-value" style="color:{status_color};">{status_label}</div>
        </div>""",
        unsafe_allow_html=True,
    )

st.write("")

# ───────────────────────── MAIN TABS ─────────────────────────
tab_match, tab_explore = st.tabs(["🚀 Match RFP Document", "📊 Explore Portfolio Matrix"])

with tab_match:
    col_upload, col_action = st.columns([2.2, 1])

    with col_upload:
        rfp_file = st.file_uploader(
            "Drop your customer RFP here (PDF or DOCX)",
            type=["pdf", "docx"],
        )

    with col_action:
        st.write("")
        st.write("")
        run_btn = st.button("✨ Analyze & Match RFP", type="primary", use_container_width=True)
        if rfp_file:
            size_kb = round(len(rfp_file.getvalue()) / 1024, 1)
            st.caption(f"Attached: *{rfp_file.name}* ({size_kb} KB)")

    if run_btn:
        if not rfp_file:
            st.warning("Please upload a PDF or DOCX RFP file first.")
            st.stop()
        if not api_key:
            st.warning("Please enter your Gemini API Key in the left sidebar.")
            st.stop()
        if not excel_exists:
            st.error(f"Place {EXCEL_PATH} in the same folder as app.py.")
            st.stop()

        with st.spinner("🔍 Extracting RFP specifications & loading Polystack matrix..."):
            portfolio_context = build_portfolio_context(sheets_data)
            rfp_text = extract_rfp_text(rfp_file)

        if not rfp_text.strip():
            st.error("Could not extract readable text from this file (it may be a scanned image PDF).")
            st.stop()

        prompt = f"""
You are the Polystack Phase 1 Presales & RFP Matching Assistant.

Use ONLY the Polystack reference tables below to match the uploaded RFP. Do not invent specs, capacities, or SKU codes not supported by the sheets.

=== POLYSTACK PORTFOLIO REFERENCE ===
{portfolio_context}

=== UPLOADED RFP ({rfp_file.name}) ===
{rfp_text[:120000]}

Return your analysis clearly in these 4 sections:
1. *Recommended Match*: Platform name, exact SKU code built using SKU Code Logic, and fit rating (Full Match / Partial Match / No Match).
2. *Compliance Matrix*: Markdown table with columns: RFP Requirement | RFP Ref (Page/Section) | Polystack Spec | Status (Compliant / Partial / Non-Compliant / Missing Info).
3. *RAM & Storage Validation*: Confirm the proposed RAM population and RAID/storage configuration satisfy the reference sheets.
4. *Follow-up Questions / Risks*: Flag any missing details, assumptions, or limits exceeded.
"""

        with st.spinner("🧠 Running Gemini AI compliance match against Phase 1 portfolio..."):
            try:
                client = genai.Client(api_key=api_key)
                response = client.models.generate_content(model=model_name, contents=prompt)
                st.session_state["last_result"] = response.text
                st.session_state["last_filename"] = rfp_file.name
            except Exception as e:
                st.error(f"AI matching failed: {e}")
                st.stop()

    if "last_result" in st.session_state:
        st.markdown('<div class="glass-panel">', unsafe_allow_html=True)
        st.markdown(f"### 📋 Match Report — {st.session_state['last_filename']}")
        st.markdown(st.session_state["last_result"])
        st.markdown("</div>", unsafe_allow_html=True)

        st.write("")
        c_dl1, c_dl2, _ = st.columns([1, 1, 2])
        with c_dl1:
            st.download_button(
                "⬇️ Download Report (.md)",
                data=st.session_state["last_result"],
                file_name=f"{st.session_state['last_filename']}_polystack_match.md",
                mime="text/markdown",
                use_container_width=True,
            )
        with c_dl2:
            if st.button("🗑️ Clear Result", use_container_width=True):
                del st.session_state["last_result"]
                del st.session_state["last_filename"]
                st.rerun()

with tab_explore:
    if not sheets_data:
        st.warning("Excel workbook not found.")
    else:
        selected_sheet = st.selectbox("Select Polystack Reference Sheet", list(sheets_data.keys()))
        st.dataframe(sheets_data[selected_sheet], use_container_width=True, height=480)