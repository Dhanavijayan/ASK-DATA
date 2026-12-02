"""
Autonomous BI Suite - Executive Dashboard with Prescriptive Analytics (Advanced)
Author: Management Analytics Team
Version: 2.0 - Enhanced Edition
"""

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime, timedelta
from openai import OpenAI
import os
from typing import Optional, Tuple, Dict, Any, List
import json
from dotenv import load_dotenv
import numpy as np
from io import BytesIO
import base64

# Advanced analytics imports
try:
    from prophet import Prophet
    PROPHET_AVAILABLE = True
except:
    PROPHET_AVAILABLE = False

from sklearn.preprocessing import StandardScaler
from sklearn.cluster import KMeans
from scipy import stats

# Export imports
try:
    from reportlab.lib.pagesizes import letter, A4
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
    from reportlab.lib.units import inch
    REPORTLAB_AVAILABLE = True
except:
    REPORTLAB_AVAILABLE = False

import xlsxwriter

# Load environment variables
load_dotenv()

# ============================================================================
# CONFIGURATION & STYLING
# ============================================================================

# Custom CSS for modern UI
# Custom CSS for modern UI
def inject_custom_css(dark_mode: bool = False):
    theme_vars = """
        --bg-base:       #0b0e14;
        --bg-surface:    #12161f;
        --bg-raised:     #181d28;
        --bg-overlay:    rgba(18,22,31,0.85);
        --border-subtle: rgba(255,255,255,0.05);
        --border-default:rgba(255,255,255,0.08);
        --border-hover:  rgba(255,255,255,0.14);
        --border-focus:  rgba(99,102,241,0.45);
        --text-primary:  #e2e8f0;
        --text-secondary:#8892a4;
        --text-muted:    #505869;
        --accent:        #6366f1;
        --accent-dim:    rgba(99,102,241,0.12);
        --accent-hover:  #818cf8;
        --green:         #22c55e;
        --green-dim:     rgba(34,197,94,0.10);
        --red:           #ef4444;
        --red-dim:       rgba(239,68,68,0.10);
        --amber:         #eab308;
        --radius:        10px;
        --radius-lg:     14px;
        --shadow:        0 1px 3px rgba(0,0,0,0.4), 0 1px 2px rgba(0,0,0,0.3);
        --shadow-lg:     0 4px 16px rgba(0,0,0,0.45);
        --transition:    0.15s ease;
    """ if dark_mode else """
        --bg-base:       #f8fafc;
        --bg-surface:    #ffffff;
        --bg-raised:     #f1f5f9;
        --bg-overlay:    rgba(255,255,255,0.92);
        --border-subtle: rgba(15,23,42,0.06);
        --border-default:rgba(15,23,42,0.12);
        --border-hover:  rgba(15,23,42,0.22);
        --border-focus:  rgba(99,102,241,0.50);
        --text-primary:  #0f172a;
        --text-secondary:#475569;
        --text-muted:    #64748b;
        --accent:        #6366f1;
        --accent-dim:    rgba(99,102,241,0.10);
        --accent-hover:  #4f46e5;
        --green:         #16a34a;
        --green-dim:     rgba(22,163,74,0.10);
        --red:           #dc2626;
        --red-dim:       rgba(220,38,38,0.10);
        --amber:         #d97706;
        --radius:        10px;
        --radius-lg:     14px;
        --shadow:        0 1px 3px rgba(15,23,42,0.08), 0 1px 2px rgba(15,23,42,0.04);
        --shadow-lg:     0 4px 16px rgba(15,23,42,0.12);
        --transition:    0.15s ease;
    """

    st.markdown(f"""
    <style>
    /* ================================================================
       DESIGN SYSTEM  —  Autonomous BI Suite Pro  (Production v4.0)
       Clean, minimal, professional light & dark theme support.
       ================================================================ */

    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap');
    @import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;500&display=swap');

    :root {{
        {theme_vars}
    }}

    *, *::before, *::after {{ font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif; }}
    .main {{ padding: 0 1.5rem; }}
    .stApp {{ background: var(--bg-base); color: var(--text-primary); }}
    #MainMenu, footer, [data-testid="stToolbarActions"], [data-testid="stStatusWidget"], [data-testid="stDecoration"] {{ visibility: hidden; }}
    [data-testid="stHeader"] {{
        background: transparent !important;
        pointer-events: none;
    }}
    [data-testid="stHeader"] button,
    [data-testid="stExpandSidebarButton"],
    [data-testid="stSidebarCollapseButton"] {{
        pointer-events: auto !important;
        visibility: visible !important;
        opacity: 1 !important;
    }}
    [data-testid="stExpandSidebarButton"] button,
    [data-testid="stSidebarCollapseButton"] button {{
        background: var(--bg-raised) !important;
        color: var(--text-primary) !important;
        border: 1px solid var(--border-default) !important;
        border-radius: 8px !important;
        box-shadow: var(--shadow) !important;
    }}
    [data-testid="stExpandSidebarButton"] button:hover,
    [data-testid="stSidebarCollapseButton"] button:hover {{
        border-color: var(--accent) !important;
        color: var(--accent-hover) !important;
    }}
    [data-testid="stExpandSidebarButton"] svg,
    [data-testid="stExpandSidebarButton"] span,
    [data-testid="stSidebarCollapseButton"] svg,
    [data-testid="stSidebarCollapseButton"] span {{
        color: var(--text-primary) !important;
        fill: currentColor !important;
    }}

    @keyframes fadeIn {{ from {{ opacity:0; transform:translateY(8px); }} to {{ opacity:1; transform:translateY(0); }} }}
    @keyframes slideIn {{ from {{ transform:translateX(300px); opacity:0; }} to {{ transform:translateX(0); opacity:1; }} }}

    ::-webkit-scrollbar {{ width:6px; height:6px; }}
    ::-webkit-scrollbar-track {{ background:var(--bg-base); }}
    ::-webkit-scrollbar-thumb {{ background:var(--text-muted); border-radius:99px; }}
    ::-webkit-scrollbar-thumb:hover {{ background:var(--text-secondary); }}

    /* ── Header ── */
    .app-header {{
        background: var(--bg-surface); border: 1px solid var(--border-default);
        border-radius: var(--radius-lg); padding: 1.2rem 1.6rem; margin-bottom: 1.5rem;
        display:flex; align-items:center; justify-content:space-between;
        animation: fadeIn 0.35s ease both;
        box-shadow: var(--shadow);
    }}
    .app-header-left {{ display:flex; align-items:center; gap:12px; }}
    .app-header-logo {{
        width:36px; height:36px; border-radius:9px;
        background: linear-gradient(135deg, var(--accent) 0%, #818cf8 100%);
        display:flex; align-items:center; justify-content:center;
        font-weight:800; font-size:0.85rem; color:white; flex-shrink:0;
    }}
    .app-header h1 {{ color:var(--text-primary); margin:0; font-size:1.2rem; font-weight:700; letter-spacing:-0.3px; }}
    .app-header p {{ color:var(--text-secondary); margin:2px 0 0; font-size:0.78rem; }}
    .header-badge {{
        display:inline-block; background:var(--accent-dim); color:var(--accent-hover);
        border:1px solid rgba(99,102,241,0.18); border-radius:5px;
        padding:1px 7px; font-size:0.6rem; font-weight:600; letter-spacing:0.5px;
        text-transform:uppercase; margin-left:8px; vertical-align:middle;
    }}
    .header-right {{ display:flex; gap:6px; align-items:center; }}
    .header-chip {{
        background:var(--bg-raised); border:1px solid var(--border-subtle);
        border-radius:7px; padding:5px 10px; font-size:0.72rem; font-weight:500; color:var(--text-secondary);
    }}
    .header-chip .dot {{ display:inline-block; width:5px; height:5px; border-radius:50%; background:var(--green); margin-right:5px; vertical-align:middle; }}

    /* ── KPI Cards ── */
    .metric-card {{
        background:var(--bg-surface); border:1px solid var(--border-default);
        border-radius:var(--radius-lg); padding:1.2rem 1.4rem; margin:0.4rem 0;
        transition: border-color var(--transition); animation: fadeIn 0.4s ease both; position:relative;
        box-shadow: var(--shadow);
    }}
    .metric-card:hover {{ border-color: var(--accent); }}
    .metric-card .kpi-bar {{
        position:absolute; top:0; left:0; width:3px; height:100%;
        border-radius: var(--radius-lg) 0 0 var(--radius-lg);
    }}
    .mc-blue .kpi-bar    {{ background:var(--accent); }}
    .mc-emerald .kpi-bar {{ background:var(--green); }}
    .mc-violet .kpi-bar  {{ background:#a78bfa; }}
    .mc-amber .kpi-bar   {{ background:var(--amber); }}
    .mc-rose .kpi-bar    {{ background:var(--red); }}
    .metric-value {{ font-size:1.65rem; font-weight:700; color:var(--text-primary); margin:4px 0 2px; letter-spacing:-0.5px; font-feature-settings:'tnum'; }}
    .metric-label {{ font-size:0.7rem; font-weight:600; color:var(--text-muted); text-transform:uppercase; letter-spacing:1.2px; }}
    .metric-delta {{ font-size:0.75rem; font-weight:500; margin-top:6px; color:var(--text-secondary); }}
    .metric-delta.positive {{ color:var(--green); }}
    .metric-delta.negative {{ color:var(--red); }}

    /* ── Cards ── */
    .glass-card {{
        background:var(--bg-surface); border:1px solid var(--border-default);
        border-radius:var(--radius-lg); padding:1.4rem; margin:0.8rem 0;
        box-shadow:var(--shadow); animation: fadeIn 0.35s ease both; color:var(--text-primary);
    }}
    .glass-card:hover {{ border-color: var(--border-hover); }}
    .glass-card h2, .glass-card h3 {{ color:var(--text-primary); font-weight:600; }}
    .glass-card p, .glass-card li {{ color:var(--text-secondary); }}

    .feature-card {{
        background:var(--bg-surface); border:1px solid var(--border-default);
        border-radius:var(--radius-lg); padding:1.4rem; animation: fadeIn 0.4s ease both;
        color:var(--text-primary); transition: border-color var(--transition);
        box-shadow: var(--shadow);
    }}
    .feature-card:hover {{ border-color: var(--border-hover); }}
    .feature-card h3 {{ color:var(--text-primary); font-size:1rem; font-weight:600; margin-bottom:0.7rem; }}
    .feature-card li {{ color:var(--text-secondary); padding:3px 0; font-size:0.85rem; }}

    .report-card {{
        background:var(--bg-surface); border:1px solid var(--border-default);
        border-radius:var(--radius-lg); padding:1.4rem; text-align:center;
        transition: border-color var(--transition); animation: fadeIn 0.4s ease both;
        box-shadow: var(--shadow);
    }}
    .report-card:hover {{ border-color: var(--border-hover); }}
    .report-card .report-icon {{ font-size:2rem; margin-bottom:0.6rem; display:block; filter:grayscale(0.3); }}
    .report-card h4 {{ color:var(--text-primary); font-weight:600; font-size:0.95rem; margin-bottom:0.3rem; }}
    .report-card p {{ color:var(--text-secondary); font-size:0.8rem; line-height:1.5; }}

    .ai-response {{
        background:var(--bg-surface); border:1px solid var(--border-default);
        border-left:3px solid var(--accent); border-radius:var(--radius-lg);
        padding:1.4rem; margin:0.8rem 0; color:var(--text-primary); animation: fadeIn 0.3s ease both;
    }}

    /* ── Buttons ── */
    .stButton>button {{
        background:var(--accent); color:white; border:none; border-radius:8px;
        padding:0.5rem 1.3rem; font-weight:600; font-size:0.82rem; letter-spacing:0.2px;
        transition: all var(--transition); box-shadow:none;
    }}
    .stButton>button:hover {{ background:var(--accent-hover); box-shadow:var(--shadow); }}
    .stButton>button:active {{ transform:scale(0.98); }}
    .stButton>button[kind="primary"], .stButton>button[data-testid="stBaseButton-primary"] {{ background:var(--accent); color:white; }}

    .stDownloadButton>button {{
        background:var(--bg-raised); color:var(--text-primary);
        border:1px solid var(--border-default); border-radius:8px; font-weight:500;
        transition: all var(--transition);
    }}
    .stDownloadButton>button:hover {{ border-color:var(--accent); background:var(--accent-dim); }}

    /* ── Sidebar ── */
    [data-testid="stSidebar"] {{ background:var(--bg-surface) !important; border-right:1px solid var(--border-default); }}
    [data-testid="stSidebar"] .stMarkdown {{ color:var(--text-secondary); }}
    [data-testid="stSidebar"] .stMarkdown h2 {{ font-size:0.9rem; font-weight:700; color:var(--text-primary); }}
    [data-testid="stSidebar"] .stMarkdown h3, [data-testid="stSidebar"] .stSubheader {{
        font-size:0.7rem; font-weight:600; text-transform:uppercase; letter-spacing:1.2px; color:var(--text-muted); margin-top:0.6rem;
    }}
    [data-testid="stSidebar"] hr {{ border:none; height:1px; background:var(--border-default); margin:0.8rem 0; }}
    [data-testid="stSidebar"] .stSelectbox label, [data-testid="stSidebar"] .stRadio label,
    [data-testid="stSidebar"] .stDateInput label, [data-testid="stSidebar"] .stTextInput label,
    [data-testid="stSidebar"] .stFileUploader label, [data-testid="stSidebar"] .stCheckbox label,
    [data-testid="stSidebar"] .stRadio div[role="radiogroup"] p,
    [data-testid="stSidebar"] .stCheckbox p {{
        color:var(--text-secondary) !important; font-weight:500; font-size:0.8rem;
    }}
    [data-testid="stSidebar"] [data-testid="stMetric"] {{
        background:var(--bg-raised); border-radius:var(--radius); padding:0.6rem 0.8rem; border:1px solid var(--border-subtle);
    }}

    /* ── Tabs ── */
    .stTabs [data-baseweb="tab-list"] {{
        gap:0; background:transparent; border-radius:0; padding:0; border:none;
        border-bottom:1px solid var(--border-default);
    }}
    .stTabs [data-baseweb="tab"] {{
        background:transparent; border-radius:0; padding:0.65rem 1.2rem;
        font-weight:500; font-size:0.82rem; color:var(--text-muted); border:none;
        border-bottom:2px solid transparent; transition: all var(--transition); white-space:nowrap;
    }}
    .stTabs [data-baseweb="tab"]:hover {{ color:var(--text-secondary); }}
    .stTabs [aria-selected="true"] {{
        background:transparent !important; color:var(--accent-hover) !important;
        border-bottom:2px solid var(--accent) !important; box-shadow:none;
    }}
    .stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {{ display:none; }}

    /* ── Section Headers & Text ── */
    .stMarkdown p, .stMarkdown li {{ color:var(--text-secondary); }}
    .stMarkdown strong {{ color:var(--text-primary); }}
    .stMarkdown h2, .stSubheader {{ color:var(--text-primary) !important; font-weight:600; font-size:1.1rem; margin:1rem 0 0.5rem; }}
    .stMarkdown h3 {{ color:var(--text-primary); font-weight:600; font-size:0.95rem; }}
    .stMarkdown h4 {{ color:var(--text-secondary); font-weight:600; font-size:0.85rem; }}
    .stSelectbox label, .stTextInput label, .stTextArea label, .stDateInput label, .stSlider label, .stRadio label, .stCheckbox label {{
        color:var(--text-secondary) !important;
    }}

    /* ── Inputs & Popovers ── */
    .stSelectbox > div > div, .stTextInput > div > div > input,
    .stTextArea > div > div > textarea, .stDateInput > div > div > input,
    [data-testid="stFileUploaderDropzone"] {{
        background-color:var(--bg-raised) !important; border:1px solid var(--border-default) !important;
        border-radius:8px !important; color:var(--text-primary) !important; transition: border-color var(--transition);
    }}
    .stSelectbox [data-baseweb="select"] span,
    .stSelectbox [data-baseweb="select"] div,
    [data-testid="stFileUploaderDropzone"] * {{
        color:var(--text-primary) !important;
    }}
    [data-baseweb="popover"], [data-baseweb="menu"] {{
        background-color:var(--bg-surface) !important;
        border:1px solid var(--border-default) !important;
        color:var(--text-primary) !important;
    }}
    [data-baseweb="menu"] li, [role="option"] {{
        background-color:var(--bg-surface) !important;
        color:var(--text-primary) !important;
    }}
    [role="option"]:hover {{
        background-color:var(--bg-raised) !important;
    }}
    .stSelectbox > div > div:focus-within, .stTextInput > div > div > input:focus,
    .stTextArea > div > div > textarea:focus {{
        border-color:var(--border-focus) !important; box-shadow:0 0 0 2px rgba(99,102,241,0.12) !important;
    }}
    .stSlider [data-baseweb="slider"] [role="slider"] {{ background-color:var(--accent) !important; border-color:var(--accent) !important; }}

    /* ── Metric ── */
    [data-testid="stMetric"] {{ background:var(--bg-surface); border:1px solid var(--border-default); border-radius:var(--radius); padding:0.7rem 0.9rem; }}
    [data-testid="stMetricValue"] {{ color:var(--text-primary); font-weight:700; }}
    [data-testid="stMetricLabel"] {{ color:var(--text-secondary); }}

    /* ── Expander & Alerts ── */
    [data-testid="stExpander"] {{
        background:var(--bg-surface); border:1px solid var(--border-default); border-radius:var(--radius);
    }}
    [data-testid="stExpander"] summary,
    .streamlit-expanderHeader {{ background:var(--bg-raised) !important; border-radius:var(--radius) !important; font-weight:500; border:1px solid var(--border-default); color:var(--text-primary) !important; }}
    .streamlit-expanderContent {{ background:var(--bg-surface); border:1px solid var(--border-default); border-top:none; border-radius:0 0 var(--radius) var(--radius); }}
    [data-testid="stAlert"] {{ background:var(--bg-surface) !important; color:var(--text-primary) !important; border:1px solid var(--border-default); }}
    .stDataFrame {{ border-radius:var(--radius); overflow:hidden; border:1px solid var(--border-default); }}
    hr {{ border:none; height:1px; background:var(--border-default); margin:1rem 0; }}
    .stSpinner > div {{ border-top-color:var(--accent) !important; }}

    /* ── Plotly theme adaptation ── */
    .js-plotly-plot .gtitle, .js-plotly-plot .xtitle, .js-plotly-plot .ytitle, .js-plotly-plot .legendtext, .js-plotly-plot .cbtitle {{
        fill:var(--text-primary) !important;
    }}
    .js-plotly-plot .xtick text, .js-plotly-plot .ytick text, .js-plotly-plot .cbtick text {{
        fill:var(--text-secondary) !important;
    }}
    .js-plotly-plot .gridlayer path {{
        stroke:var(--border-default) !important;
    }}

    /* ── Toast ── */
    .toast {{
        position:fixed; top:20px; right:20px; background:var(--bg-raised); color:var(--text-primary);
        padding:0.7rem 1.2rem; border-radius:var(--radius); border:1px solid var(--border-default);
        box-shadow:var(--shadow-lg); z-index:99999; animation:slideIn 0.3s ease-out; font-weight:500; font-size:0.82rem;
    }}

    /* ── Status Pill ── */
    .status-pill {{
        display:inline-flex; align-items:center; gap:5px; padding:3px 9px; border-radius:6px;
        font-size:0.7rem; font-weight:600; letter-spacing:0.3px;
    }}
    .status-pill.active {{ background:rgba(34,197,94,0.08); color:var(--green); border:1px solid rgba(34,197,94,0.12); }}

    /* ── Timeline ── */
    .timeline-step {{ display:flex; align-items:flex-start; gap:12px; padding:8px 0; }}
    .timeline-num {{
        flex-shrink:0; width:26px; height:26px; border-radius:7px;
        background:var(--accent-dim); color:var(--accent-hover); display:flex; align-items:center; justify-content:center;
        font-weight:700; font-size:0.75rem; border:1px solid rgba(99,102,241,0.15);
    }}
    .timeline-text {{ color:var(--text-secondary); font-size:0.85rem; line-height:1.5; padding-top:2px; }}
    .timeline-text strong {{ color:var(--text-primary); }}

    @media (max-width: 768px) {{
        .metric-value {{ font-size:1.3rem; }}
        .app-header h1 {{ font-size:1rem; }}
        .glass-card, .feature-card {{ padding:0.9rem; }}
    }}
    </style>
    """, unsafe_allow_html=True)


st.set_page_config(
    page_title="Autonomous BI Suite Pro",
    page_icon="BI",
    layout="wide",
    initial_sidebar_state="expanded"
)

if 'dark_mode' not in st.session_state:
    st.session_state.dark_mode = False

inject_custom_css(st.session_state.dark_mode)

# Configure Groq API
GROQ_API_KEY = os.getenv("GROQ_API_KEY", "")
if GROQ_API_KEY:
    client = OpenAI(
        api_key=GROQ_API_KEY,
        base_url="https://api.groq.com/openai/v1"
    )
else:
    client = None

# ============================================================================
# SAMPLE DATA GENERATION
# ============================================================================

def generate_sample_data() -> pd.DataFrame:
    """Generate sample e-commerce data for demo purposes."""
    np.random.seed(42)
    
    # Generate dates
    date_range = pd.date_range(start='2023-01-01', end='2025-12-31', freq='D')
    n_records = 5000
    
    categories = ['Electronics', 'Clothing', 'Home & Garden', 'Sports', 'Books', 'Toys', 'Food & Beverage']
    regions = ['North America', 'Europe', 'Asia', 'South America', 'Australia']
    customers = [f'Customer_{i:04d}' for i in range(1, 501)]
    products = [f'Product_{cat}_{i:03d}' for cat in categories for i in range(1, 21)]
    
    data = {
        'Transaction Date': np.random.choice(date_range, n_records),
        'Customer ID': np.random.choice(customers, n_records),
        'Product Name': np.random.choice(products, n_records),
        'Category': np.random.choice(categories, n_records),
        'Region': np.random.choice(regions, n_records),
        'Quantity': np.random.randint(1, 10, n_records),
        'Unit Price': np.random.uniform(10, 500, n_records).round(2),
    }
    
    df = pd.DataFrame(data)
    df['Revenue'] = (df['Quantity'] * df['Unit Price']).round(2)
    df['Cost'] = (df['Revenue'] * np.random.uniform(0.4, 0.7, n_records)).round(2)
    df['Profit'] = (df['Revenue'] - df['Cost']).round(2)
    
    return df.sort_values('Transaction Date').reset_index(drop=True)

# ============================================================================
# DATA PROCESSING PIPELINE (Enhanced)
# ============================================================================

def process_data(uploaded_file) -> pd.DataFrame:
    """Process uploaded data with AI-powered normalization."""
    try:
        if uploaded_file.name.endswith('.csv'):
            df = pd.read_csv(uploaded_file)
        elif uploaded_file.name.endswith(('.xlsx', '.xls')):
            df = pd.read_excel(uploaded_file)
        else:
            st.error("Unsupported file format. Please upload CSV or Excel files.")
            return None
        
        df = handle_duplicate_columns(df)
        original_rows = len(df)
        df = df.drop_duplicates()
        duplicates_removed = original_rows - len(df)
        
        if GROQ_API_KEY:
            df = normalize_columns_with_ai(df)
        else:
            df.columns = [col.strip().title().replace('_', ' ') for col in df.columns]
        
        df = auto_detect_dates(df)
        df = handle_missing_values(df)
        
        if duplicates_removed > 0:
            show_toast(f" Removed {duplicates_removed} duplicate rows", "success")
        
        return df
        
    except Exception as e:
        st.error(f"Error processing data: {str(e)}")
        return None

def normalize_columns_with_ai(df: pd.DataFrame) -> pd.DataFrame:
    """Use AI to normalize column names to professional business terms."""
    try:
        column_info = []
        for col in df.columns:
            dtype = str(df[col].dtype)
            sample = df[col].dropna().head(3).tolist()
            column_info.append(f"{col} ({dtype}) - samples: {sample}")
        
        prompt = f"""You are a data normalization expert. Given these DataFrame columns, suggest professional business-friendly names.

Current columns:
{chr(10).join(column_info)}

CRITICAL RULES:
1. Use Title Case (e.g., "Transaction Amount", "Customer ID")
2. Replace abbreviations with full terms (e.g., txn -> Transaction, amt -> Amount)
3. Make names executive-ready and self-explanatory
4. Keep names concise but clear
5. **ENSURE ALL NEW NAMES ARE UNIQUE** - If columns have similar meanings, add distinguishing qualifiers

Return ONLY a JSON object mapping old names to new names:
{{"old_name": "New Name", ...}}"""

        response = client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=[
                {"role": "system", "content": "You are a data normalization expert. Always respond with valid JSON only."},
                {"role": "user", "content": prompt}
            ],
            temperature=0.3
        )
        
        response_text = response.choices[0].message.content.strip()
        if response_text.startswith('```json'):
            response_text = response_text.split('```json')[1].split('```')[0]
        elif response_text.startswith('```'):
            response_text = response_text.split('```')[1].split('```')[0]
        
        mapping = json.loads(response_text.strip())
        
        new_names = list(mapping.values())
        if len(new_names) != len(set(new_names)):
            seen = {}
            for old_name, new_name in mapping.items():
                if new_name in seen.values():
                    counter = 2
                    base_name = new_name
                    while new_name in seen.values():
                        new_name = f"{base_name} {counter}"
                        counter += 1
                mapping[old_name] = new_name
                seen[old_name] = new_name
        
        df = df.rename(columns=mapping)
        df = handle_duplicate_columns(df)
        
        show_toast(" Column names normalized using AI", "success")
        
    except Exception as e:
        st.warning(f"AI normalization failed: {str(e)[:100]}")
        df.columns = [col.strip().title().replace('_', ' ') for col in df.columns]
        df = handle_duplicate_columns(df)
    
    return df

def handle_duplicate_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Ensure all column names are unique by appending numbers to duplicates."""
    cols = pd.Series(df.columns)
    for dup in cols[cols.duplicated()].unique():
        dup_positions = [i for i, col in enumerate(df.columns) if col == dup]
        for idx, pos in enumerate(dup_positions[1:], start=2):
            df.columns.values[pos] = f"{dup} {idx}"
    return df

def auto_detect_dates(df: pd.DataFrame) -> pd.DataFrame:
    """Auto-detect and convert date columns."""
    for col in df.columns:
        if df[col].dtype == 'object':
            try:
                parsed = pd.to_datetime(df[col], errors='coerce')
                if parsed.notna().sum() / len(df) > 0.5:
                    df[col] = parsed
            except:
                pass
    return df

def handle_missing_values(df: pd.DataFrame) -> pd.DataFrame:
    """Intelligently handle missing values based on column type."""
    for col in df.columns:
        if df[col].isnull().any():
            if pd.api.types.is_numeric_dtype(df[col]):
                df[col] = df[col].fillna(df[col].median())
            elif pd.api.types.is_datetime64_any_dtype(df[col]):
                df[col] = df[col].fillna(method='ffill')
            else:
                mode_val = df[col].mode()
                if len(mode_val) > 0:
                    df[col] = df[col].fillna(mode_val[0])
                else:
                    df[col] = df[col].fillna('Unknown')
    
    for col in df.columns:
        if df[col].dtype == 'object':
            try:
                numeric_converted = pd.to_numeric(df[col], errors='coerce')
                if numeric_converted.notna().sum() / len(df) > 0.8:
                    df[col] = numeric_converted
            except:
                pass
    
    return df

# ============================================================================
# UTILITY FUNCTIONS
# ============================================================================

def show_toast(message: str, type: str = "info"):
    """Display a toast notification."""
    color_map = {
        "success": "#10b981",
        "error": "#ef4444",
        "warning": "#f59e0b",
        "info": "#3b82f6"
    }
    color = color_map.get(type, "#3b82f6")
    
    st.markdown(f"""
    <div class="toast" style="background: {color};">
        {message}
    </div>
    <script>
        setTimeout(function() {{
            document.querySelector('.toast').style.opacity = '0';
            setTimeout(function() {{
                document.querySelector('.toast').remove();
            }}, 300);
        }}, 3000);
    </script>
    """, unsafe_allow_html=True)

def detect_column_type(df: pd.DataFrame, keywords: list) -> Optional[str]:
    """Detect column by keyword matching and validate data type."""
    candidates = []
    for col in df.columns:
        col_lower = col.lower()
        if any(keyword in col_lower for keyword in keywords):
            candidates.append(col)
    
    if keywords and any(k in ['revenue', 'amount', 'sales', 'price', 'value', 'total', 'profit'] for k in keywords):
        numeric_candidates = [c for c in candidates if pd.api.types.is_numeric_dtype(df[c])]
        if numeric_candidates:
            return numeric_candidates[0]
    
    return candidates[0] if candidates else None

# ============================================================================
# KPI CALCULATION FUNCTIONS (Enhanced)
# ============================================================================

def calculate_kpis(df: pd.DataFrame) -> Dict[str, Any]:
    """Calculate KPIs from the dataframe - works with any dataset type."""
    kpis = {
        'total_value': 0,
        'avg_value': 0,
        'growth_percent': 0,
        'total_profit': 0,
        'profit_margin': 0,
        'total_records': len(df),
        'unique_entities': 0,
        'value_label': 'Value',
        'entity_label': 'Entities'
    }
    
    # Use user-selected column or auto-detect
    if hasattr(st.session_state, 'numeric_col') and st.session_state.numeric_col and st.session_state.numeric_col != 'None':
        value_col = st.session_state.numeric_col
    else:
        value_col = detect_column_type(df, ['revenue', 'amount', 'sales', 'price', 'value', 'total', 'runs', 'score', 'salary', 'rating', 'points', 'goals'])
    
    # Detect entity column (customer, player, employee, etc.)
    entity_col = detect_column_type(df, ['customer', 'client', 'user', 'player', 'employee', 'person', 'name', 'id'])
    
    if value_col and pd.api.types.is_numeric_dtype(df[value_col]):
        try:
            numeric_data = pd.to_numeric(df[value_col], errors='coerce')
            kpis['total_value'] = numeric_data.sum()
            kpis['avg_value'] = numeric_data.mean()
            kpis['value_label'] = value_col
        except:
            pass
    
    # Try to find profit column
    profit_col = detect_column_type(df, ['profit', 'margin', 'earnings', 'wickets', 'assists'])
    if profit_col and pd.api.types.is_numeric_dtype(df[profit_col]):
        try:
            profit_data = pd.to_numeric(df[profit_col], errors='coerce')
            kpis['total_profit'] = profit_data.sum()
            if kpis['total_value'] > 0:
                kpis['profit_margin'] = (kpis['total_profit'] / kpis['total_value']) * 100
        except:
            pass
    
    if entity_col:
        kpis['unique_entities'] = df[entity_col].nunique()
        kpis['entity_label'] = entity_col
    
    # Calculate growth
    date_col = detect_column_type(df, ['date', 'time', 'timestamp', 'created', 'year'])
    if date_col and value_col:
        try:
            # Check if it's already datetime
            if pd.api.types.is_datetime64_any_dtype(df[date_col]):
                df_sorted = df.sort_values(date_col)
            elif pd.api.types.is_numeric_dtype(df[date_col]):
                # If numeric (like year), sort by it
                df_sorted = df.sort_values(date_col)
            else:
                # Try to convert to datetime
                df_sorted = df.copy()
                df_sorted[date_col] = pd.to_datetime(df_sorted[date_col], errors='coerce')
                df_sorted = df_sorted.sort_values(date_col)
            
            mid_point = len(df_sorted) // 2
            numeric_data = pd.to_numeric(df_sorted[value_col], errors='coerce')
            first_half = numeric_data.iloc[:mid_point].sum()
            second_half = numeric_data.iloc[mid_point:].sum()
            
            if first_half > 0:
                kpis['growth_percent'] = ((second_half - first_half) / first_half) * 100
        except:
            pass
    
    return kpis

def calculate_period_comparison(df: pd.DataFrame, period: str = 'month') -> Dict[str, Any]:
    """Calculate period-over-period comparisons (YoY, MoM, etc.)."""
    date_col = detect_column_type(df, ['date', 'time', 'timestamp', 'created'])
    revenue_col = detect_column_type(df, ['revenue', 'amount', 'sales', 'price', 'value', 'total'])
    
    comparison = {
        'current_period': 0,
        'previous_period': 0,
        'change_percent': 0,
        'change_absolute': 0
    }
    
    if not date_col or not revenue_col:
        return comparison
    
    if not pd.api.types.is_datetime64_any_dtype(df[date_col]):
        return comparison
    
    try:
        df_sorted = df.sort_values(date_col)
        max_date = df_sorted[date_col].max()
        
        if period == 'month':
            current_start = max_date - timedelta(days=30)
            previous_start = current_start - timedelta(days=30)
            previous_end = current_start
        elif period == 'quarter':
            current_start = max_date - timedelta(days=90)
            previous_start = current_start - timedelta(days=90)
            previous_end = current_start
        elif period == 'year':
            current_start = max_date - timedelta(days=365)
            previous_start = current_start - timedelta(days=365)
            previous_end = current_start
        else:
            return comparison
        
        current_data = df_sorted[df_sorted[date_col] >= current_start]
        previous_data = df_sorted[(df_sorted[date_col] >= previous_start) & (df_sorted[date_col] < previous_end)]
        
        comparison['current_period'] = pd.to_numeric(current_data[revenue_col], errors='coerce').sum()
        comparison['previous_period'] = pd.to_numeric(previous_data[revenue_col], errors='coerce').sum()
        comparison['change_absolute'] = comparison['current_period'] - comparison['previous_period']
        
        if comparison['previous_period'] > 0:
            comparison['change_percent'] = (comparison['change_absolute'] / comparison['previous_period']) * 100
        
    except:
        pass
    
    return comparison

# ============================================================================
# ADVANCED ANALYTICS FUNCTIONS
# ============================================================================

def detect_anomalies(df: pd.DataFrame, sensitivity: float = 2.0) -> pd.DataFrame:
    """Detect anomalies in revenue/sales data using z-score method."""
    date_col = detect_column_type(df, ['date', 'time', 'timestamp', 'created'])
    revenue_col = detect_column_type(df, ['revenue', 'amount', 'sales', 'price', 'value', 'total'])
    
    if not date_col or not revenue_col:
        return pd.DataFrame()
    
    if not pd.api.types.is_datetime64_any_dtype(df[date_col]):
        return pd.DataFrame()
    
    try:
        daily_revenue = df.groupby(df[date_col].dt.date)[revenue_col].sum().reset_index()
        daily_revenue.columns = ['Date', 'Revenue']
        
        mean_revenue = daily_revenue['Revenue'].mean()
        std_revenue = daily_revenue['Revenue'].std()
        
        daily_revenue['z_score'] = (daily_revenue['Revenue'] - mean_revenue) / std_revenue
        anomalies = daily_revenue[abs(daily_revenue['z_score']) > sensitivity]
        
        return anomalies.sort_values('Date', ascending=False)
    except:
        return pd.DataFrame()

def calculate_rfm(df: pd.DataFrame) -> pd.DataFrame:
    """Calculate RFM (Recency, Frequency, Monetary) analysis."""
    date_col = detect_column_type(df, ['date', 'time', 'timestamp', 'created'])
    customer_col = detect_column_type(df, ['customer', 'client', 'user'])
    revenue_col = detect_column_type(df, ['revenue', 'amount', 'sales', 'price', 'value', 'total'])
    
    if not all([date_col, customer_col, revenue_col]):
        return pd.DataFrame()
    
    if not pd.api.types.is_datetime64_any_dtype(df[date_col]):
        return pd.DataFrame()
    
    try:
        max_date = df[date_col].max()
        
        rfm = df.groupby(customer_col).agg({
            date_col: lambda x: (max_date - x.max()).days,
            customer_col: 'count',
            revenue_col: 'sum'
        })
        
        rfm.columns = ['Recency', 'Frequency', 'Monetary']
        rfm = rfm.reset_index()
        
        rfm['R_Score'] = pd.qcut(rfm['Recency'], 5, labels=[5,4,3,2,1], duplicates='drop')
        rfm['F_Score'] = pd.qcut(rfm['Frequency'].rank(method='first'), 5, labels=[1,2,3,4,5], duplicates='drop')
        rfm['M_Score'] = pd.qcut(rfm['Monetary'], 5, labels=[1,2,3,4,5], duplicates='drop')
        
        rfm['RFM_Score'] = rfm['R_Score'].astype(str) + rfm['F_Score'].astype(str) + rfm['M_Score'].astype(str)
        rfm['RFM_Total'] = rfm[['R_Score', 'F_Score', 'M_Score']].astype(int).sum(axis=1)
        
        def segment_customer(row):
            if row['RFM_Total'] >= 13:
                return 'Champions'
            elif row['RFM_Total'] >= 10:
                return 'Loyal Customers'
            elif row['RFM_Total'] >= 7:
                return 'Potential Loyalists'
            elif row['RFM_Total'] >= 5:
                return 'At Risk'
            else:
                return 'Lost'
        
        rfm['Segment'] = rfm.apply(segment_customer, axis=1)
        
        return rfm
    except:
        return pd.DataFrame()

def calculate_customer_lifetime_value(df: pd.DataFrame) -> pd.DataFrame:
    """Calculate Customer Lifetime Value (CLV)."""
    customer_col = detect_column_type(df, ['customer', 'client', 'user'])
    revenue_col = detect_column_type(df, ['revenue', 'amount', 'sales', 'price', 'value', 'total'])
    date_col = detect_column_type(df, ['date', 'time', 'timestamp', 'created'])
    
    if not all([customer_col, revenue_col, date_col]):
        return pd.DataFrame()
    
    try:
        customer_data = df.groupby(customer_col).agg({
            revenue_col: ['sum', 'mean', 'count'],
            date_col: lambda x: (x.max() - x.min()).days
        })
        
        customer_data.columns = ['Total_Revenue', 'Avg_Order_Value', 'Purchase_Frequency', 'Customer_Lifespan_Days']
        customer_data = customer_data.reset_index()
        
        avg_lifespan = customer_data['Customer_Lifespan_Days'].replace(0, 1).mean()
        customer_data['Customer_Lifespan_Days'] = customer_data['Customer_Lifespan_Days'].replace(0, avg_lifespan)
        
        customer_data['Purchase_Rate'] = customer_data['Purchase_Frequency'] / (customer_data['Customer_Lifespan_Days'] / 30)
        customer_data['CLV'] = customer_data['Avg_Order_Value'] * customer_data['Purchase_Rate'] * (customer_data['Customer_Lifespan_Days'] / 30)
        
        customer_data = customer_data.sort_values('CLV', ascending=False)
        
        return customer_data
    except:
        return pd.DataFrame()

def perform_cohort_analysis(df: pd.DataFrame) -> pd.DataFrame:
    """Perform cohort analysis based on customer first purchase month."""
    date_col = detect_column_type(df, ['date', 'time', 'timestamp', 'created'])
    customer_col = detect_column_type(df, ['customer', 'client', 'user'])
    
    if not all([date_col, customer_col]):
        return pd.DataFrame()
    
    if not pd.api.types.is_datetime64_any_dtype(df[date_col]):
        return pd.DataFrame()
    
    try:
        df['OrderMonth'] = df[date_col].dt.to_period('M')
        df['CohortMonth'] = df.groupby(customer_col)[date_col].transform('min').dt.to_period('M')
        
        df_cohort = df.groupby(['CohortMonth', 'OrderMonth']).agg({
            customer_col: 'nunique'
        }).reset_index()
        
        df_cohort['Period'] = (df_cohort.OrderMonth - df_cohort.CohortMonth).apply(lambda x: x.n)
        
        cohort_pivot = df_cohort.pivot_table(
            index='CohortMonth',
            columns='Period',
            values=customer_col
        )
        
        cohort_size = cohort_pivot[0]
        retention = cohort_pivot.divide(cohort_size, axis=0) * 100
        
        return retention
    except:
        return pd.DataFrame()

def forecast_revenue(df: pd.DataFrame, periods: int = 30) -> Tuple[pd.DataFrame, go.Figure]:
    """Forecast revenue using Prophet (if available) or simple moving average."""
    date_col = detect_column_type(df, ['date', 'time', 'timestamp', 'created'])
    revenue_col = detect_column_type(df, ['revenue', 'amount', 'sales', 'price', 'value', 'total'])
    
    if not date_col or not revenue_col:
        return pd.DataFrame(), None
    
    if not pd.api.types.is_datetime64_any_dtype(df[date_col]):
        return pd.DataFrame(), None
    
    try:
        daily_revenue = df.groupby(df[date_col].dt.date)[revenue_col].sum().reset_index()
        daily_revenue.columns = ['ds', 'y']
        daily_revenue['ds'] = pd.to_datetime(daily_revenue['ds'])
        
        if PROPHET_AVAILABLE and len(daily_revenue) > 30:
            model = Prophet(daily_seasonality=False, yearly_seasonality=True, weekly_seasonality=True)
            model.fit(daily_revenue)
            
            future = model.make_future_dataframe(periods=periods)
            forecast = model.predict(future)
            
            fig = go.Figure()
            fig.add_trace(go.Scatter(
                x=daily_revenue['ds'],
                y=daily_revenue['y'],
                mode='lines',
                name='Historical',
                line=dict(color='#667eea', width=2)
            ))
            
            fig.add_trace(go.Scatter(
                x=forecast['ds'],
                y=forecast['yhat'],
                mode='lines',
                name='Forecast',
                line=dict(color='#f59e0b', width=2, dash='dash')
            ))
            
            fig.add_trace(go.Scatter(
                x=forecast['ds'],
                y=forecast['yhat_upper'],
                mode='lines',
                name='Upper Bound',
                line=dict(width=0),
                showlegend=False
            ))
            
            fig.add_trace(go.Scatter(
                x=forecast['ds'],
                y=forecast['yhat_lower'],
                mode='lines',
                name='Lower Bound',
                line=dict(width=0),
                fillcolor='rgba(245, 158, 11, 0.2)',
                fill='tonexty',
                showlegend=False
            ))
            
            fig.update_layout(
                title='Revenue Forecast (Prophet Model)',
                xaxis_title='Date',
                yaxis_title='Revenue',
                hovermode='x unified',
                plot_bgcolor='rgba(0,0,0,0)',
                paper_bgcolor='rgba(0,0,0,0)',
                height=400
            )
            
            return forecast[['ds', 'yhat', 'yhat_lower', 'yhat_upper']].tail(periods), fig
        else:
            # Simple moving average forecast
            window = min(7, len(daily_revenue) // 3)
            daily_revenue['MA'] = daily_revenue['y'].rolling(window=window).mean()
            last_ma = daily_revenue['MA'].iloc[-1]
            
            future_dates = pd.date_range(start=daily_revenue['ds'].max() + timedelta(days=1), periods=periods)
            forecast_values = [last_ma] * periods
            
            forecast_df = pd.DataFrame({
                'ds': future_dates,
                'yhat': forecast_values
            })
            
            fig = go.Figure()
            fig.add_trace(go.Scatter(
                x=daily_revenue['ds'],
                y=daily_revenue['y'],
                mode='lines',
                name='Historical',
                line=dict(color='#667eea', width=2)
            ))
            
            fig.add_trace(go.Scatter(
                x=forecast_df['ds'],
                y=forecast_df['yhat'],
                mode='lines',
                name='Forecast (Simple MA)',
                line=dict(color='#f59e0b', width=2, dash='dash')
            ))
            
            fig.update_layout(
                title='Revenue Forecast (Moving Average)',
                xaxis_title='Date',
                yaxis_title='Revenue',
                hovermode='x unified',
                plot_bgcolor='rgba(0,0,0,0)',
                paper_bgcolor='rgba(0,0,0,0)',
                height=400
            )
            
            return forecast_df, fig
    except Exception as e:
        st.error(f"Forecast error: {str(e)}")
        return pd.DataFrame(), None

# ============================================================================
# EXPORT FUNCTIONS
# ============================================================================

def export_to_excel(df: pd.DataFrame, kpis: Dict[str, Any]) -> BytesIO:
    """Export dashboard data to Excel with multiple sheets."""
    output = BytesIO()
    
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        workbook = writer.book
        
        # Formats
        header_format = workbook.add_format({
            'bold': True,
            'bg_color': '#667eea',
            'font_color': 'white',
            'border': 1
        })
        
        kpi_format = workbook.add_format({
            'bold': True,
            'font_size': 14,
            'bg_color': '#f0f0f0'
        })
        
        # KPI Sheet
        kpi_df = pd.DataFrame([kpis])
        kpi_df.to_excel(writer, sheet_name='KPIs', index=False)
        worksheet = writer.sheets['KPIs']
        for col_num, value in enumerate(kpi_df.columns.values):
            worksheet.write(0, col_num, value, header_format)
        
        # Data Sheet
        df.to_excel(writer, sheet_name='Data', index=False)
        worksheet = writer.sheets['Data']
        for col_num, value in enumerate(df.columns.values):
            worksheet.write(0, col_num, value, header_format)
            worksheet.set_column(col_num, col_num, 15)
        
        # Summary Statistics
        summary = df.describe()
        summary.to_excel(writer, sheet_name='Statistics')
        
    output.seek(0)
    return output

def export_to_pdf(df: pd.DataFrame, kpis: Dict[str, Any]) -> BytesIO:
    """Export dashboard summary to PDF."""
    if not REPORTLAB_AVAILABLE:
        return None
    
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter)
    elements = []
    
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=24,
        textColor=colors.HexColor('#667eea'),
        spaceAfter=30,
        alignment=1
    )
    
    # Title
    elements.append(Paragraph("Business Intelligence Report", title_style))
    elements.append(Spacer(1, 0.3*inch))
    
    # KPIs
    elements.append(Paragraph("Key Performance Indicators", styles['Heading2']))
    elements.append(Spacer(1, 0.2*inch))
    
    kpi_data = [
        ['Metric', 'Value'],
        [f"Total {kpis.get('value_label', 'Value')}", f"${kpis.get('total_value', 0):,.2f}"],
        ['Growth Rate', f"{kpis.get('growth_percent', 0):.1f}%"],
        [f"Avg {kpis.get('value_label', 'Value')}", f"${kpis.get('avg_value', 0):,.2f}"],
        ['Total Records', f"{kpis.get('total_records', 0):,}"],
        [f"Unique {kpis.get('entity_label', 'Entities')}", f"{kpis.get('unique_entities', 0):,}"]
    ]
    
    kpi_table = Table(kpi_data, colWidths=[3*inch, 2*inch])
    kpi_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#667eea')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 12),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black)
    ]))
    
    elements.append(kpi_table)
    elements.append(Spacer(1, 0.5*inch))
    
    # Data Summary
    elements.append(Paragraph("Data Overview", styles['Heading2']))
    elements.append(Spacer(1, 0.2*inch))
    elements.append(Paragraph(f"Total Records: {len(df)}", styles['Normal']))
    elements.append(Paragraph(f"Date Range: {df.iloc[0]['Transaction Date'] if 'Transaction Date' in df.columns else 'N/A'} to {df.iloc[-1]['Transaction Date'] if 'Transaction Date' in df.columns else 'N/A'}", styles['Normal']))
    
    doc.build(elements)
    buffer.seek(0)
    return buffer

def create_download_link(file_data: BytesIO, filename: str, link_text: str) -> str:
    """Create a download link for file data."""
    b64 = base64.b64encode(file_data.read()).decode()
    return f'<a href="data:application/octet-stream;base64,{b64}" download="{filename}">{link_text}</a>'

# ============================================================================
# VISUALIZATION FUNCTIONS (Enhanced)
# ============================================================================

def analyze_dataset_structure(df: pd.DataFrame) -> dict:
    """Analyze dataset to determine best visualization strategy."""
    structure = {
        'numeric_cols': df.select_dtypes(include=['float64', 'int64']).columns.tolist(),
        'categorical_cols': df.select_dtypes(include=['object', 'category']).columns.tolist(),
        'datetime_cols': df.select_dtypes(include=['datetime64']).columns.tolist(),
    }
    
    structure['revenue_col'] = detect_column_type(df, ['revenue', 'amount', 'sales', 'price', 'value', 'total'])
    structure['category_col'] = detect_column_type(df, ['category', 'type', 'segment', 'region', 'product'])
    structure['quantity_col'] = detect_column_type(df, ['quantity', 'units', 'qty', 'count'])
    structure['date_col'] = detect_column_type(df, ['date', 'time', 'timestamp', 'order', 'created'])
    structure['name_col'] = detect_column_type(df, ['product', 'name', 'item', 'customer', 'city'])
    
    structure['has_revenue'] = structure['revenue_col'] is not None
    structure['has_category'] = structure['category_col'] is not None
    structure['has_quantity'] = structure['quantity_col'] is not None
    structure['has_date'] = structure['date_col'] is not None and pd.api.types.is_datetime64_any_dtype(df[structure['date_col']])
    structure['has_name'] = structure['name_col'] is not None
    
    return structure

def create_distribution_chart(df: pd.DataFrame) -> go.Figure:
    """Create a Plotly histogram for distribution analysis."""
    # Use user-selected or auto-detected column
    if hasattr(st.session_state, 'numeric_col') and st.session_state.numeric_col and st.session_state.numeric_col != 'None':
        value_col = st.session_state.numeric_col
    else:
        value_col = detect_column_type(df, ['revenue', 'amount', 'sales', 'price', 'value', 'total', 'runs', 'score', 'salary', 'rating', 'points'])
    
    if value_col and pd.api.types.is_numeric_dtype(df[value_col]):
        fig = px.histogram(
            df, 
            x=value_col,
            nbins=30,
            title=f"Distribution of {value_col}",
            labels={value_col: value_col},
            color_discrete_sequence=[st.session_state.primary_color]
        )
        
        fig.update_layout(
            xaxis_title=value_col,
            yaxis_title="Frequency",
            showlegend=False,
            plot_bgcolor='rgba(0,0,0,0)',
            paper_bgcolor='rgba(0,0,0,0)',
            font=dict(size=12),
            title_font_size=16,
            height=400
        )
        
        return fig
    return None

def create_categorical_chart(df: pd.DataFrame) -> go.Figure:
    """Create a Plotly bar chart for categorical analysis."""
    # Use user-selected or auto-detected columns
    if hasattr(st.session_state, 'category_col') and st.session_state.category_col and st.session_state.category_col != 'None':
        category_col = st.session_state.category_col
    else:
        category_col = detect_column_type(df, ['category', 'type', 'segment', 'region', 'product', 'department', 'team'])
    
    if hasattr(st.session_state, 'numeric_col') and st.session_state.numeric_col and st.session_state.numeric_col != 'None':
        value_col = st.session_state.numeric_col
    else:
        value_col = detect_column_type(df, ['revenue', 'amount', 'sales', 'price', 'value', 'total', 'runs', 'score', 'salary', 'rating'])
    
    if category_col and value_col and pd.api.types.is_numeric_dtype(df[value_col]):
        grouped = df.groupby(category_col)[value_col].sum().sort_values(ascending=False).head(10)
        
        # Create custom color scale based on user's colors
        import plotly.graph_objects as go
        colors = [st.session_state.primary_color, st.session_state.secondary_color]
        
        fig = px.bar(
            x=grouped.index,
            y=grouped.values,
            title=f"{value_col} by {category_col}",
            labels={'x': category_col, 'y': value_col},
            color=grouped.values,
            color_continuous_scale=[[0, st.session_state.primary_color], [1, st.session_state.secondary_color]]
        )
        
        fig.update_layout(
            xaxis_title=category_col,
            yaxis_title=value_col,
            showlegend=False,
            plot_bgcolor='rgba(0,0,0,0)',
            paper_bgcolor='rgba(0,0,0,0)',
            font=dict(size=12),
            title_font_size=16,
            height=400
        )
        
        return fig
    return None

def create_time_series_chart(df: pd.DataFrame) -> go.Figure:
    """Create time series trend chart."""
    date_col = detect_column_type(df, ['date', 'time', 'timestamp', 'created', 'order', 'year'])
    
    # Use user-selected or auto-detected column
    if hasattr(st.session_state, 'numeric_col') and st.session_state.numeric_col and st.session_state.numeric_col != 'None':
        value_col = st.session_state.numeric_col
    else:
        value_col = detect_column_type(df, ['revenue', 'amount', 'sales', 'price', 'value', 'total', 'runs', 'score', 'rating'])
    
    if date_col and value_col and pd.api.types.is_datetime64_any_dtype(df[date_col]) and pd.api.types.is_numeric_dtype(df[value_col]):
        time_data = df.groupby(df[date_col].dt.date)[value_col].sum().reset_index()
        time_data.columns = ['Date', value_col]
        
        fig = px.line(
            time_data,
            x='Date',
            y=value_col,
            title=f'{value_col} Trend Over Time',
            markers=True
        )
        
        fig.update_layout(
            plot_bgcolor='rgba(0,0,0,0)',
            paper_bgcolor='rgba(0,0,0,0)',
            font=dict(size=12),
            title_font_size=16,
            height=400,
            hovermode='x unified'
        )
        
        fig.update_traces(line_color=st.session_state.primary_color, marker=dict(size=6))
        
        return fig
    return None

def create_top_performers_chart(df: pd.DataFrame) -> go.Figure:
    """Create horizontal bar chart for top performers."""
    # Detect name column
    name_col = detect_column_type(df, ['product', 'name', 'item', 'customer', 'city', 'state', 'player', 'employee', 'team'])
    
    # Use user-selected or auto-detected value column
    if hasattr(st.session_state, 'numeric_col') and st.session_state.numeric_col and st.session_state.numeric_col != 'None':
        value_col = st.session_state.numeric_col
    else:
        value_col = detect_column_type(df, ['revenue', 'amount', 'sales', 'price', 'value', 'total', 'runs', 'score', 'salary', 'rating', 'points'])
    
    if name_col and value_col and pd.api.types.is_numeric_dtype(df[value_col]):
        top_items = df.groupby(name_col)[value_col].sum().sort_values(ascending=True).tail(10)
        
        # Create custom color scale
        colorscale = [[0, st.session_state.primary_color], [1, st.session_state.secondary_color]]
        
        fig = go.Figure(go.Bar(
            x=top_items.values,
            y=top_items.index,
            orientation='h',
            marker=dict(
                color=top_items.values,
                colorscale=colorscale,
                showscale=False
            )
        ))
        
        fig.update_layout(
            title=f'Top 10 {name_col} by {value_col}',
            xaxis_title=value_col,
            yaxis_title=name_col,
            plot_bgcolor='rgba(0,0,0,0)',
            paper_bgcolor='rgba(0,0,0,0)',
            font=dict(size=12),
            title_font_size=16,
            height=400
        )
        
        return fig
    return None

# ============================================================================
# AI INSIGHTS (Enhanced)
# ============================================================================

def generate_prescriptive_insights(df: pd.DataFrame, user_question: str) -> str:
    """Use AI to generate prescriptive insights and action plans."""
    if not GROQ_API_KEY:
        return "Please set GROQ_API_KEY environment variable to enable AI insights."
    
    try:
        summary = f"""
Dataset Overview:
- Total Records: {len(df)}
- Columns: {', '.join(df.columns.tolist())}

Statistical Summary:
{df.describe().to_string()}

Sample Data (first 5 rows):
{df.head().to_string()}
"""
        
        prompt = f"""You are an executive business analyst. Provide CONCISE, CLEAR recommendations for management.

DATA CONTEXT:
{summary}

USER QUESTION:
{user_question}

FORMAT YOUR RESPONSE EXACTLY AS:

** Key Insights:**
• [One clear data point - max 15 words]
• [One clear data point - max 15 words]
• [One clear data point - max 15 words]

** Root Cause:**
• [Primary driver - max 12 words]
• [Secondary driver - max 12 words]

** Action Plan:**
1. **[Action Title]:** [Specific step - max 12 words]
2. **[Action Title]:** [Specific step - max 12 words]
3. **[Action Title]:** [Specific step - max 12 words]

** Expected Impact:**
[One sentence on business benefit - max 15 words]

**Watch Out For:**
[One risk to monitor - max 12 words]
"""
        
        with st.spinner(" Analyzing data and generating prescriptive insights..."):
            response = client.chat.completions.create(
                model="llama-3.3-70b-versatile",
                messages=[
                    {"role": "system", "content": "You are an executive business analyst providing prescriptive, actionable recommendations."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.7
            )
            return response.choices[0].message.content
        
    except Exception as e:
        return f"Error generating insights: {str(e)}"

# ============================================================================
# ALERT SYSTEM
# ============================================================================

def check_alerts(kpis: Dict[str, Any]) -> List[Dict[str, str]]:
    """Check for alert conditions and return alerts."""
    alerts = []
    
    # Value alert (works for revenue, runs, salary, etc.)
    if kpis['total_value'] < 1000 and kpis['total_value'] > 0:
        alerts.append({
            'type': 'warning',
            'title': f'Low {kpis["value_label"]}',
            'message': f"Total {kpis['value_label']} ({kpis['total_value']:,.2f}) is below threshold"
        })
    
    # Growth alert
    if kpis['growth_percent'] < -10:
        alerts.append({
            'type': 'error',
            'title': 'Negative Growth',
            'message': f"{kpis['value_label']} declining by {abs(kpis['growth_percent']):.1f}%"
        })
    elif kpis['growth_percent'] > 50:
        alerts.append({
            'type': 'success',
            'title': 'Exceptional Growth',
            'message': f"{kpis['value_label']} growing by {kpis['growth_percent']:.1f}%"
        })
    
    return alerts

def display_alerts(alerts: List[Dict[str, str]]):
    """Display alert notifications."""
    if not alerts:
        return
    
    for alert in alerts:
        alert_type = alert['type']
        if alert_type == 'success':
            st.success(f"**{alert['title']}:** {alert['message']}")
        elif alert_type == 'warning':
            st.warning(f"**{alert['title']}:** {alert['message']}")
        elif alert_type == 'error':
            st.error(f"**{alert['title']}:** {alert['message']}")
        else:
            st.info(f"**{alert['title']}:** {alert['message']}")

# ============================================================================
# MAIN APPLICATION
# ============================================================================

def main():
    """Main application entry point."""
    
    # Header
    st.markdown("""
    <div class="app-header">
        <div class="app-header-left">
            <div class="app-header-logo">BI</div>
            <div>
                <h1>Autonomous BI Suite <span class="header-badge">Pro</span></h1>
                <p>Executive Dashboard &amp; Advanced Analytics</p>
            </div>
        </div>
        <div class="header-right">
            <div class="header-chip"><span class="dot"></span>Connected</div>
            <div class="header-chip">v2.0</div>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    # Initialize session state
    if 'processed_df' not in st.session_state:
        st.session_state.processed_df = None
    if 'original_df' not in st.session_state:
        st.session_state.original_df = None
    if 'saved_filters' not in st.session_state:
        st.session_state.saved_filters = {}
    if 'dark_mode' not in st.session_state:
        st.session_state.dark_mode = False
    # Fixed professional color scheme
    st.session_state.primary_color = '#6366f1'  # Professional Blue
    st.session_state.secondary_color = '#818cf8'  # Light Blue
    if 'dataset_type' not in st.session_state:
        st.session_state.dataset_type = 'auto'
    if 'numeric_col' not in st.session_state:
        st.session_state.numeric_col = None
    if 'category_col' not in st.session_state:
        st.session_state.category_col = None
    
    # Sidebar
    with st.sidebar:
        st.markdown("""
        <div style="padding: 0.6rem 0.2rem 0.3rem;">
            <h2 style="color: var(--text-primary); font-weight: 700; font-size: 0.95rem; margin: 0;">Control Panel</h2>
            <div style="margin-top: 5px;">
                <span class="status-pill active"><span class="dot" style="display:inline-block;width:5px;height:5px;border-radius:50%;background:#22c55e;margin-right:4px;vertical-align:middle;"></span>Connected</span>
            </div>
        </div>
        """, unsafe_allow_html=True)
        
        # Dark mode toggle
        st.checkbox(" Dark Mode", key="dark_mode")
        
        st.markdown("---")
        
        # Data Upload
        st.subheader("Data Source")
        
        data_source = st.radio("Select data source:", ["Upload File", "Use Sample Data"])
        
        if data_source == "Upload File":
            uploaded_file = st.file_uploader(
                "Upload your dataset",
                type=['csv', 'xlsx', 'xls'],
                help="Upload CSV or Excel files"
            )
            
            if uploaded_file is not None:
                if st.session_state.original_df is None or st.button("Reload Data"):
                    with st.spinner("Processing data..."):
                        df = process_data(uploaded_file)
                        if df is not None:
                            st.session_state.original_df = df
                            st.session_state.processed_df = df
                            st.success("Data loaded successfully!")
        else:
            if st.button("Load Sample Data") or st.session_state.original_df is None:
                with st.spinner("Generating sample data..."):
                    df = generate_sample_data()
                    st.session_state.original_df = df
                    st.session_state.processed_df = df
                    st.success("Sample data loaded!")
        
        # Filters
        if st.session_state.processed_df is not None:
            st.markdown("---")
            st.subheader("Dataset Configuration")
            
            df = st.session_state.original_df.copy()
            
            # Dataset Type Selection
            st.session_state.dataset_type = st.selectbox(
                "Dataset Type",
                options=['auto', 'sales', 'sports', 'hr', 'generic'],
                help="Select dataset type for optimized analysis"
            )
            
            # Column Mapping
            st.markdown("**Column Mapping** (Optional)")
            st.caption("Map your columns to standard fields for better insights")
            
            all_columns = ['None'] + df.columns.tolist()
            numeric_columns = ['None'] + df.select_dtypes(include=['float64', 'int64']).columns.tolist()
            
            # Primary numeric column
            default_numeric = detect_column_type(df, ['revenue', 'amount', 'sales', 'price', 'value', 'total', 'runs', 'score', 'salary', 'count'])
            numeric_idx = numeric_columns.index(default_numeric) if default_numeric in numeric_columns else 0
            st.session_state.numeric_col = st.selectbox(
                "Primary Value Column",
                options=numeric_columns,
                index=numeric_idx,
                help="Main numeric column for analysis (e.g., Revenue, Runs, Salary)"
            )
            
            # Category column
            default_category = detect_column_type(df, ['category', 'type', 'segment', 'region', 'product', 'team', 'department'])
            category_idx = all_columns.index(default_category) if default_category in all_columns else 0
            st.session_state.category_col = st.selectbox(
                "Category Column",
                options=all_columns,
                index=category_idx,
                help="Column for grouping (e.g., Category, Team, Department)"
            )
            
            st.markdown("---")
            st.subheader("Global Filters")
            
            df = st.session_state.original_df.copy()
            
            # Date Range Filter
            date_col = detect_column_type(df, ['date', 'time', 'timestamp', 'created'])
            if date_col and pd.api.types.is_datetime64_any_dtype(df[date_col]):
                min_date = df[date_col].min().date()
                max_date = df[date_col].max().date()
                
                date_range = st.date_input(
                    "Date Range",
                    value=(min_date, max_date),
                    min_value=min_date,
                    max_value=max_date
                )
                
                if len(date_range) == 2:
                    df = df[(df[date_col].dt.date >= date_range[0]) & 
                           (df[date_col].dt.date <= date_range[1])]
            
            # Category Filter
            category_col = st.session_state.category_col if st.session_state.category_col != 'None' else detect_column_type(df, ['category', 'type', 'segment', 'region', 'product', 'department', 'team'])
            if category_col:
                categories = ['All'] + sorted(df[category_col].unique().tolist())
                selected_category = st.selectbox("Category Filter", categories)
                
                if selected_category != 'All':
                    df = df[df[category_col] == selected_category]
            
            st.session_state.processed_df = df
            
            st.markdown("---")
            st.metric("Filtered Records", f"{len(df):,}")
            
            # Save/Load Filters
            st.markdown("---")
            st.subheader("Saved Filters")
            
            filter_name = st.text_input("Filter Name", key="filter_name")
            if st.button("Save Current Filters"):
                if filter_name:
                    st.session_state.saved_filters[filter_name] = {
                        'date_range': date_range if date_col else None,
                        'category': selected_category if category_col else None
                    }
                    show_toast(f"Filter '{filter_name}' saved!", "success")
            
            if st.session_state.saved_filters:
                saved_filter = st.selectbox("Load Saved Filter", ['None'] + list(st.session_state.saved_filters.keys()))
                if saved_filter != 'None' and st.button("Load Filter"):
                    show_toast(f"Filter '{saved_filter}' loaded!", "info")
    
    # Main Content
    if st.session_state.processed_df is not None:
        df = st.session_state.processed_df
        
        # Tabs
        tab1, tab2, tab3, tab4, tab5 = st.tabs([
            "Dashboard",
            "Advanced Analytics",
            "Forecasting",
            "Reports",
            "AI Insights"
        ])
        
        # Tab 1: Dashboard
        with tab1:
            # KPIs
            st.subheader("Key Performance Indicators")
            kpis = calculate_kpis(df)
            
            # Check and display alerts
            alerts = check_alerts(kpis)
            if alerts:
                display_alerts(alerts)
            
            col1, col2, col3, col4 = st.columns(4)
            
            with col1:
                st.markdown(f"""
                <div class="metric-card mc-blue"><div class="kpi-bar"></div>
                    <div class="metric-label">Total {kpis['value_label']}</div>
                    <div class="metric-value">{kpis['total_value']:,.2f}</div>
                    <div class="metric-delta">Primary KPI</div>
                </div>
                """, unsafe_allow_html=True)
            
            with col2:
                delta_color = "Pos" if kpis['growth_percent'] > 0 else "Neg"
                # Create lighter version for second gradient
                import colorsys
                def adjust_color_lightness(hex_color, factor=1.2):
                    hex_color = hex_color.lstrip('#')
                    rgb = tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))
                    h, l, s = colorsys.rgb_to_hls(rgb[0]/255., rgb[1]/255., rgb[2]/255.)
                    l = min(1, l * factor)
                    s = min(1, s * factor)
                    rgb = colorsys.hls_to_rgb(h, l, s)
                    return '#{:02x}{:02x}{:02x}'.format(int(rgb[0]*255), int(rgb[1]*255), int(rgb[2]*255))
                
                color2_start = adjust_color_lightness(st.session_state.primary_color, 0.8)
                color2_end = adjust_color_lightness(st.session_state.secondary_color, 0.9)
                
                st.markdown(f"""
                <div class="metric-card mc-emerald"><div class="kpi-bar"></div>
                    <div class="metric-label">Growth Rate</div>
                    <div class="metric-value">{kpis['growth_percent']:.1f}%</div>
                    <div class="metric-delta">{delta_color} Period Growth</div>
                </div>
                """, unsafe_allow_html=True)
            
            with col3:
                st.markdown(f"""
                <div class="metric-card mc-violet"><div class="kpi-bar"></div>
                    <div class="metric-label">Avg {kpis['value_label']}</div>
                    <div class="metric-value">{kpis['avg_value']:,.2f}</div>
                    <div class="metric-delta">Per Record</div>
                </div>
                """, unsafe_allow_html=True)
            
            with col4:
                st.markdown(f"""
                <div class="metric-card mc-amber"><div class="kpi-bar"></div>
                    <div class="metric-label">Total Records</div>
                    <div class="metric-value">{kpis['total_records']:,}</div>
                    <div class="metric-delta">Dataset Size</div>
                </div>
                """, unsafe_allow_html=True)
            
            st.markdown("<br>", unsafe_allow_html=True)
            
            # Period Comparison
            st.subheader("Period Comparison")
            comparison_period = st.segmented_control(
                "Compare to:",
                options=['month', 'quarter', 'year'],
                default='month',
                format_func=str.title,
                key="comparison_period"
            ) or 'month'
            
            comparison = calculate_period_comparison(df, comparison_period)
            
            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric(
                    f"Current {comparison_period.title()}",
                    f"${comparison['current_period']:,.2f}"
                )
            with col2:
                st.metric(
                    f"Previous {comparison_period.title()}",
                    f"${comparison['previous_period']:,.2f}"
                )
            with col3:
                st.metric(
                    "Change",
                    f"${comparison['change_absolute']:,.2f}",
                    f"{comparison['change_percent']:.1f}%"
                )
            
            st.markdown("---")
            
            # Charts
            st.subheader("Visual Analytics")
            
            col1, col2 = st.columns(2)
            
            with col1:
                fig = create_time_series_chart(df)
                if fig:
                    st.plotly_chart(fig, use_container_width=True)
            
            with col2:
                fig = create_categorical_chart(df)
                if fig:
                    st.plotly_chart(fig, use_container_width=True)
            
            col1, col2 = st.columns(2)
            
            with col1:
                fig = create_distribution_chart(df)
                if fig:
                    st.plotly_chart(fig, use_container_width=True)
            
            with col2:
                fig = create_top_performers_chart(df)
                if fig:
                    st.plotly_chart(fig, use_container_width=True)
        
        # Tab 2: Advanced Analytics
        with tab2:
            st.subheader("Advanced Analytics")
            
            analytics_type = st.selectbox(
                "Select Analysis Type:",
                ["RFM Analysis", "Customer Lifetime Value", "Cohort Analysis", "Anomaly Detection"]
            )
            
            if analytics_type == "RFM Analysis":
                st.markdown("### RFM (Recency, Frequency, Monetary) Analysis")
                rfm_df = calculate_rfm(df)
                
                if not rfm_df.empty:
                    col1, col2 = st.columns([2, 1])
                    
                    with col1:
                        st.dataframe(rfm_df.head(20), use_container_width=True)
                    
                    with col2:
                        segment_counts = rfm_df['Segment'].value_counts()
                        fig = px.pie(
                            values=segment_counts.values,
                            names=segment_counts.index,
                            title='Customer Segments',
                            hole=0.4,
                            color_discrete_sequence=px.colors.qualitative.Set3
                        )
                        st.plotly_chart(fig, use_container_width=True)
                    
                    st.markdown("#### Insights:")
                    st.markdown(f"""
                    - **Champions**: {len(rfm_df[rfm_df['Segment']=='Champions'])} customers (highest value)
                    - **At Risk**: {len(rfm_df[rfm_df['Segment']=='At Risk'])} customers (need attention)
                    - **Lost**: {len(rfm_df[rfm_df['Segment']=='Lost'])} customers (win-back campaigns)
                    """)
                else:
                    st.info("RFM analysis requires customer and transaction data.")
            
            elif analytics_type == "Customer Lifetime Value":
                st.markdown("### Customer Lifetime Value Analysis")
                clv_df = calculate_customer_lifetime_value(df)
                
                if not clv_df.empty:
                    col1, col2 = st.columns([2, 1])
                    
                    with col1:
                        st.dataframe(clv_df.head(20), use_container_width=True)
                    
                    with col2:
                        avg_clv = clv_df['CLV'].mean()
                        top_clv = clv_df['CLV'].max()
                        
                        st.metric("Average CLV", f"${avg_clv:,.2f}")
                        st.metric("Top Customer CLV", f"${top_clv:,.2f}")
                        
                        fig = px.histogram(
                            clv_df,
                            x='CLV',
                            nbins=30,
                            title='CLV Distribution',
                            color_discrete_sequence=['#667eea']
                        )
                        st.plotly_chart(fig, use_container_width=True)
                else:
                    st.info("CLV analysis requires customer and transaction data.")
            
            elif analytics_type == "Cohort Analysis":
                st.markdown("### Cohort Retention Analysis")
                cohort_df = perform_cohort_analysis(df)
                
                if not cohort_df.empty:
                    fig = px.imshow(
                        cohort_df,
                        title='Cohort Retention Heatmap (%)',
                        labels=dict(x="Period", y="Cohort", color="Retention %"),
                        color_continuous_scale='RdYlGn',
                        aspect='auto'
                    )
                    st.plotly_chart(fig, use_container_width=True)
                    
                    st.markdown("#### How to Read:")
                    st.markdown("""
                    - **Rows**: Customer acquisition cohorts (by month)
                    - **Columns**: Periods after acquisition
                    - **Colors**: Green = high retention, Red = low retention
                    """)
                else:
                    st.info("Cohort analysis requires customer and transaction date data.")
            
            elif analytics_type == "Anomaly Detection":
                st.markdown("### Anomaly Detection")
                
                sensitivity = st.slider("Sensitivity (Z-Score)", 1.0, 3.0, 2.0, 0.5)
                anomalies_df = detect_anomalies(df, sensitivity)
                
                if not anomalies_df.empty:
                    st.markdown(f"**Found {len(anomalies_df)} anomalies**")
                    
                    fig = px.scatter(
                        anomalies_df,
                        x='Date',
                        y='Revenue',
                        size=abs(anomalies_df['z_score']),
                        color='z_score',
                        title='Revenue Anomalies',
                        color_continuous_scale='RdYlGn',
                        color_continuous_midpoint=0
                    )
                    st.plotly_chart(fig, use_container_width=True)
                    
                    st.dataframe(anomalies_df, use_container_width=True)
                else:
                    st.success("No significant anomalies detected!")
        
        # Tab 3: Forecasting
        with tab3:
            st.subheader("Revenue Forecasting")
            
            forecast_days = st.slider("Forecast Period (days)", 7, 90, 30)
            
            if st.button("Generate Forecast", type="primary"):
                with st.spinner("Building forecast model..."):
                    forecast_df, forecast_fig = forecast_revenue(df, forecast_days)
                    
                    if forecast_fig:
                        st.plotly_chart(forecast_fig, use_container_width=True)
                        
                        if not forecast_df.empty:
                            st.markdown("### Forecast Data")
                            st.dataframe(forecast_df, use_container_width=True)
                            
                            # Download forecast
                            csv = forecast_df.to_csv(index=False)
                            st.download_button(
                                label="Download Forecast CSV",
                                data=csv,
                                file_name=f"forecast_{datetime.now().strftime('%Y%m%d')}.csv",
                                mime="text/csv"
                            )
                    else:
                        st.error("Unable to generate forecast. Check data quality.")
        
        # Tab 4: Reports
        with tab4:
            st.subheader("Export Reports")
            
            st.markdown("###  Download Options")
            
            col1, col2 = st.columns(2)
            
            with col1:
                st.markdown("#### Excel Report")
                st.markdown("Comprehensive report with KPIs, data, and statistics")
                
                if st.button("Generate Excel Report", key="excel"):
                    with st.spinner("Generating Excel report..."):
                        kpis = calculate_kpis(df)
                        excel_file = export_to_excel(df, kpis)
                        
                        st.download_button(
                            label="Download Excel",
                            data=excel_file,
                            file_name=f"bi_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                        show_toast("Excel report generated!", "success")
            
            with col2:
                st.markdown("#### PDF Summary")
                st.markdown("Executive summary with key metrics")
                
                if REPORTLAB_AVAILABLE:
                    if st.button("Generate PDF Report", key="pdf"):
                        with st.spinner("Generating PDF report..."):
                            kpis = calculate_kpis(df)
                            pdf_file = export_to_pdf(df, kpis)
                            
                            if pdf_file:
                                st.download_button(
                                    label="Download PDF",
                                    data=pdf_file,
                                    file_name=f"bi_summary_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf",
                                    mime="application/pdf"
                                )
                                show_toast("PDF report generated!", "success")
                else:
                    st.warning("PDF export requires reportlab package")
            
            st.markdown("---")
            
            st.markdown("###  Data Export")
            
            csv = df.to_csv(index=False)
            st.download_button(
                label="Download Filtered Data (CSV)",
                data=csv,
                file_name=f"filtered_data_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv"
            )
        
        # Tab 5: AI Insights
        with tab5:
            st.subheader("AI-Powered Insights")
            
            st.markdown("""
            <div class="glass-card">
                <h3>Ask Questions About Your Data</h3>
                <p>Get AI-powered prescriptive recommendations and actionable insights.</p>
            </div>
            """, unsafe_allow_html=True)
            
            # Quick Questions
            st.markdown("#### Quick Questions")
            quick_questions = [
                "Why is revenue declining in certain categories?",
                "What factors drive high-value transactions?",
                "Which customer segments should we focus on?",
                "How can we improve profit margins?",
                "What are the key growth opportunities?"
            ]
            
            quick_question = st.selectbox("Select a quick question:", ["Custom Question..."] + quick_questions)
            
            if quick_question == "Custom Question...":
                user_question = st.text_area(
                    "Or ask your own question:",
                    placeholder="e.g., Why is revenue declining in Q4? What factors contribute to customer churn?",
                    height=100
                )
            else:
                user_question = quick_question
                st.info(f"Selected: {user_question}")
            
            if st.button("Generate AI Insights", type="primary", key="ai_insights"):
                if user_question and user_question != "Custom Question...":
                    insights = generate_prescriptive_insights(df, user_question)
                    
                    st.markdown("---")
                    st.markdown("### AI-Generated Insights")
                    st.markdown(f"""
                    <div class="glass-card">
                        {insights}
                    </div>
                    """, unsafe_allow_html=True)
                else:
                    st.warning("Please enter a question first.")
            
            # Data Preview
            with st.expander("View Current Data"):
                st.dataframe(df, use_container_width=True)
    
    else:
        # Welcome Screen
        st.markdown("""
        <div class="glass-card" style="text-align: center; padding: 3rem;">
            <h2> Welcome to Autonomous BI Suite Pro</h2>
            <p style="font-size: 1.2rem; margin-top: 1rem;">
                Your comprehensive business intelligence platform with AI-powered analytics
            </p>
        </div>
        """, unsafe_allow_html=True)
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.markdown("""
            <div class="glass-card">
                <h3>Core Features</h3>
                <ul>
                    <li>AI-powered data processing</li>
                    <li>Dynamic KPI dashboard</li>
                    <li>Interactive visualizations</li>
                    <li>Period comparisons (YoY, MoM)</li>
                    <li>Prescriptive analytics</li>
                    <li>Saved filter presets</li>
                    <li>Automated alerts</li>
                </ul>
            </div>
            """, unsafe_allow_html=True)
        
        with col2:
            st.markdown("""
            <div class="glass-card">
                <h3>Advanced Analytics</h3>
                <ul>
                    <li>RFM customer segmentation</li>
                    <li>Customer lifetime value</li>
                    <li>Cohort analysis</li>
                    <li>Anomaly Detection</li>
                    <li>Revenue Forecasting</li>
                    <li>PDF / Excel export</li>
                    <li>AI-Powered Insights</li>
                </ul>
            </div>
            """, unsafe_allow_html=True)
        
        st.markdown("""
        <div class="glass-card" style="margin-top: 2rem;">
            <h3>Getting Started</h3>
            <ol style="font-size: 1.1rem; line-height: 2;">
                <li><strong>Upload Data</strong> or use sample data from the sidebar</li>
                <li><strong>Apply Filters</strong> to focus on specific segments</li>
                <li><strong>Explore Tabs</strong> for different analytics views</li>
                <li><strong>Ask AI</strong> questions to get prescriptive insights</li>
                <li><strong>Export Reports</strong> in Excel or PDF format</li>
            </ol>
        </div>
        """, unsafe_allow_html=True)

if __name__ == "__main__":
    main()
