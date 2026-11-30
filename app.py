"""app.py - Streamlit Web Application for Hotel.

This module is intentionally thin: it only handles app-level configuration,
theme setup, sidebar navigation, and view dispatching. All page-specific
logic lives in the `views/` package; shared data helpers live in `data/`;
shared UI helpers live in `ui/`.
"""

import os

import streamlit as st

import ui_components
from data.months import get_default_data_dir, discover_month_folders
from ui.auth import require_auth, logout_button
from ui.security import validate_data_dir
from views.monthly_tracker import render_monthly_tracker
from views.sr_separator import render_sr_separator


def _get_logo_path() -> str:
    """Return the path to the local hotel logo, or None if it does not exist."""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    local_logo = os.path.join(base_dir, "ui", "hotel.png")
    if os.path.exists(local_logo):
        return local_logo
    return None


# ---------------------------------------------------------------------------
# Page configuration
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Hotel Spending Tracker & Separator",
    page_icon="🏨",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ---------------------------------------------------------------------------
# Theme state
# ---------------------------------------------------------------------------
if "theme_mode" not in st.session_state:
    # Persist across reloads: session state dies on refresh, the query param doesn't.
    _qp_theme = st.query_params.get("theme", "dark")
    st.session_state["theme_mode"] = _qp_theme if _qp_theme in ("dark", "light") else "dark"

# ---------------------------------------------------------------------------
# Sidebar branding & theme mode choice
# ---------------------------------------------------------------------------
logo_path = _get_logo_path()
if logo_path:
    st.sidebar.image(logo_path, width=44)
st.sidebar.markdown(
    """
    <div class="sidebar-brand">
        <div class="brand-name">Hotel</div>
        <div class="brand-role">Room Division &amp; Housekeeping</div>
    </div>
    """,
    unsafe_allow_html=True,
)

_intent = st.session_state.pop("_theme_intent", None)
if _intent:
    st.session_state["theme_mode"] = _intent
    st.session_state["theme_mode_selector"] = "Light Mode" if _intent == "light" else "Dark Mode"

theme_choice = st.sidebar.radio(
    "Theme Appearance",
    ["Dark Mode", "Light Mode"],
    index=0 if st.session_state["theme_mode"] == "dark" else 1,
    horizontal=True,
    key="theme_mode_selector"
)
st.session_state["theme_mode"] = "dark" if theme_choice == "Dark Mode" else "light"
if st.query_params.get("theme") != st.session_state["theme_mode"]:
    st.query_params["theme"] = st.session_state["theme_mode"]
is_dark = st.session_state["theme_mode"] == "dark"

# Theme CSS variables. Tokens live here only; components consume var() so both
# modes stay in sync. The active token set is selected at render time because
# a script-injected html[data-theme] attribute is not reliable in Streamlit.
if is_dark:
    theme_tokens = """
        --bg-main: #0F1115;
        --bg-card: #1A1E25;
        --bg-card-hover: #222833;
        --bg-sidebar: #0B0D10;
        --text-main: #F2F4F6;
        --text-muted: #A6AEBA;
        --border-subtle: rgba(255, 255, 255, 0.14);
        --border-hover: rgba(217, 182, 115, 0.60);
        --accent: #D9B673;
        --accent-fill: #C9A45F;
        --text-on-accent: #14161A;
        --delta-pos: #86C79A;
        --delta-neg: #F09A85;
        --card-shadow: 0 1px 2px rgba(0,0,0,0.50), 0 8px 24px rgba(0,0,0,0.45);
        --card-shadow-hover: 0 2px 6px rgba(0,0,0,0.55), 0 14px 34px rgba(0,0,0,0.55);
    """
else:
    theme_tokens = """
        --bg-main: #FAF8F4;
        --bg-card: #FFFFFF;
        --bg-card-hover: #FBF8F2;
        --bg-sidebar: #F4F0E8;
        --text-main: #1B1F24;
        --text-muted: #5F6672;
        --border-subtle: #E2DCD1;
        --border-hover: rgba(169, 129, 63, 0.55);
        --accent: #A9813F;
        --accent-fill: #8E6E3E;
        --text-on-accent: #FFFFFF;
        --delta-pos: #2F7A4F;
        --delta-neg: #B4462F;
        --card-shadow: 0 1px 2px rgba(27,31,36,0.05), 0 8px 24px rgba(27,31,36,0.06);
        --card-shadow-hover: 0 2px 6px rgba(27,31,36,0.08), 0 16px 40px rgba(27,31,36,0.10);
    """

# Warm up font origins so the @import below blocks render less.
st.markdown("""
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
""", unsafe_allow_html=True)

st.markdown(f"""

<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=Playfair+Display:wght@500;600;700&display=swap');

    :root {{
{theme_tokens}
        --font-sans: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', system-ui, sans-serif;
        --font-serif: 'Playfair Display', Georgia, 'Times New Roman', serif;
        --font-mono: 'JetBrains Mono', 'Fira Code', ui-monospace, monospace;
        --radius-card: 14px;

        /* Streamlit's own theme vars -> our tokens, so native widgets/text
           follow the in-app light/dark toggle instead of config.toml. */
        --primary-color: var(--accent-fill);
        --background-color: var(--bg-main);
        --secondary-background-color: var(--bg-card);
        --text-color: var(--text-main);
        --font: var(--font-sans);
    }}
</style>
""", unsafe_allow_html=True)

if is_dark:
    st.markdown("""
    <style>
        [data-testid="stSidebar"] [data-testid="stImage"] img {
            filter: invert(1);
        }
    </style>
    """, unsafe_allow_html=True)

# Inject shared metric-card and UI CSS from ui_components
st.markdown(f"<style>{ui_components.get_metric_card_css()}</style>", unsafe_allow_html=True)

# Streamlit's base theme is fixed in .streamlit/config.toml, so light mode
# needs explicit overrides to keep native widgets legible.
# Widget-level patch layer is token-driven, so it applies in BOTH modes.
# (Injected only in light before -> native widgets kept config.toml's light
#  colors in dark mode: dark-on-dark and white-on-white text.)
st.markdown(f"<style>{ui_components.get_light_mode_css()}</style>", unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Brand shell — serif display headings, refined sidebar nav, brass actions
# (token-driven so it follows light/dark automatically)
# ---------------------------------------------------------------------------
st.markdown("""
<style>
    /* Page canvas: warm ivory (light) / deep charcoal (dark) from tokens */
    .stApp { background: var(--bg-main) !important; }
    .stApp, .stApp * { font-variant-numeric: tabular-nums; }

    /* Streamlit ships outline:none on focus — restore a visible keyboard ring */
    .stApp :focus-visible {
        outline: 2px solid var(--accent) !important;
        outline-offset: 2px !important;
    }
    .stApp button:focus-visible,
    .stApp [role="radio"]:focus-visible,
    .stApp [data-testid="stFormSubmitButton"] button:focus-visible {
        outline: 3px solid var(--accent) !important;
        outline-offset: 2px !important;
    }

    /* Display typography */
    .main-header, h1, h2, .sidebar-brand .brand-name {
        font-family: var(--font-serif) !important;
        font-weight: 600 !important;
        letter-spacing: -0.01em !important;
    }

    /* Sidebar shell */
    [data-testid="stSidebar"] { background: var(--bg-sidebar) !important; }
    .sidebar-brand { border-bottom: 1px solid var(--border-subtle) !important; }
    .sidebar-brand .brand-role {
        text-transform: uppercase; letter-spacing: 0.14em;
        font-size: 0.66rem !important; color: var(--accent) !important;
        margin-top: 3px;
    }

    /* Native radio -> pill navigation */
    [data-testid="stSidebar"] [data-testid="stRadio"] > div[role="radiogroup"] {
        gap: 4px;
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] label {
        background: transparent !important;
        border: 1px solid transparent;
        border-radius: 10px;
        padding: 9px 12px !important;
        transition: background 160ms ease, border-color 160ms ease;
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] label:hover {
        background: var(--bg-card);
        border-color: var(--border-subtle);
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) {
        background: var(--bg-card);
        border-color: var(--border-subtle);
        box-shadow: var(--card-shadow);
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) p {
        color: var(--text-main) !important;
        font-weight: 600 !important;
    }

    /* Primary action = brass */
    [data-testid="stBaseButton-primary"],
    [data-testid="stBaseButton-primaryFormSubmit"],
    .stFormSubmitButton button[kind="primary"] {
        background: linear-gradient(180deg, var(--accent), var(--accent-fill)) !important;
        border: 1px solid rgba(0,0,0,0.06) !important;
        color: var(--text-on-accent) !important;
        border-radius: 11px !important;
        font-weight: 600 !important;
        letter-spacing: 0.01em;
        box-shadow: 0 8px 20px rgba(176,141,87,0.28) !important;
        transition: transform 160ms ease, box-shadow 160ms ease;
    }
    [data-testid="stBaseButton-primary"]:hover,
    [data-testid="stBaseButton-primaryFormSubmit"]:hover,
    .stFormSubmitButton button[kind="primary"]:hover {
        transform: translateY(-1px);
        box-shadow: 0 12px 26px rgba(176,141,87,0.36) !important;
    }
    /* Streamlit wraps button labels in spans — force the readable label color */
    [data-testid="stBaseButton-primary"] *,
    [data-testid="stBaseButton-primaryFormSubmit"] *,
    .stFormSubmitButton button[kind="primary"] * {
        color: var(--text-on-accent) !important;
    }
    [data-testid="stBaseButton-secondary"] {
        border-radius: 11px !important;
        border-color: var(--border-subtle) !important;
        background: var(--bg-card) !important;
    }

    /* Inputs */
    [data-baseweb="input"] > div, [data-baseweb="select"] > div,
    [data-testid="stTextInputRootElement"] {
        border-radius: 11px !important;
    }

    /* Tabs: quiet underline in brass */
    .stTabs [role="tab"][aria-selected="true"] {
        color: var(--accent) !important;
        border-bottom: 2px solid var(--accent) !important;
    }

    /* Multi-select: keep the field dark/light with the rest, chips on brass */
    [data-testid="stMultiSelectTagsContainer"] span[role="group"] {
        background-color: var(--bg-card) !important;
        color: var(--text-main) !important;
    }
    [data-testid="stMultiSelectTagsContainer"] span[role="group"] > span {
        background-color: var(--accent-fill) !important;
    }
    [data-testid="stMultiSelectTagsContainer"] span[role="group"] > span,
    [data-testid="stMultiSelectTagsContainer"] span[role="group"] span {
        color: var(--text-on-accent) !important;
        font-weight: 600;
    }
</style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Authentication gate — after the theme so the login card inherits the tokens
# ---------------------------------------------------------------------------
if not require_auth():
    st.stop()

if st.session_state.pop("just_logged_in", False):
    st.toast("Selamat datang — selamat bekerja.")

# ---------------------------------------------------------------------------
# Data directory setup
# ---------------------------------------------------------------------------
if "selected_data_dir" not in st.session_state:
    try:
        st.session_state.selected_data_dir = get_default_data_dir()
    except Exception:
        st.session_state.selected_data_dir = os.path.join(os.path.expanduser("~"), "Documents", "Business Review")

BASE_REVIEW_DIR = st.session_state.selected_data_dir
st.session_state.selected_data_dir = os.path.normpath(BASE_REVIEW_DIR)

if os.path.exists(BASE_REVIEW_DIR):
    data_dir_error = validate_data_dir(BASE_REVIEW_DIR)
    if data_dir_error:
        st.sidebar.error(data_dir_error)

MONTH_FOLDERS = discover_month_folders(BASE_REVIEW_DIR)
has_local_folder = os.path.exists(BASE_REVIEW_DIR)

# ---------------------------------------------------------------------------
# Sidebar navigation
# ---------------------------------------------------------------------------
app_mode = st.sidebar.radio(
    "Application Mode",
    ["💰 Monthly Expense Tracker", "📦 Stock Request (SR) Separator"],
    index=0
)
st.sidebar.divider()

# ---------------------------------------------------------------------------
# Logout
# ---------------------------------------------------------------------------
logout_button()

# ---------------------------------------------------------------------------
# Dispatch
# ---------------------------------------------------------------------------
if app_mode == "📦 Stock Request (SR) Separator":
    render_sr_separator()
else:
    render_monthly_tracker()
