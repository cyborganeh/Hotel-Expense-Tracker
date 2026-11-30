"""Simple password gate for the Streamlit app.

The password is resolved in this order:
  1. `.streamlit/secrets.toml` -> `[auth] password = "..."`
  2. Environment variable `HOTEL_APP_PASSWORD`

No built-in fallback is allowed: the app fails closed (refuses login)
when no secret is configured, so a trivially guessable default can never
be used in production.
"""
import os

import streamlit as st


def _load_password():
    """Resolve the active password from secrets or environment; None when unset."""
    try:
        auth_section = st.secrets.get("auth")
        if auth_section and auth_section.get("password"):
            return str(auth_section["password"])
    except Exception:
        pass

    return os.environ.get("HOTEL_APP_PASSWORD") or None


# Single centered card (the block container IS the card) — no columns, so it
# cannot fall apart on narrow screens. Colors come from app tokens.
_LOGIN_CSS = """
<style>
    [data-testid="stSidebar"], [data-testid="stHeader"], [data-testid="stToolbar"] { display: none; }

    /* Canvas with a soft brass glow */
    .stApp {
        background:
            radial-gradient(90% 60% at 50% -12%, color-mix(in srgb, var(--accent) 22%, transparent) 0%, transparent 62%),
            var(--bg-main) !important;
    }
    [data-testid="stMain"] { padding-top: 8vh; }
    [data-testid="stMainBlockContainer"] {
        max-width: 440px;
        padding: 38px 36px 30px;
        background: var(--bg-card);
        border: 1px solid var(--border-subtle);
        border-radius: 20px;
        box-shadow: var(--card-shadow-hover);
    }

    /* Head */
    .login-head { text-align: center; margin-bottom: 24px; }
    .login-mark {
        width: 56px; height: 56px; margin: 0 auto 16px; border-radius: 16px;
        display: flex; align-items: center; justify-content: center;
        font-family: var(--font-serif); font-weight: 700; font-size: 26px;
        color: #17130C; background: linear-gradient(145deg, #E4C68A, #A9813F);
        box-shadow: 0 10px 26px rgba(0,0,0,0.35);
    }
    .login-name { font-family: var(--font-serif); font-size: 1.45rem; font-weight: 600; color: var(--text-main); line-height: 1; }
    .login-role {
        font-size: 0.72rem; letter-spacing: 0.16em; text-transform: uppercase;
        color: var(--accent); margin-top: 8px; font-weight: 700;
    }

    /* Body */
    .login-title { font-family: var(--font-serif); font-size: 1.3rem; font-weight: 600; color: var(--text-main); margin: 0 0 4px; }
    .login-lead { color: var(--text-muted); font-size: 0.85rem; line-height: 1.6; margin: 0 0 18px; }

    /* Native form inside the card */
    [data-testid="stForm"] { border: 0 !important; padding: 0 !important; background: transparent !important; }
    [data-testid="stForm"] [data-testid="stTextInputRootElement"] {
        border-radius: 11px !important;
        background: var(--bg-main) !important;
        border-color: var(--border-subtle) !important;
    }
    [data-testid="stForm"] [data-testid="stTextInputRootElement"]:focus-within {
        border-color: var(--accent) !important;
        box-shadow: 0 0 0 3px color-mix(in srgb, var(--accent) 22%, transparent);
        outline: 2px solid var(--accent);
        outline-offset: 1px;
    }
    [data-testid="stForm"] [data-testid="stTextInput"] button {
        min-width: 44px; min-height: 44px;
    }
    [data-testid="stForm"] input::placeholder { color: var(--text-muted) !important; }

    /* Foot */
    .login-foot {
        display: flex; justify-content: flex-end; align-items: center;
        margin-top: 20px; padding-top: 14px;
        border-top: 1px solid var(--border-subtle);
        font-size: 0.68rem; color: var(--text-muted);
    }
    .login-foot b { color: var(--accent); }

    @media (max-width: 520px) {
        [data-testid="stMain"] { padding-top: 4vh; }
        [data-testid="stMainBlockContainer"] { max-width: 100%; padding: 28px 22px 24px; }
    }
</style>
"""


def require_auth() -> bool:
    """Show a password prompt if the user is not authenticated. Returns True when authenticated."""
    if "authenticated" not in st.session_state:
        st.session_state.authenticated = False

    if st.session_state.authenticated:
        return True

    password_secret = _load_password()
    if password_secret is None:
        st.error(
            "Password belum dikonfigurasi. Set variabel lingkungan "
            "HOTEL_APP_PASSWORD atau buat .streamlit/secrets.toml dengan "
            "[auth] password, lalu mulai ulang aplikasi."
        )
        return False

    st.markdown(_LOGIN_CSS, unsafe_allow_html=True)

    st.markdown(
        """
        <div class="login-head">
            <div class="login-mark">H</div>
            <div class="login-name">Hotel</div>
            <div class="login-role">Room Division &amp; Housekeeping</div>
        </div>
        <div class="login-title">Masuk</div>
        <p class="login-lead">Monthly Expense Tracker &amp; SR Separator.</p>
        """,
        unsafe_allow_html=True,
    )

    # Theme toggle on the login card: app.py derives all tokens from
    # session_state["theme_mode"], and the sidebar radio is hidden here, so
    # expose the same switch in the card. Flipping it reruns with new tokens.
    cur_theme = st.session_state.get("theme_mode", "dark")
    want_light = st.toggle("Mode terang", value=(cur_theme == "light"), key="login_theme_toggle")
    if (want_light and cur_theme != "light") or (not want_light and cur_theme != "dark"):
        st.session_state["theme_mode"] = "light" if want_light else "dark"
        st.rerun()

    with st.form("login_form", clear_on_submit=True):
        password = st.text_input(
            "Password", type="password", placeholder="Password",
        )
        submitted = st.form_submit_button("Masuk", use_container_width=True, type="primary")
        if submitted:
            if password and password == password_secret:
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("Password salah. Coba lagi.", icon="🚫")

    st.markdown(
        """
        <div class="login-foot"><span>v2.1 &middot; <b>2026</b></span></div>
        """,
        unsafe_allow_html=True,
    )
    return False


def logout_button() -> None:
    """Render a logout button in the sidebar."""
    if st.sidebar.button("🔒 Log out", key="logout_button"):
        st.session_state.authenticated = False
        st.rerun()


if __name__ == "__main__":
    # guard: never fall back to the weak default
    pass_val = _load_password()
    assert pass_val and pass_val != "123456", "weak default fallback must not exist"
    print("auth self-check ok")
