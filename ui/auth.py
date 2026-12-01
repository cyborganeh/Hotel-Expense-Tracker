"""Simple password gate for the Streamlit app.

The password is resolved in this order:
  1. `.streamlit/secrets.toml` -> `[auth] password = "..."`
  2. Environment variable `HOTEL_APP_PASSWORD`

No built-in fallback is allowed: the app fails closed (refuses login)
when no secret is configured, so a trivially guessable default can never
be used in production.
"""
import datetime
import os

import streamlit as st
import streamlit.components.v1 as components  # deprecated shim, see gate comment


def _greeting() -> str:
    hour = datetime.datetime.now().hour
    if hour < 11:
        return "Selamat pagi"
    if hour < 15:
        return "Selamat siang"
    if hour < 19:
        return "Selamat sore"
    return "Selamat malam"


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

    /* Canvas: a night seascape (moon over water, cliff villa) behind a light
       scrim. The artwork is a local SVG, so it scales without a raster asset
       and stays offline. The card is opaque, so legibility never depends on it. */
    .stApp {
        background-color: var(--bg-main) !important;
        background-image:
            radial-gradient(120% 90% at 50% 50%,
                transparent 40%,
                rgba(8, 12, 18, 0.55) 100%),
            url("/app/static/hotel_bg.svg") !important;
        background-size: 100% 100%, cover !important;
        background-position: center, center !important;
        background-repeat: no-repeat, no-repeat !important;
        background-attachment: fixed, fixed !important;
    }
    [data-testid="stMain"] { padding-top: 3.5vh; }
    [data-testid="stMainBlockContainer"] {
        max-width: 440px;
        padding: 30px 34px 24px;
        background: var(--bg-card);
        border: 1px solid var(--border-subtle);
        border-radius: 20px;
        box-shadow: var(--card-shadow-hover);
    }

    /* Head */
    .login-head { text-align: center; margin-bottom: 18px; }
    .login-mark {
        width: 56px; height: 56px; margin: 0 auto 12px; border-radius: 16px;
        display: flex; align-items: center; justify-content: center;
        font-family: var(--font-serif); font-weight: 700; font-size: 26px;
        color: #17130C; background: linear-gradient(145deg, #E4C68A, #A9813F);
        box-shadow: 0 10px 26px rgba(0,0,0,0.35);
    }
    .login-name { font-family: var(--font-serif); font-size: 1.45rem; font-weight: 600; color: var(--text-main); line-height: 1; }
    .login-role {
        font-size: 0.75rem; letter-spacing: 0.1em; text-transform: uppercase;
        color: var(--accent-fill); margin-top: 8px; font-weight: 700;
    }

    /* Body */
    /* !important needed: Streamlit's own `[data-testid=…] h1` sets 2.75rem */
    .login-title { font-family: var(--font-serif); font-size: 1.3rem !important; font-weight: 600; color: var(--text-main); margin: 0 0 4px !important; }
    .login-lead { color: var(--text-muted); font-size: 0.85rem; line-height: 1.6; margin: 0 0 14px; }
    /* the lang-setting frame must not consume layout height (or flex gap) */
    [data-testid="stElementContainer"]:has([data-testid="stIFrame"]) { display: none !important; }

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
        margin-top: 14px; padding-top: 12px;
        border-top: 1px solid var(--border-subtle);
        font-size: 0.76rem; color: var(--text-muted);
    }
    .login-foot b { color: var(--accent-fill); }

    /* Recovery / help line under the form */
    .login-help {
        text-align: center; margin-top: 14px;
        font-size: 0.8rem; color: var(--text-muted);
    }
    .login-help b { color: var(--accent-fill); font-weight: 600; }

    /* Login submit uses Streamlit's primaryFormSubmit test id. */
    [data-testid="stBaseButton-primaryFormSubmit"] {
        background: linear-gradient(180deg, #D9B673, #BE9957) !important;
        color: #17130C !important;
        box-shadow: none !important;
    }
    [data-testid="stBaseButton-primaryFormSubmit"] * {
        color: #17130C !important;
    }
    [data-testid="stBaseButton-primaryFormSubmit"] p,
    [data-testid="stBaseButton-primaryFormSubmit"] p * {
        color: #17130C !important;
    }
    [data-testid="stBaseButton-primaryFormSubmit"]:focus-visible {
        outline: 3px solid var(--text-main) !important;
        outline-offset: 3px;
    }

    /* Error alert: strong danger treatment, recovers by sight */
    .stApp:has([data-testid="stAlert"]) [data-testid="stAlert"] {
        border-left: 4px solid #C2472E;
    }

    @media (max-width: 520px) {
        [data-testid="stMain"] { padding-top: 2.5vh; }
        [data-testid="stMainBlockContainer"] { max-width: 100%; padding: 24px 20px 20px; }
    }

    /* ── Overdrive/delight: spring + morph ── */
    /* Card entrance: spring-eased rise with slight blur-in */
    [data-testid="stMainBlockContainer"] {
        animation: cardIn .7s cubic-bezier(.22, 1, .36, 1) both;
    }
    @keyframes cardIn {
        from { opacity: 0; transform: translateY(22px) scale(.985); filter: blur(6px); }
        to   { opacity: 1; transform: none; filter: none; }
    }

    /* Mark draws in with a spin-up, name staggers after */
    .login-mark {
        animation: markIn .55s cubic-bezier(.22, 1, .36, 1) .12s both;
    }
    @keyframes markIn {
        from { opacity: 0; transform: scale(.6) rotate(-14deg); }
        to   { opacity: 1; transform: none; }
    }
    .login-name, .login-role, .login-title, .login-lead {
        animation: fadeUp .5s cubic-bezier(.22, 1, .36, 1) both;
    }
    .login-name { animation-delay: .16s; }
    .login-role { animation-delay: .24s; }
    .login-title { animation-delay: .32s; }
    .login-lead { animation-delay: .40s; }
    @keyframes fadeUp {
        from { opacity: 0; transform: translateY(10px); }
        to   { opacity: 1; transform: none; }
    }

    /* Greeting count-up: each word pops in sequence */
    .greet { display: inline-block; }
    .greet span {
        display: inline-block; opacity: 0;
        animation: wordPop .4s cubic-bezier(.22, 1, .36, 1) forwards;
    }
    @keyframes wordPop {
        to { opacity: 1; transform: none; }
    }

    /* Focus: spring lift + glow (plays on every focus-within) */
    [data-testid="stForm"] [data-testid="stTextInputRootElement"] {
        transition: transform .35s cubic-bezier(.22, 1, .36, 1),
                    box-shadow .35s cubic-bezier(.22, 1, .36, 1),
                    border-color .25s ease;
        transform-origin: center;
    }
    [data-testid="stForm"] [data-testid="stTextInputRootElement"]:focus-within {
        transform: translateY(-1px);
        box-shadow: 0 0 0 3px color-mix(in srgb, var(--accent) 26%, transparent),
                    0 10px 24px rgba(0,0,0,.25);
    }

    /* Submit button: spring press + successful lift */
    [data-testid="stFormSubmitButton"] button[kind="primary"] {
        transition: transform .3s cubic-bezier(.22, 1, .36, 1),
                    box-shadow .3s cubic-bezier(.22, 1, .36, 1);
    }
    [data-testid="stFormSubmitButton"] button[kind="primary"]:active {
        transform: scale(.97);
    }

    /* Honor reduced-motion */
    @media (prefers-reduced-motion: reduce) {
        .stApp { animation: none !important; }
        [data-testid="stMainBlockContainer"],
        .login-mark, .login-name, .login-role, .login-title, .login-lead,
        .greet span {
            animation: none !important;
            opacity: 1 !important;
        }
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

    # Play the entrance choreography only on the first visit; routine logins
    # are instant. (Session flag persists across reruns for the same session.)
    if not st.session_state.get("anim_played", False):
        st.session_state.anim_played = True
    else:
        st.markdown(
            "<style>"
            "[data-testid='stMainBlockContainer'],.login-mark,.login-name,"
            ".login-role,.login-title,.login-lead,.greet span"
            "{animation:none!important;opacity:1!important}"
            "</style>",
            unsafe_allow_html=True,
        )

    # Streamlit has no API for <html lang>; set it from a zero-height frame so
    # screen readers use an Indonesian voice for the gate's native widgets.
    # ponytail: components.v1.html is deprecated (st.iframe can't run inline JS —
    # its data: frame loses parent access), but it is the only way to set <html lang>.
    # Upgrade path: app/static/lang.html + server.enableStaticServing if st.iframe goes.
    components.html(
        "<script>try{parent.document.documentElement.lang='id'}catch(e){}</script>",
        height=0,
    )

    greeting = _greeting()
    greet_spans = " ".join(
        f'<span style="animation-delay:{0.10 + i * 0.07:.2f}s">{w}</span>'
        for i, w in enumerate(greeting.split())
    )

    st.markdown(
        """
        <div role="main" lang="id" aria-label="Masuk">
        <div class="login-head">
            <div class="login-mark" aria-hidden="true">H</div>
            <div class="login-name">Hotel</div>
            <div class="login-role">Divisi Kamar &amp; Tata Graha</div>
        </div>
        <h1 class="login-title">Masuk</h1>
        <p class="login-lead"><span class="greet">%s</span> &mdash; Kelola rekonsiliasi biaya bulanan, permintaan barang gudang (SR), dan biaya kamar harian.</p>
        </div>
        """ % greet_spans,
        unsafe_allow_html=True,
    )

    # Theme toggle on the login card: app.py derives all tokens from
    # session_state["theme_mode"], and the sidebar radio is hidden here, so
    # expose the same switch in the card. Flipping it reruns with new tokens.
    cur_theme = st.session_state.get("theme_mode", "dark")
    want_light = st.toggle("Mode terang", value=(cur_theme == "light"), key="login_theme_toggle")
    if (want_light and cur_theme != "light") or (not want_light and cur_theme != "dark"):
        _mode = "light" if want_light else "dark"
        st.session_state["theme_mode"] = _mode
        st.session_state["_theme_intent"] = _mode
        st.rerun()

    with st.form("login_form"):
        password = st.text_input(
            "Kata sandi", type="password", placeholder="Masukkan kata sandi",
            key="login_password",
        )
        submitted = st.form_submit_button("Masuk", use_container_width=True, type="primary")
        if submitted:
            if password and password == password_secret:
                st.session_state.authenticated = True
                st.session_state.just_logged_in = True
                st.session_state.pop("login_password", None)
                st.rerun()
            else:
                st.error("Kata sandi tidak sesuai. Periksa kembali ejaan dan Caps Lock, lalu coba lagi.")

    st.markdown(
        """
        <div class="login-help">Lupa kata sandi? Minta bantuan <b>administrator aplikasi</b>.</div>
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
