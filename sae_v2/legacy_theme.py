"""Thème de la première version Survey Analytics pour l'interface Python V2."""
from html import escape
import streamlit as st

NAV_PAGES = [
    "01  Données & qualité",
    "02  Regroupements",
    "03  Cibles d’analyse",
    "04  Tableaux & tests",
    "05  Sauvegarde",
]

V1_CSS = """
<style>
:root{--navy:#132437;--navy2:#213b52;--orange:#ed7446;--ink:#17283a;--muted:#69788b;--line:#e4e8ed;--surface:#f6f8fb}
[data-testid="stAppViewContainer"],[data-testid="stMain"]{background:var(--surface)!important;color:var(--ink);font-family:Inter,system-ui,-apple-system,'Segoe UI',sans-serif}
[data-testid="stHeader"]{background:transparent!important;height:82px!important;z-index:9999!important}
[data-testid="stHeader"] [data-testid="stToolbar"]{display:none}
[data-testid="stMainBlockContainer"]{padding:115px clamp(20px,4vw,65px) 34px!important;max-width:1530px!important}
.v1-topbar{position:fixed;top:0;left:0;z-index:9980;width:100vw;height:82px;box-sizing:border-box;display:flex;align-items:center;justify-content:space-between;background:#fff;border-bottom:1px solid var(--line);padding:0 34px;pointer-events:none}
.v1-brand{display:flex;align-items:center;gap:14px}
.v1-logo{width:48px;height:48px;border-radius:14px;background:var(--navy);color:#fff;font-size:28px;display:flex;align-items:center;justify-content:center;font-weight:800;line-height:1}
.v1-logo em{font-style:normal;color:var(--orange)}
.v1-name{font-size:20px;font-weight:800;letter-spacing:-.6px;color:var(--ink)}
.v1-tagline{font-size:10px;font-weight:750;letter-spacing:1.2px;color:var(--muted)}
.v1-status{display:flex;gap:8px;align-items:center;font-size:12px;color:#53647a}
.v1-status i{width:8px;height:8px;border-radius:50%;background:#37b690}
[data-testid="stSidebar"]{background:var(--navy)!important;top:82px!important;height:calc(100dvh - 82px)!important;border:0!important}
[data-testid="stSidebar"]>div,[data-testid="stSidebar"] [data-testid="stSidebarContent"]{background:var(--navy)!important}
[data-testid="stSidebar"] [data-testid="stSidebarContent"]{padding:30px 13px 20px!important}
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p,[data-testid="stSidebar"] label{color:#c8d3de!important}
.v1-eyebrow{font-weight:750;letter-spacing:2px;color:#90a9bc;font-size:11px;padding:0 13px;margin:0 0 23px}
[data-testid="stSidebar"] [data-testid="stRadio"]>label{display:none}
[data-testid="stSidebar"] [role=radiogroup]{gap:7px!important}
[data-testid="stSidebar"] [role=radiogroup] label{display:flex;padding:12px;border-radius:9px;background:transparent;min-height:46px;cursor:pointer}
[data-testid="stSidebar"] [role=radiogroup] label:hover{background:#1d3449}
[data-testid="stSidebar"] [role=radiogroup] label:has(input:checked){background:var(--navy2)!important;box-shadow:inset 3px 0 var(--orange)}
[data-testid="stSidebar"] [role=radiogroup] label:has(input:checked) p{color:white!important;font-weight:750}
[data-testid="stSidebar"] [role=radiogroup] label [data-testid="stRadioButtonIcon"]{display:none!important}
[data-testid="stSidebar"] [role=radiogroup] label [data-testid="stMarkdownContainer"] p{font-size:13px;line-height:1.35}
.v1-privacy{background:#1d3449;border-radius:12px;padding:18px;margin:26px 0 8px;color:#d8e4ec;font-size:12px;line-height:1.55}
.v1-privacy b{color:#fff}
.v1-privacy-foot{color:#92a9bc;font-size:11px}
.v1-overline{font-weight:800;letter-spacing:2px;font-size:11px;color:var(--orange);text-transform:uppercase}
.v1-section{margin:4px 0 26px}
.v1-section h1{font-size:clamp(26px,3vw,35px);line-height:1.22;letter-spacing:-1.2px;margin:8px 0 11px;font-weight:790;color:var(--ink)}
.v1-section p{color:var(--muted);margin:0;font-size:15px}
.v1-pill{display:inline-block;margin-top:12px;border-radius:50px;border:1px solid #f3c4b4;color:#ba4f2f;background:#fff2eb;padding:8px 15px;font-size:12px;font-weight:700}
.v1-lozenge{font-size:10px;font-weight:800;letter-spacing:1.6px;color:#bf5d38;margin:0 0 8px}
.v1-subtitle{color:var(--ink);font-size:19px;font-weight:780;letter-spacing:-.4px;margin:13px 0 8px}
.v1-footer{border-top:1px solid var(--line);color:#7d8994;font-size:11px;padding-top:20px;margin-top:50px}
[data-testid="stVerticalBlockBorderWrapper"]{background:#fff;border-color:var(--line)!important;border-radius:15px!important;box-shadow:0 6px 25px rgba(25,50,72,.035)}
[data-testid="stVerticalBlockBorderWrapper"]:has(.v1-lozenge){background:#fff7f2!important;border-color:#ffe4d7!important}
[data-testid="stMetric"]{background:var(--surface);padding:16px;border-radius:11px}
[data-testid="stMetricValue"]{font-size:26px;font-weight:800;color:var(--navy)}
[data-testid="stMain"] h2,[data-testid="stMain"] h3{color:var(--ink);letter-spacing:-.4px}
[data-testid="stMain"] button[kind=primary],[data-testid="stMain"] [data-testid=stBaseButton-primary]{background:var(--orange)!important;border-color:var(--orange)!important;color:#fff!important;font-weight:750;border-radius:8px;min-height:43px}
[data-testid="stMain"] button[kind=primary]:hover,[data-testid="stMain"] [data-testid=stBaseButton-primary]:hover{background:#d95d35!important;border-color:#d95d35!important}
[data-testid="stMain"] button[kind=secondary],[data-testid="stMain"] [data-testid=stBaseButton-secondary]{border-radius:8px!important;font-weight:700;border-color:#c9d4de!important;background:#fff!important;color:var(--navy2)!important}
[data-testid="stMain"] button[kind=secondary]:hover{border-color:var(--orange)!important;background:#fff7f2!important}
[data-testid="stMain"] [data-testid=stDataFrame]{border-radius:10px;background:#fff}
[data-testid="stMain"] [data-testid=stAlert]{border-radius:10px}
@media(max-width:850px){.v1-topbar{padding:0 13px 0 65px}.v1-status{display:none}.v1-name{font-size:18px}.v1-tagline{font-size:9px}[data-testid=stMainBlockContainer]{padding-left:16px!important;padding-right:16px!important}}
</style>
"""


def render_topbar() -> None:
    st.markdown(V1_CSS, unsafe_allow_html=True)
    st.markdown(
        '<header class="v1-topbar" aria-label="En-tête de l’application">'
        '<div class="v1-brand"><span class="v1-logo">S<em>.</em></span>'
        '<div><div class="v1-name">Survey Analytics</div>'
        '<div class="v1-tagline">PROTOTYPE SAÉ · ANALYSE D’ENQUÊTES</div></div></div>'
        '<div class="v1-status"><i></i>Environnement de démonstration</div>'
        '</header>', unsafe_allow_html=True,
    )


def section_heading(step: str, heading: str, description: str, pill: str = "") -> None:
    badge = '<span class="v1-pill">' + escape(pill) + '</span>' if pill else ""
    st.markdown(
        '<div class="v1-section"><div class="v1-overline">' + escape(step) + '</div>'
        '<h1>' + escape(heading) + '</h1>'
        '<p>' + escape(description) + '</p>' + badge + '</div>',
        unsafe_allow_html=True,
    )


def sidebar_footer() -> None:
    st.markdown(
        '<div class="v1-privacy"><b>Confidentialité</b><p>'
        'Résultats agrégés uniquement. Les petites cellules sont entièrement masquées.'
        '</p></div><div class="v1-privacy-foot">'
        'Projet pédagogique — sans affiliation officielle.</div>',
        unsafe_allow_html=True,
    )


def page_footer() -> None:
    st.markdown(
        '<footer class="v1-footer">SAÉ 5.01 / 6.01 · '
        'Conception et démonstration d’un outil décisionnel · Données d’exemple fictives'
        '</footer>', unsafe_allow_html=True,
    )
