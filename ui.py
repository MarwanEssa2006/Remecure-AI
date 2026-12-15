"""Presentation helpers for the Streamlit app: style, header, step strip, document register rows (no business logic)."""
import html

import streamlit as st

INK, SLATE, LINE, MIST, INDIGO = "#1A2238", "#5A6377", "#DCE1EA", "#F3F5F9", "#33449A"
FIX, CHECK, DONE = "#B3261E", "#9A5B00", "#1E7A46"

_CSS = f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600&display=swap');
html, body, .stApp, .stMarkdown, .stMarkdown p, label, input, textarea, button, h1, h2, h3, h4, h5, h6,
[data-testid="stWidgetLabel"] p, [data-testid="stCaptionContainer"], [data-testid="stExpander"] summary p {{
  font-family: "IBM Plex Sans", "Segoe UI", system-ui, sans-serif !important;
}}
.stApp {{ color: {INK}; }}
.block-container {{ max-width: 1180px; padding-top: 2.2rem; padding-bottom: 4rem; }}
[data-testid="stAppDeployButton"], [data-testid="stDecoration"] {{ display: none; }}
h1, h2, h3, h4 {{ color: {INK}; letter-spacing: -0.01em; }}
h3 {{ font-weight: 600 !important; font-size: 1.3rem !important; }}
h4 {{ font-weight: 600 !important; font-size: 1.05rem !important; margin-top: .4rem; }}
[data-testid="stCaptionContainer"] {{ color: {SLATE}; }}
/* numbers line up in amounts and specifications */
input, td, [data-testid="stMarkdownContainer"] {{ font-variant-numeric: tabular-nums; }}

/* header */
.rm-head {{ display: flex; align-items: baseline; gap: 1rem; border-bottom: 1px solid {LINE}; padding-bottom: .9rem; margin-bottom: 1.2rem; }}
.rm-head h1 {{ font-size: 1.7rem; font-weight: 600; margin: 0; padding: 0; }}
.rm-head p {{ margin: 0; color: {SLATE}; font-size: .95rem; }}

/* step strip: the workflow is a real sequence */
.rm-steps {{ display: flex; gap: 0; margin: 0 0 1.6rem 0; font-size: .92rem; }}
.rm-step {{ flex: 1; padding: .55rem .2rem .5rem 0; border-top: 3px solid {LINE}; color: {SLATE}; }}
.rm-step b {{ font-weight: 600; margin-right: .35rem; }}
.rm-step.done {{ border-top-color: {INDIGO}; color: {INK}; }}
.rm-step.now {{ border-top-color: {INDIGO}; color: {INDIGO}; font-weight: 600; }}

/* section titles */
.rm-sec {{ margin: 2rem 0 .3rem 0; font-size: 1.3rem; font-weight: 600; color: {INK}; }}
.rm-sec span {{ color: {INDIGO}; margin-right: .5rem; }}
.rm-sub {{ color: {SLATE}; margin: 0 0 1rem 0; font-size: .95rem; }}

/* document register: ruled rows, not cards */
.rm-doc-name {{ font-weight: 600; font-size: 1.02rem; margin: 0; }}
.rm-doc-what {{ color: {SLATE}; font-size: .88rem; margin: .1rem 0 0 0; }}
.rm-status {{ font-size: .9rem; font-weight: 500; margin: .15rem 0 0 0; }}
.rm-status.ready {{ color: {DONE}; }}
.rm-status.blocked {{ color: {FIX}; }}
.rm-status.wait {{ color: {SLATE}; }}
.rm-status.stale {{ color: {CHECK}; }}
hr.rm-rule {{ border: none; border-top: 1px solid {LINE}; margin: .7rem 0; }}

/* buttons: quiet secondary, solid primary */
.stButton button, .stDownloadButton button {{ border-radius: 6px; font-weight: 500; }}
[data-testid="stSidebar"] {{ border-right: 1px solid {LINE}; }}
@media (prefers-reduced-motion: reduce) {{ * {{ transition: none !important; animation: none !important; }} }}
</style>
"""


def inject_css():
    st.markdown(_CSS, unsafe_allow_html=True)


def header(title, subtitle):
    st.markdown(f'<div class="rm-head"><h1>{html.escape(title)}</h1><p>{html.escape(subtitle)}</p></div>',
                unsafe_allow_html=True)


def steps(current):
    """current: 1 = upload, 2 = review, 3 = generate."""
    names = ("Upload TDS", "Review data", "Generate documents")
    cells = []
    for i, name in enumerate(names, 1):
        cls = "done" if i < current else "now" if i == current else ""
        cells.append(f'<div class="rm-step {cls}"><b>{i}</b>{html.escape(name)}</div>')
    st.markdown(f'<div class="rm-steps">{"".join(cells)}</div>', unsafe_allow_html=True)


def section(number, title, subtitle=""):
    sub = f'<p class="rm-sub">{html.escape(subtitle)}</p>' if subtitle else ""
    st.markdown(f'<div class="rm-sec"><span>{number}</span>{html.escape(title)}</div>{sub}', unsafe_allow_html=True)


def doc_title(container, name, what):
    container.markdown(f'<p class="rm-doc-name">{html.escape(name)}</p><p class="rm-doc-what">{html.escape(what)}</p>',
                       unsafe_allow_html=True)


def doc_status(container, kind, text):
    """kind: ready / blocked / wait / stale."""
    container.markdown(f'<p class="rm-status {kind}">{html.escape(text)}</p>', unsafe_allow_html=True)


def rule():
    st.markdown('<hr class="rm-rule">', unsafe_allow_html=True)
