"""CCIS Graduate Tracer & Curriculum Assessment — Editorial Interactive Dashboard.

Replicates the exact 19 graphical visualizations (Figures 3–21), KPIs, and Chapter IV
statistical outputs from the Excel Dashboard sheet in a bespoke editorial layout
with live cohort filtering, inline display controls (no sidebar), and smooth
direction-aware scroll animations.
"""

from __future__ import annotations

from pathlib import Path

import streamlit as st

from charts import (
    NAVY,
    PLOTLY_CONFIG,
    STEEL,
    TEAL,
    build_fig3_stacked_year_program,
    build_fig20_section_means,
    build_horizontal_bar,
    build_likert_error_bar,
    build_pie_chart,
    build_vertical_bar,
    render_fig14_matrix_html,
    render_fig21_spearman_html,
)
from data_loader import (
    STATUS_ORDER,
    compute_dashboard_data,
    load_from_excel,
    load_respondents_csv,
)

st.set_page_config(
    page_title="CCIS Graduate Tracer & Curriculum Assessment",
    page_icon="📊",
    layout="wide",
)

# =============================================================================
# EDITORIAL TYPOGRAPHY, ZERO-SIDEBAR CHROME REMOVAL & ARCHITECTURAL STYLING
# =============================================================================
st.markdown(
    """
    <style>
      @import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@500;600;700&family=Newsreader:ital,opsz,wght@0,6..72,500;0,6..72,600;0,6..72,700;1,6..72,400&family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap');

      /* Completely remove sidebar and the >> expand chevron button */
      section[data-testid="stSidebar"],
      [data-testid="collapsedControl"],
      [data-testid="stExpandSidebarButton"],
      [data-testid="stSidebarCollapsedControl"],
      div[data-testid="stSidebarNav"] {
        display: none !important;
        visibility: hidden !important;
        width: 0 !important;
        min-width: 0 !important;
      }

      /* Hide top header chrome clutter while keeping clean breathing room */
      header[data-testid="stHeader"] {
        background: transparent !important;
        height: 0.75rem !important;
      }

      html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
        color: #14233C;
      }

      .stApp {
        background-color: #F8F7F4;
      }

      .block-container {
        padding-top: 1.4rem;
        padding-bottom: 3.5rem;
        max-width: 1440px;
      }

      /* Editorial Masthead */
      .masthead {
        background: #FFFFFF;
        border: 1px solid #E5E2DC;
        border-radius: 12px;
        overflow: hidden;
        margin-bottom: 16px;
        box-shadow: 0 1px 3px rgba(20, 35, 60, 0.04);
      }
      .masthead-accent {
        height: 4px;
        width: 100%;
        background: linear-gradient(90deg, #14233C 0%, #14233C 72%, #2A9D8F 72%, #2A9D8F 100%);
      }
      .masthead-inner {
        padding: 22px 28px 20px 28px;
        display: flex;
        justify-content: space-between;
        align-items: flex-end;
        flex-wrap: wrap;
        gap: 18px;
      }
      .masthead-eyebrow {
        font-size: 10.5px;
        font-weight: 700;
        letter-spacing: 0.12em;
        text-transform: uppercase;
        color: #2A9D8F;
        margin-bottom: 6px;
      }
      .masthead-title {
        font-family: 'Newsreader', Georgia, serif;
        font-size: 32px;
        font-weight: 600;
        color: #14233C;
        letter-spacing: -0.02em;
        line-height: 1.12;
        margin: 0;
      }
      .masthead-sub {
        font-size: 13px;
        color: #646D7A;
        margin-top: 7px;
        line-height: 1.45;
      }
      .dossier-box {
        display: flex;
        align-items: stretch;
        gap: 18px;
        background: #FAF9F6;
        border: 1px solid #E5E2DC;
        border-radius: 8px;
        padding: 10px 16px;
      }
      .dossier-item {
        display: flex;
        flex-direction: column;
        justify-content: center;
      }
      .dossier-divider {
        width: 1px;
        background: #E5E2DC;
      }
      .dossier-label {
        font-size: 9.5px;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.09em;
        color: #646D7A;
      }
      .dossier-val {
        font-family: 'JetBrains Mono', monospace;
        font-size: 15px;
        font-weight: 700;
        color: #14233C;
        margin-top: 2px;
      }
      .status-dot {
        display: inline-block;
        width: 7px;
        height: 7px;
        border-radius: 50%;
        margin-right: 6px;
        vertical-align: middle;
      }
      .dot-teal { background: #2A9D8F; }
      .dot-amber { background: #E9A84C; }

      /* Architectural Metric Ledger (6 KPIs in one refined hairline strip) */
      .kpi-ledger {
        display: grid;
        grid-template-columns: repeat(6, minmax(0, 1fr));
        background: #FFFFFF;
        border: 1px solid #E5E2DC;
        border-radius: 12px;
        overflow: hidden;
        box-shadow: 0 1px 3px rgba(20, 35, 60, 0.04);
        margin-bottom: 16px;
      }
      @media (max-width: 1100px) {
        .kpi-ledger { grid-template-columns: repeat(3, minmax(0, 1fr)); }
      }
      @media (max-width: 640px) {
        .kpi-ledger { grid-template-columns: repeat(2, minmax(0, 1fr)); }
      }
      .kpi-cell {
        padding: 16px 18px 15px 18px;
        border-right: 1px solid #ECEAE4;
        border-bottom: 1px solid #ECEAE4;
        transition: background-color 0.18s ease;
        position: relative;
      }
      .kpi-cell:last-child { border-right: none; }
      .kpi-cell:hover { background-color: #FCFBF9; }
      .kpi-top {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 8px;
      }
      .kpi-idx {
        font-family: 'JetBrains Mono', monospace;
        font-size: 10px;
        font-weight: 600;
        color: #9AA3AF;
      }
      .kpi-tag {
        font-size: 10px;
        font-weight: 700;
        letter-spacing: 0.06em;
        text-transform: uppercase;
        color: #646D7A;
      }
      .kpi-num {
        font-family: 'JetBrains Mono', monospace;
        font-size: 26px;
        font-weight: 700;
        color: #14233C;
        letter-spacing: -0.02em;
        line-height: 1.1;
      }
      .kpi-meta {
        font-size: 11.5px;
        color: #646D7A;
        margin-top: 5px;
      }
      .kpi-bar-track {
        height: 3px;
        background: #ECEAE4;
        border-radius: 99px;
        margin-top: 10px;
        overflow: hidden;
      }
      .kpi-bar-fill {
        height: 100%;
        border-radius: 99px;
        transition: width 0.45s cubic-bezier(0.22, 1, 0.36, 1);
      }

      /* Editorial Chapter Dividers */
      .chapter-divider {
        display: flex;
        align-items: baseline;
        gap: 14px;
        margin: 28px 0 14px 0;
        padding-bottom: 8px;
        border-bottom: 1px solid #DFDCD5;
      }
      .chapter-num {
        font-family: 'JetBrains Mono', monospace;
        font-size: 12px;
        font-weight: 700;
        color: #2A9D8F;
        letter-spacing: 0.06em;
      }
      .chapter-title {
        font-family: 'Newsreader', Georgia, serif;
        font-size: 22px;
        font-weight: 600;
        color: #14233C;
        letter-spacing: -0.015em;
      }
      .chapter-figs {
        margin-left: auto;
        font-family: 'JetBrains Mono', monospace;
        font-size: 10.5px;
        font-weight: 600;
        color: #646D7A;
        background: #EFECE6;
        padding: 3px 9px;
        border-radius: 999px;
        letter-spacing: 0.04em;
      }

      /* Crisp White Editorial Cards for Charts & Controls */
      div[data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF;
        border: 1px solid #E5E2DC !important;
        border-radius: 10px !important;
        box-shadow: 0 1px 2px rgba(20, 35, 60, 0.035);
        transition: box-shadow 0.25s ease, border-color 0.25s ease;
      }
      div[data-testid="stVerticalBlockBorderWrapper"]:hover {
        border-color: #D2CEC5 !important;
        box-shadow: 0 4px 12px rgba(20, 35, 60, 0.06);
      }

      /* Matrix table hover */
      .mtx-row:hover .mtx-label { background: #FAF9F6 !important; }
      .mtx-cell { transition: filter 0.15s ease; cursor: default; }
      .mtx-cell:hover { filter: brightness(0.93); }

      /* Methodology Footnote */
      .dash-notes {
        background: #FFFFFF;
        border: 1px solid #E5E2DC;
        border-left: 3px solid #14233C;
        border-radius: 8px;
        padding: 14px 18px;
        font-size: 12px;
        color: #525B68;
        margin-top: 22px;
        line-height: 1.55;
      }

      /* Refined Tabs */
      button[data-baseweb="tab"] {
        font-family: 'Plus Jakarta Sans', sans-serif;
        font-weight: 600;
        font-size: 13px;
        color: #646D7A;
      }
      button[data-baseweb="tab"][aria-selected="true"] {
        color: #14233C !important;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


def _inject_scroll_animations() -> None:
    """Attach a direction-aware IntersectionObserver to all charts and matrix cards.

    Smoothly animates graphs into view whether the user scrolls DOWN or UP,
    and automatically observes newly rendered charts on tab/filter updates.
    """
    st.html(
        """
        <script>
        (function() {
          const doc = document;
          const win = window;
          const STYLE_ID = 'ccis-scroll-anim-styles';

          if (!doc.getElementById(STYLE_ID)) {
            const style = doc.createElement('style');
            style.id = STYLE_ID;
            style.textContent = `
              .ccis-reveal {
                will-change: opacity, transform;
                transition: opacity 0.54s cubic-bezier(0.22, 1, 0.36, 1),
                            transform 0.58s cubic-bezier(0.22, 1, 0.36, 1);
              }
              .ccis-hidden-down {
                opacity: 0 !important;
                transform: translateY(28px) scale(0.985) !important;
              }
              .ccis-hidden-up {
                opacity: 0 !important;
                transform: translateY(-28px) scale(0.985) !important;
              }
              .ccis-visible {
                opacity: 1 !important;
                transform: translateY(0) scale(1) !important;
              }
              @media (prefers-reduced-motion: reduce) {
                .ccis-reveal, .ccis-hidden-down, .ccis-hidden-up, .ccis-visible {
                  opacity: 1 !important;
                  transform: none !important;
                  transition: none !important;
                }
              }
            `;
            doc.head.appendChild(style);
          }

          if (win.__ccisScrollObserver) {
            win.__ccisScrollObserver.disconnect();
          }

          const observer = new IntersectionObserver((entries) => {
            entries.forEach((entry) => {
              const el = entry.target;
              if (entry.isIntersecting) {
                el.classList.remove('ccis-hidden-down', 'ccis-hidden-up');
                el.classList.add('ccis-visible');
              } else {
                el.classList.remove('ccis-visible');
                if (entry.boundingClientRect.top > 0) {
                  el.classList.remove('ccis-hidden-up');
                  el.classList.add('ccis-hidden-down');
                } else {
                  el.classList.remove('ccis-hidden-down');
                  el.classList.add('ccis-hidden-up');
                }
              }
            });
          }, {
            threshold: 0.08,
            rootMargin: '0px 0px -24px 0px'
          });

          win.__ccisScrollObserver = observer;

          function collectTargets() {
            const targets = new Set();
            doc.querySelectorAll('[data-testid="stPlotlyChart"]').forEach((plot) => {
              const card = plot.closest('[data-testid="stVerticalBlockBorderWrapper"]') || plot;
              targets.add(card);
            });
            doc.querySelectorAll('.editorial-matrix-card, .chapter-divider').forEach((el) => {
              targets.add(el);
            });

            targets.forEach((el) => {
              if (!el.dataset.ccisObserved) {
                el.dataset.ccisObserved = '1';
                el.classList.add('ccis-reveal');
                const rect = el.getBoundingClientRect();
                const inView = rect.top < win.innerHeight && rect.bottom > 0;
                if (inView) {
                  el.classList.add('ccis-visible');
                } else if (rect.top >= win.innerHeight) {
                  el.classList.add('ccis-hidden-down');
                } else {
                  el.classList.add('ccis-hidden-up');
                }
                observer.observe(el);
              }
            });
          }

          collectTargets();

          if (win.__ccisMutationObserver) {
            win.__ccisMutationObserver.disconnect();
          }
          let timer = null;
          const mo = new MutationObserver(() => {
            clearTimeout(timer);
            timer = setTimeout(collectTargets, 120);
          });
          mo.observe(doc.body, { childList: true, subtree: true });
          win.__ccisMutationObserver = mo;
        })();
        </script>
        """,
        unsafe_allow_javascript=True,
    )


def _chapter_header(num: str, title: str, figs: str) -> None:
    st.markdown(
        f"""
        <div class="chapter-divider">
          <span class="chapter-num">{num}</span>
          <span class="chapter-title">{title}</span>
          <span class="chapter-figs">{figs}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _plot_card(fig) -> None:
    with st.container(border=True):
        st.plotly_chart(fig, width="stretch", config=PLOTLY_CONFIG)


@st.cache_data(show_spinner=False)
def _load_default_respondents():
    local_xlsx = sorted(Path(__file__).parent.glob("*.xlsx"))
    if local_xlsx:
        try:
            return load_from_excel(local_xlsx[0])
        except Exception:
            pass
    return load_respondents_csv(), None, "Built-in Chapter IV Verified Dataset (n = 130)"


def _reset_filters() -> None:
    st.session_state["flt_programs"] = []
    st.session_state["flt_years"] = []
    st.session_state["flt_statuses"] = []
    st.session_state["flt_job_rel"] = "All"


# Initialize session state for filters and display controls (no sidebar!)
st.session_state.setdefault("flt_programs", [])
st.session_state.setdefault("flt_years", [])
st.session_state.setdefault("flt_statuses", [])
st.session_state.setdefault("flt_job_rel", "All")
st.session_state.setdefault("opt_sort", "Default (Excel)")
st.session_state.setdefault("opt_error_bars", True)
st.session_state.setdefault("opt_thresholds", True)
st.session_state.setdefault("uploaded_xlsx_bytes", None)
st.session_state.setdefault("uploaded_xlsx_name", None)

resp_df, thematic_override, source_label = _load_default_respondents()
if st.session_state["uploaded_xlsx_bytes"] is not None:
    import io

    try:
        resp_df, thematic_override, source_label = load_from_excel(
            io.BytesIO(st.session_state["uploaded_xlsx_bytes"])
        )
        source_label = st.session_state["uploaded_xlsx_name"] or source_label
    except Exception:
        pass

all_years = sorted(int(y) for y in resp_df["Year"].dropna().unique())

active_filters = {
    "programs": st.session_state["flt_programs"],
    "years": st.session_state["flt_years"],
    "statuses": st.session_state["flt_statuses"],
    "job_relatedness": st.session_state["flt_job_rel"],
}
data = compute_dashboard_data(
    resp_df,
    filters=active_filters,
    source_label=source_label,
    thematic_override=thematic_override,
)
kpis = data["kpis"]
is_filtered = kpis["is_filtered"]
sort_mode = st.session_state["opt_sort"]
show_error_bars = st.session_state["opt_error_bars"]
show_thresholds = st.session_state["opt_thresholds"]
thematic_sub = (
    "Full Chapter IV thematic coding corpus (not subsetted by cohort filters)"
    if data["thematic_is_full_corpus"]
    else None
)

# =============================================================================
# EDITORIAL MASTHEAD
# =============================================================================
status_dot = "dot-amber" if is_filtered else "dot-teal"
status_text = (
    f"Filtered ({kpis['respondents']}/{kpis['total_respondents']})"
    if is_filtered
    else "Chapter IV Baseline"
)

st.markdown(
    f"""
    <div class="masthead">
      <div class="masthead-accent"></div>
      <div class="masthead-inner">
        <div>
          <div class="masthead-eyebrow">ASSCAT · College of Computing &amp; Information Sciences · Chapter IV</div>
          <h1 class="masthead-title">Graduate Tracer &amp; Curriculum Assessment</h1>
          <div class="masthead-sub">
            Exact visual parity with Excel Figures 3–21 · Live cohort analytics, Cronbach's α, Mann–Whitney U &amp; Spearman ρ
          </div>
        </div>
        <div class="dossier-box">
          <div class="dossier-item">
            <span class="dossier-label">Cohorts</span>
            <span class="dossier-val">2019–2024</span>
          </div>
          <div class="dossier-divider"></div>
          <div class="dossier-item">
            <span class="dossier-label">Sample Size</span>
            <span class="dossier-val">n = {kpis["respondents"]}</span>
          </div>
          <div class="dossier-divider"></div>
          <div class="dossier-item">
            <span class="dossier-label">View State</span>
            <span class="dossier-val" style="font-size:12.5px;font-family:'Plus Jakarta Sans',sans-serif;">
              <span class="status-dot {status_dot}"></span>{status_text}
            </span>
          </div>
        </div>
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# =============================================================================
# ARCHITECTURAL METRIC LEDGER (6 KPIs)
# =============================================================================
resp_pct = round(kpis["respondents"] / max(kpis["total_respondents"], 1) * 100, 1)
mean_pct = round(kpis["mean_four_sections"] / 5.0 * 100, 1)

st.markdown(
    f"""
    <div class="kpi-ledger">
      <div class="kpi-cell">
        <div class="kpi-top"><span class="kpi-tag">Respondents</span><span class="kpi-idx">01</span></div>
        <div class="kpi-num">{kpis["respondents"]}</div>
        <div class="kpi-meta">{'of ' + str(kpis['total_respondents']) + ' total alumni' if is_filtered else 'BSIT (96) · BSIS (34)'}</div>
        <div class="kpi-bar-track"><div class="kpi-bar-fill" style="width:{resp_pct}%;background:#14233C;"></div></div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-top"><span class="kpi-tag">Working</span><span class="kpi-idx">02</span></div>
        <div class="kpi-num">{kpis["working_pct"]:.1f}%</div>
        <div class="kpi-meta">{kpis["working_f"]} / {kpis["respondents"]} employed &amp; self-emp.</div>
        <div class="kpi-bar-track"><div class="kpi-bar-fill" style="width:{kpis['working_pct']}%;background:#2A9D8F;"></div></div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-top"><span class="kpi-tag">First Job IT/IS</span><span class="kpi-idx">03</span></div>
        <div class="kpi-num">{kpis["first_job_it_pct"]:.1f}%</div>
        <div class="kpi-meta">{kpis["first_job_it_f"]} / {kpis["respondents"]} alumni</div>
        <div class="kpi-bar-track"><div class="kpi-bar-fill" style="width:{kpis['first_job_it_pct']}%;background:#3B719F;"></div></div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-top"><span class="kpi-tag">Current Job IT/IS</span><span class="kpi-idx">04</span></div>
        <div class="kpi-num">{kpis["current_job_it_pct"]:.1f}%</div>
        <div class="kpi-meta">{kpis["current_job_it_f"]} / {kpis["working_f"]} working alumni</div>
        <div class="kpi-bar-track"><div class="kpi-bar-fill" style="width:{kpis['current_job_it_pct']}%;background:#1F3A5F;"></div></div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-top"><span class="kpi-tag">Earn &gt; ₱20k / Mo</span><span class="kpi-idx">05</span></div>
        <div class="kpi-num">{kpis["earn_gt_20k_pct"]:.1f}%</div>
        <div class="kpi-meta">{kpis["earn_gt_20k_f"]} / {kpis["salary_valid_n"]} working (single range)</div>
        <div class="kpi-bar-track"><div class="kpi-bar-fill" style="width:{kpis['earn_gt_20k_pct']}%;background:#2A9D8F;"></div></div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-top"><span class="kpi-tag">Four-Section Mean</span><span class="kpi-idx">06</span></div>
        <div class="kpi-num">{kpis["mean_four_sections"]:.2f}</div>
        <div class="kpi-meta">Likert 1–5 · {kpis["mean_interpretation"]}</div>
        <div class="kpi-bar-track"><div class="kpi-bar-fill" style="width:{mean_pct}%;background:#E9A84C;"></div></div>
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# =============================================================================
# INLINE COMMAND TOOLBAR (FILTERS + OPTIONS POPOVER — ZERO SIDEBAR)
# =============================================================================
with st.container(border=True):
    f1, f2, f3, f4, f5, f6 = st.columns([1.05, 1.3, 1.45, 1.15, 0.95, 0.62])
    with f1:
        st.multiselect(
            "Program",
            options=["BSIT", "BSIS"],
            key="flt_programs",
            placeholder="All programs",
        )
    with f2:
        st.multiselect(
            "Graduation Year",
            options=all_years,
            key="flt_years",
            placeholder="All years (2019–2024)",
        )
    with f3:
        st.multiselect(
            "Employment Status",
            options=STATUS_ORDER,
            key="flt_statuses",
            placeholder="All statuses",
        )
    with f4:
        st.selectbox(
            "Current Job Relatedness",
            options=["All", "IT/IS-related", "Non-IT/IS", "Both / mixed"],
            key="flt_job_rel",
        )
    with f5:
        st.markdown("<div style='height: 28px'></div>", unsafe_allow_html=True)
        with st.popover("Options & Data", width="stretch"):
            st.markdown("##### Chart Display")
            st.selectbox(
                "Horizontal bar sort order",
                ["Default (Excel)", "Highest first", "Alphabetical"],
                key="opt_sort",
            )
            st.toggle("Show ±1 SD error bars (Likert)", key="opt_error_bars")
            st.toggle("Show Likert agreement thresholds", key="opt_thresholds")
            st.markdown("---")
            st.markdown("##### Workbook Data Source")
            uploaded = st.file_uploader(
                "Upload updated Excel (.xlsx)",
                type=["xlsx"],
                help="Optional: upload an updated CCIS workbook with 'Dashboard Data'.",
            )
            if uploaded is not None:
                st.session_state["uploaded_xlsx_bytes"] = uploaded.getvalue()
                st.session_state["uploaded_xlsx_name"] = uploaded.name
                st.success(f"Loaded: {uploaded.name}")
            else:
                st.caption(f"Active: {source_label}")
    with f6:
        st.markdown("<div style='height: 28px'></div>", unsafe_allow_html=True)
        st.button(
            "Reset",
            on_click=_reset_filters,
            width="stretch",
            disabled=not is_filtered,
        )

st.markdown("<div style='height: 6px'></div>", unsafe_allow_html=True)

tab_dash, tab_stats, tab_tables = st.tabs(
    [
        "Dashboard (Figures 3–21)",
        "Statistical Summary (Tables 13–14)",
        "Data Explorer & Export",
    ]
)

with tab_dash:
    section_options = [
        "All Chapters (Figures 3–21)",
        "01 · Profile of Respondents (Figs. 3–4)",
        "02 · Objective 1: Employment & Career (Figs. 5–11)",
        "03 · Employability & Objective 2: Alignment (Figs. 12–15)",
        "04 · Objective 3: Emerging Technologies (Figs. 16–17)",
        "05 · Objective 4: Curriculum Effectiveness (Figs. 18–19)",
        "06 · Summary & Relationships (Figs. 20–21)",
    ]
    nav_col, info_col = st.columns([2.2, 2.8])
    with nav_col:
        selected_section = st.selectbox(
            "Chapter focus",
            options=section_options,
            index=0,
            label_visibility="collapsed",
        )
    with info_col:
        st.markdown(
            f"<div style='padding-top:9px;text-align:right;font-size:12px;color:#646D7A;'>"
            f"Viewing <b>{selected_section}</b> · Sort: <b>{sort_mode}</b> · "
            f"Hover any chart for details &amp; 2× PNG export</div>",
            unsafe_allow_html=True,
        )

    show_all = selected_section == section_options[0]

    # =========================================================================
    # 01 · PROFILE OF THE RESPONDENTS
    # =========================================================================
    if show_all or selected_section == section_options[1]:
        _chapter_header("01", "Profile of the Respondents", "FIGS. 3–4")
        c1, c2 = st.columns(2)
        with c1:
            _plot_card(build_fig3_stacked_year_program(data["fig3"]))
        with c2:
            _plot_card(
                build_horizontal_bar(
                    data["fig4"],
                    f'Figure 4: Employment Status of ASSCAT-CCIS Alumni (n = {int(data["fig4"]["Count"].sum())})',
                    bar_color=NAVY,
                    height=410,
                    sort_mode=sort_mode,
                )
            )

    # =========================================================================
    # 02 · OBJECTIVE 1 — EMPLOYMENT, POSITIONS AND CAREER PATHS
    # =========================================================================
    if show_all or selected_section == section_options[2]:
        _chapter_header("02", "Objective 1 — Employment, Positions & Career Paths", "FIGS. 5–11")
        c1, c2, c3 = st.columns([1, 1, 2])
        with c1:
            _plot_card(
                build_pie_chart(
                    data["fig5_first"],
                    f'Figure 5 (a): First job (n = {int(data["fig5_first"]["Count"].sum())})',
                    height=410,
                )
            )
        with c2:
            _plot_card(
                build_pie_chart(
                    data["fig5_current"],
                    f'Figure 5 (b): Current job — working (n = {int(data["fig5_current"]["Count"].sum())})',
                    height=410,
                )
            )
        with c3:
            _plot_card(
                build_horizontal_bar(
                    data["fig6"],
                    f'Figure 6: Distribution of Current Job Positions of Alumni (n = {int(data["fig6"]["Count"].sum())})',
                    bar_color=STEEL,
                    height=410,
                    sort_mode=sort_mode,
                )
            )

        c1, c2 = st.columns(2)
        with c1:
            _plot_card(
                build_horizontal_bar(
                    data["fig7a"],
                    f'Figure 7 (a): Place of Work of Working Alumni (n = {int(data["fig7a"]["Count"].sum())})',
                    bar_color=NAVY,
                    height=415,
                    sort_mode=sort_mode,
                )
            )
        with c2:
            _plot_card(
                build_horizontal_bar(
                    data["fig7b"],
                    f'Figure 7 (b): Sector of Employment of Working Alumni (n = {int(data["fig7b"]["Count"].sum())})',
                    bar_color=TEAL,
                    height=415,
                    sort_mode=sort_mode,
                )
            )

        c1, c2 = st.columns(2)
        with c1:
            _plot_card(
                build_vertical_bar(
                    data["fig8"],
                    f'Figure 8: Distribution of the Duration of First Employment (n = {int(data["fig8"]["Count"].sum())})',
                    bar_color=NAVY,
                    height=395,
                )
            )
        with c2:
            _plot_card(
                build_vertical_bar(
                    data["fig9"],
                    f'Figure 9: Current Gross Monthly Salary Range of Working Alumni (n = {int(data["fig9"]["Count"].sum())})',
                    bar_color=TEAL,
                    height=395,
                )
            )

        c1, c2 = st.columns(2)
        with c1:
            _plot_card(
                build_horizontal_bar(
                    data["fig10"],
                    f'Figure 10: Special Skills Used by Alumni in Their Work (n = {data["fig10_n"]}; multiple responses)',
                    bar_color=STEEL,
                    height=430,
                    sort_mode=sort_mode,
                )
            )
        with c2:
            _plot_card(
                build_horizontal_bar(
                    data["fig11"],
                    "Figure 11: Challenges in Finding and Advancing in Employment (n = 77; multiple coding)",
                    bar_color=NAVY,
                    height=430,
                    x_title="Mentions (f)",
                    sort_mode=sort_mode,
                    subtitle=thematic_sub,
                )
            )

    # =========================================================================
    # 03 · EMPLOYABILITY SKILLS & OBJECTIVE 2 — CURRICULUM ALIGNMENT
    # =========================================================================
    if show_all or selected_section == section_options[3]:
        _chapter_header(
            "03",
            "Employability Skills & Objective 2 — Curriculum–Industry Alignment",
            "FIGS. 12–15",
        )
        c1, c2 = st.columns(2)
        with c1:
            _plot_card(
                build_likert_error_bar(
                    data["fig12"],
                    "Figure 12: Mean Ratings (±1 SD) — Employability Skills and Professional Development",
                    bar_color=NAVY,
                    height=460,
                    show_error_bars=show_error_bars,
                    show_thresholds=show_thresholds,
                    sort_mode=sort_mode,
                )
            )
        with c2:
            _plot_card(
                build_likert_error_bar(
                    data["fig13"],
                    "Figure 13: Mean Ratings (±1 SD) — Curriculum–Industry Skills Alignment",
                    bar_color=STEEL,
                    height=460,
                    show_error_bars=show_error_bars,
                    show_thresholds=show_thresholds,
                    sort_mode=sort_mode,
                )
            )

        c1, c2 = st.columns(2)
        with c1:
            st.markdown(render_fig14_matrix_html(data["fig14"], data["fig14_n"]), unsafe_allow_html=True)
        with c2:
            _plot_card(
                build_horizontal_bar(
                    data["fig15"],
                    "Figure 15: Competencies and Skills to Be Added or Emphasized (n = 68; multiple coding)",
                    bar_color=TEAL,
                    height=450,
                    x_title="Mentions (f)",
                    sort_mode=sort_mode,
                    subtitle=thematic_sub,
                )
            )

    # =========================================================================
    # 04 · OBJECTIVE 3 — USAGE AND INTEGRATION OF EMERGING TECHNOLOGIES
    # =========================================================================
    if show_all or selected_section == section_options[4]:
        _chapter_header("04", "Objective 3 — Usage & Integration of Emerging Technologies", "FIGS. 16–17")
        c1, c2 = st.columns(2)
        with c1:
            _plot_card(
                build_likert_error_bar(
                    data["fig16"],
                    "Figure 16: Mean Ratings (±1 SD) — Emerging Technology Integration",
                    bar_color=TEAL,
                    height=460,
                    show_error_bars=show_error_bars,
                    show_thresholds=show_thresholds,
                    sort_mode=sort_mode,
                )
            )
        with c2:
            _plot_card(
                build_horizontal_bar(
                    data["fig17"],
                    "Figure 17: Emerging Technologies CCIS Should Prioritize (n = 75; multiple coding)",
                    bar_color=NAVY,
                    height=460,
                    x_title="Mentions (f)",
                    sort_mode=sort_mode,
                    subtitle=thematic_sub,
                )
            )

    # =========================================================================
    # 05 · OBJECTIVE 4 — EFFECTIVENESS OF THE CCIS CURRICULUM
    # =========================================================================
    if show_all or selected_section == section_options[5]:
        _chapter_header("05", "Objective 4 — Effectiveness of the CCIS Curriculum", "FIGS. 18–19")
        c1, c2 = st.columns(2)
        with c1:
            _plot_card(
                build_likert_error_bar(
                    data["fig18"],
                    "Figure 18: Mean Ratings (±1 SD) — Overall Curriculum Effectiveness",
                    bar_color=STEEL,
                    height=460,
                    show_error_bars=show_error_bars,
                    show_thresholds=show_thresholds,
                    sort_mode=sort_mode,
                )
            )
        with c2:
            _plot_card(
                build_horizontal_bar(
                    data["fig19"],
                    "Figure 19: Recommendations of Alumni to Improve the CCIS Curriculum (n = 65; multiple coding)",
                    bar_color=TEAL,
                    height=460,
                    x_title="Mentions (f)",
                    sort_mode=sort_mode,
                    subtitle=thematic_sub,
                )
            )

    # =========================================================================
    # 06 · SUMMARY OF RATINGS AND RELATIONSHIPS
    # =========================================================================
    if show_all or selected_section == section_options[6]:
        _chapter_header("06", "Summary of Ratings & Relationships", "FIGS. 20–21")
        c1, c2 = st.columns(2)
        with c1:
            _plot_card(build_fig20_section_means(data["fig20"]))
        with c2:
            st.markdown(
                render_fig21_spearman_html(
                    data["fig21_labels"],
                    data["fig21_values"],
                    data["fig21_display"],
                    salary_n=data["fig21_salary_n"],
                ),
                unsafe_allow_html=True,
            )

    st.markdown(
        """
        <div class="dash-notes">
          <strong>Methodology Notes:</strong> Bases follow Chapter IV — current-job questions use working respondents
          (employed or self-employed, baseline n = 112); multi-option answers are treated as missing. Figures 6 and 7
          (positions, places, sectors) use categories coded from the free-text answers (Coded Data);
          Figures 11, 15, 17, and 19 plot the Chapter IV thematic coding counts. All quantitative charts,
          KPIs, Cronbach's α, Mann–Whitney U tests, and Spearman correlations recompute live when cohort filters are applied.
        </div>
        """,
        unsafe_allow_html=True,
    )

with tab_stats:
    st.markdown("#### Table 13 — Summary of Ratings and Reliability for the Four Sections")
    with st.container(border=True):
        st.dataframe(data["table13"], width="stretch", hide_index=True)
        st.download_button(
            label="Download Table 13 (CSV)",
            data=data["table13"].to_csv(index=False).encode("utf-8-sig"),
            file_name="table13_section_reliability.csv",
            mime="text/csv",
        )

    st.markdown("#### Table 14 — Comparison of Average Ratings Between Groups (Mann–Whitney U)")
    with st.container(border=True):
        st.dataframe(data["table14"], width="stretch", hide_index=True)
        st.download_button(
            label="Download Table 14 (CSV)",
            data=data["table14"].to_csv(index=False).encode("utf-8-sig"),
            file_name="table14_group_comparisons.csv",
            mime="text/csv",
        )

with tab_tables:
    table_options = {
        "Filtered Respondent Dataset (Live)": data["filtered_df"],
        "Figure 3 — Respondents by Year & Program": data["fig3"],
        "Figure 4 — Employment Status": data["fig4"],
        "Figure 5 (a) — First Job IT/IS-Related": data["fig5_first"],
        "Figure 5 (b) — Current Job IT/IS-Related": data["fig5_current"],
        "Figure 6 — Current Job Positions": data["fig6"],
        "Figure 7 (a) — Place of Work": data["fig7a"],
        "Figure 7 (b) — Sector of Employment": data["fig7b"],
        "Figure 8 — Duration of First Employment": data["fig8"],
        "Figure 9 — Monthly Salary Range": data["fig9"],
        "Figure 10 — Special Skills Used": data["fig10"],
        "Figure 11 — Employment Challenges": data["fig11"],
        "Figure 12 — Employability Skills (Likert)": data["fig12"],
        "Figure 13 — Curriculum–Industry Alignment (Likert)": data["fig13"],
        "Figure 14 — Competency Correspondence Matrix": data["fig14"],
        "Figure 15 — Competencies to Add/Emphasize": data["fig15"],
        "Figure 16 — Emerging Technology Integration (Likert)": data["fig16"],
        "Figure 17 — Emerging Technologies to Prioritize": data["fig17"],
        "Figure 18 — Overall Curriculum Effectiveness (Likert)": data["fig18"],
        "Figure 19 — Recommendations to Improve Curriculum": data["fig19"],
        "Figure 20 — Section Means by Program": data["fig20"],
    }
    with st.container(border=True):
        choice = st.selectbox("Select a table to inspect or export:", list(table_options.keys()))
        selected_df = table_options[choice]
        st.dataframe(selected_df, width="stretch", hide_index=True)
        st.download_button(
            label="Download selected table as CSV",
            data=selected_df.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"{choice.split('—')[0].strip().lower().replace(' ', '_').replace('(', '').replace(')', '')}.csv",
            mime="text/csv",
        )

# Inject direction-aware scroll reveal animation for all charts and matrices
_inject_scroll_animations()
