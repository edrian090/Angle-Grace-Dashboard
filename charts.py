"""Editorial-grade chart and matrix builders replicating the exact visualizations from the Excel Dashboard.

Preserves the exact 19 chart types (Figures 3–21) and workbook color palette while
applying refined editorial typography, warm hairline gridlines, interactive tooltips,
toggleable Likert error bars and threshold guides, dynamic sorting, and 2x PNG export.
"""

from __future__ import annotations

import pandas as pd
import plotly.graph_objects as go

# Workbook palette refined for warm editorial paper aesthetic
NAVY = "#1F3A5F"
DEEP_INK = "#14233C"
TEAL = "#2A9D8F"
STEEL = "#3B719F"
SLATE = "#7A8B99"
AMBER = "#E9A84C"
LIGHT_BG = "#F8F7F4"
GRID_COLOR = "#ECEAE4"
BORDER_COLOR = "#E5E2DC"
TEXT_COLOR = "#14233C"
MUTED_TEXT = "#646D7A"

FONT_FAMILY = "Plus Jakarta Sans, Inter, Segoe UI, -apple-system, BlinkMacSystemFont, sans-serif"
MONO_FONT = "JetBrains Mono, ui-monospace, SFMono-Regular, Menlo, monospace"

PLOTLY_CONFIG = {
    "displayModeBar": "hover",
    "displaylogo": False,
    "modeBarButtonsToRemove": ["lasso2d", "select2d", "autoScale2d"],
    "toImageButtonOptions": {
        "format": "png",
        "filename": "ccis_dashboard_figure",
        "scale": 2,
    },
}


def _format_figure_title(title: str, subtitle: str | None = None) -> str:
    """Format 'Figure X: Rest' with an editorial small-caps eyebrow for the figure tag."""
    if ":" in title:
        fig_tag, rest = title.split(":", 1)
        html = (
            f"<span style='font-size:10.5px;font-weight:700;color:{TEAL};"
            f"letter-spacing:0.08em;'>{fig_tag.strip().upper()}</span><br>"
            f"<span style='font-size:14px;font-weight:700;color:{DEEP_INK};'>{rest.strip()}</span>"
        )
    else:
        html = f"<span style='font-size:14px;font-weight:700;color:{DEEP_INK};'>{title}</span>"

    if subtitle:
        html += f"<br><span style='font-size:11px;font-weight:400;color:{MUTED_TEXT};'>{subtitle}</span>"
    return html


def _base_layout(
    title: str,
    subtitle: str | None = None,
    height: int = 395,
    margin: dict | None = None,
) -> dict:
    has_fig_tag = ":" in title
    top_pad = 78 if (has_fig_tag and subtitle) else (64 if has_fig_tag or subtitle else 52)
    return dict(
        title=dict(
            text=_format_figure_title(title, subtitle),
            font=dict(size=13.5, color=DEEP_INK, family=FONT_FAMILY),
            x=0.0,
            xanchor="left",
            y=0.96,
        ),
        font=dict(family=FONT_FAMILY, size=11.5, color=TEXT_COLOR),
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        height=height,
        margin=margin or dict(l=16, r=28, t=top_pad, b=36),
        hoverlabel=dict(
            bgcolor=DEEP_INK,
            bordercolor=DEEP_INK,
            font=dict(color="#FFFFFF", size=12, family=FONT_FAMILY),
        ),
    )


def _empty_figure(title: str, height: int = 360) -> go.Figure:
    fig = go.Figure()
    fig.add_annotation(
        text="No respondents match the current filter selection.",
        x=0.5,
        y=0.5,
        xref="paper",
        yref="paper",
        showarrow=False,
        font=dict(size=13, color=MUTED_TEXT, family=FONT_FAMILY),
    )
    fig.update_layout(
        **_base_layout(title, height=height),
        xaxis=dict(visible=False),
        yaxis=dict(visible=False),
    )
    return fig


def build_fig3_stacked_year_program(df: pd.DataFrame) -> go.Figure:
    """Figure 3: Vertical stacked bar chart — Respondents by Year Graduated and Program."""
    if df.empty or int(df["Total"].sum()) == 0:
        return _empty_figure("Figure 3: Respondents by Year Graduated and Program", height=405)

    x_labels = [
        f"<b>{row.Year}</b><br><span style='color:{MUTED_TEXT};font-size:10px'>n = {row.Total}</span>"
        for row in df.itertuples()
    ]
    raw_years = df["Year"].tolist()
    totals = df["Total"].tolist()

    fig = go.Figure()
    fig.add_trace(
        go.Bar(
            name="BSIT",
            x=x_labels,
            y=df["BSIT"],
            marker=dict(color=NAVY, cornerradius=3),
            text=[str(v) if v > 0 else "" for v in df["BSIT"]],
            textposition="inside",
            insidetextanchor="middle",
            textfont=dict(color="#FFFFFF", size=11),
            customdata=list(zip(raw_years, totals)),
            hovertemplate=(
                "<b>Year %{customdata[0]} — BSIT</b><br>"
                "Count: <b>%{y}</b> of %{customdata[1]}<extra></extra>"
            ),
        )
    )
    fig.add_trace(
        go.Bar(
            name="BSIS",
            x=x_labels,
            y=df["BSIS"],
            marker=dict(color=TEAL, cornerradius=3),
            text=[str(v) if v > 0 else "" for v in df["BSIS"]],
            textposition="inside",
            insidetextanchor="middle",
            textfont=dict(color="#FFFFFF", size=11),
            customdata=list(zip(raw_years, totals)),
            hovertemplate=(
                "<b>Year %{customdata[0]} — BSIS</b><br>"
                "Count: <b>%{y}</b> of %{customdata[1]}<extra></extra>"
            ),
        )
    )

    fig.update_layout(
        **_base_layout(
            "Figure 3: Respondents by Year Graduated and Program",
            subtitle=f"Total in view: n = {int(df['Total'].sum())} (BSIT = {int(df['BSIT'].sum())}, BSIS = {int(df['BSIS'].sum())})",
            height=410,
            margin=dict(l=46, r=20, t=82, b=54),
        ),
        barmode="stack",
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="right",
            x=1.0,
            font=dict(size=11),
        ),
        xaxis=dict(showgrid=False, tickfont=dict(size=11)),
        yaxis=dict(
            title="Respondents",
            showgrid=True,
            gridcolor=GRID_COLOR,
            zerolinecolor=BORDER_COLOR,
            rangemode="tozero",
        ),
        bargap=0.34,
    )
    return fig


def build_horizontal_bar(
    df: pd.DataFrame,
    title: str,
    bar_color: str = NAVY,
    height: int = 405,
    x_title: str = "Respondents",
    sort_mode: str = "Default (Excel)",
    subtitle: str | None = None,
) -> go.Figure:
    """Horizontal bar chart matching Excel Dashboard barCharts (Figures 4, 6, 7a, 7b, 10, 11, 15, 17, 19)."""
    if df.empty or int(df["Count"].sum()) == 0:
        return _empty_figure(title, height=height)

    ordered = df.copy()
    if sort_mode == "Highest first":
        ordered = ordered.sort_values(["Count", "Category"], ascending=[False, True])
    elif sort_mode == "Alphabetical":
        ordered = ordered.sort_values("Category", ascending=True)

    plot_df = ordered.iloc[::-1].reset_index(drop=True)
    y_labels = [f"{row.Category}  ({row.Pct:.1f}%)" for row in plot_df.itertuples()]
    max_val = max(int(plot_df["Count"].max()), 1)

    fig = go.Figure(
        go.Bar(
            x=plot_df["Count"],
            y=y_labels,
            orientation="h",
            marker=dict(color=bar_color, cornerradius=4),
            text=plot_df["Count"],
            textposition="outside",
            textfont=dict(size=11, color=DEEP_INK),
            customdata=plot_df[["Category", "Pct"]],
            hovertemplate=(
                "<b>%{customdata[0]}</b><br>"
                "Frequency: <b>%{x}</b> (%{customdata[1]:.1f}%)<extra></extra>"
            ),
        )
    )
    top_pad = 78 if subtitle else 64
    fig.update_layout(
        **_base_layout(
            title,
            subtitle=subtitle,
            height=height,
            margin=dict(l=16, r=48, t=top_pad, b=38),
        ),
        xaxis=dict(
            title=x_title,
            showgrid=True,
            gridcolor=GRID_COLOR,
            zerolinecolor=BORDER_COLOR,
            range=[0, max_val * 1.18],
        ),
        yaxis=dict(showgrid=False, automargin=True, tickfont=dict(size=11)),
        showlegend=False,
        bargap=0.28,
    )
    return fig


def build_vertical_bar(
    df: pd.DataFrame,
    title: str,
    bar_color: str = NAVY,
    height: int = 395,
    y_title: str = "Respondents",
    subtitle: str | None = None,
) -> go.Figure:
    """Vertical column chart matching Excel Dashboard barCharts (Figures 8, 9)."""
    if df.empty or int(df["Count"].sum()) == 0:
        return _empty_figure(title, height=height)

    x_labels = [
        f"{row.Category}<br><span style='color:{MUTED_TEXT};font-size:10px'>{row.Pct:.1f}%</span>"
        for row in df.itertuples()
    ]
    max_val = max(int(df["Count"].max()), 1)

    fig = go.Figure(
        go.Bar(
            x=x_labels,
            y=df["Count"],
            marker=dict(color=bar_color, cornerradius=4),
            text=df["Count"],
            textposition="outside",
            textfont=dict(size=11.5, color=DEEP_INK),
            customdata=df[["Category", "Pct"]],
            hovertemplate=(
                "<b>%{customdata[0]}</b><br>"
                "Respondents: <b>%{y}</b> (%{customdata[1]:.1f}%)<extra></extra>"
            ),
        )
    )
    top_pad = 78 if subtitle else 64
    fig.update_layout(
        **_base_layout(
            title,
            subtitle=subtitle,
            height=height,
            margin=dict(l=48, r=20, t=top_pad, b=58),
        ),
        xaxis=dict(showgrid=False, tickfont=dict(size=11)),
        yaxis=dict(
            title=y_title,
            showgrid=True,
            gridcolor=GRID_COLOR,
            zerolinecolor=BORDER_COLOR,
            range=[0, max_val * 1.2],
        ),
        showlegend=False,
        bargap=0.35,
    )
    return fig


def build_pie_chart(df: pd.DataFrame, title: str, height: int = 405) -> go.Figure:
    """Pie chart matching Excel Dashboard pieCharts (Figures 5a and 5b)."""
    if df.empty or int(df["Count"].sum()) == 0:
        return _empty_figure(title, height=height)

    labels = [f"{row.Answer}: {row.Count} ({row.Pct:.1f}%)" for row in df.itertuples()]
    colors = [NAVY, SLATE, AMBER]

    fig = go.Figure(
        go.Pie(
            labels=labels,
            values=df["Count"],
            marker=dict(colors=colors[: len(df)], line=dict(color="#FFFFFF", width=2.5)),
            textinfo="percent",
            textfont=dict(size=12, color="#FFFFFF"),
            sort=False,
            direction="clockwise",
            pull=[0.02 if i == 0 else 0 for i in range(len(df))],
            hovertemplate="<b>%{label}</b><extra></extra>",
        )
    )
    fig.update_layout(
        **_base_layout(title, height=height, margin=dict(l=12, r=12, t=66, b=58)),
        legend=dict(
            orientation="h",
            yanchor="top",
            y=-0.05,
            xanchor="center",
            x=0.5,
            font=dict(size=10.5),
        ),
    )
    return fig


def build_likert_error_bar(
    df: pd.DataFrame,
    title: str,
    bar_color: str = STEEL,
    height: int = 455,
    show_error_bars: bool = True,
    show_thresholds: bool = True,
    sort_mode: str = "Default (Excel)",
) -> go.Figure:
    """Horizontal bar chart with ±1 SD error bars (Figures 12, 13, 16, 18)."""
    if df.empty or int(df["Valid_n"].sum()) == 0:
        return _empty_figure(title, height=height)

    ordered = df.copy()
    if sort_mode == "Highest first":
        ordered = ordered.sort_values(["Mean", "Code"], ascending=[False, True])
    elif sort_mode == "Alphabetical":
        ordered = ordered.sort_values("Item", ascending=True)

    plot_df = ordered.iloc[::-1].reset_index(drop=True)

    bar_kwargs: dict = dict(
        x=plot_df["Mean"],
        y=plot_df["Item"],
        orientation="h",
        marker=dict(color=bar_color, cornerradius=4),
        text=[f"{m:.2f} (±{s:.2f})" if show_error_bars else f"{m:.2f}" for m, s in zip(plot_df["Mean"], plot_df["SD"])],
        textposition="inside",
        insidetextanchor="start",
        textfont=dict(color="#FFFFFF", size=10.5),
        customdata=plot_df[["Code", "SD", "Valid_n", "Interpretation"]],
        hovertemplate=(
            "<b>[%{customdata[0]}] %{y}</b><br>"
            "Weighted Mean: <b>%{x:.2f}</b> (SD = %{customdata[1]:.2f})<br>"
            "Valid n = %{customdata[2]} · %{customdata[3]}<extra></extra>"
        ),
    )
    if show_error_bars:
        bar_kwargs["error_x"] = dict(
            type="data",
            array=plot_df["SD"],
            visible=True,
            color=DEEP_INK,
            thickness=1.6,
            width=4,
        )

    fig = go.Figure(go.Bar(**bar_kwargs))

    if show_thresholds:
        fig.add_vline(
            x=3.41,
            line_dash="dot",
            line_color="#94A3B8",
            line_width=1.2,
            annotation_text="Agree (3.41)",
            annotation_position="top",
            annotation_font=dict(size=9.5, color=MUTED_TEXT),
        )
        fig.add_vline(
            x=4.21,
            line_dash="dot",
            line_color=TEAL,
            line_width=1.2,
            annotation_text="Strongly Agree (4.21)",
            annotation_position="top",
            annotation_font=dict(size=9.5, color=TEAL),
        )

    x_title = "Weighted Mean (Likert 1–5; error bars = ±1 SD)" if show_error_bars else "Weighted Mean (Likert 1–5)"
    fig.update_layout(
        **_base_layout(title, height=height, margin=dict(l=16, r=26, t=78 if show_thresholds else 66, b=40)),
        xaxis=dict(
            title=x_title,
            showgrid=True,
            gridcolor=GRID_COLOR,
            zerolinecolor=BORDER_COLOR,
            range=[0, 5.5],
            dtick=1,
        ),
        yaxis=dict(showgrid=False, automargin=True, tickfont=dict(size=10.5)),
        showlegend=False,
        bargap=0.25,
    )
    return fig


def build_fig20_section_means(df: pd.DataFrame) -> go.Figure:
    """Figure 20: Clustered bar chart — Mean Ratings of the Four Sections (All, BSIT, BSIS)."""
    series_cols = [c for c in df.columns if c != "Section"]
    if df.empty or not series_cols or df[series_cols].to_numpy().max() == 0:
        return _empty_figure(
            "Figure 20: Mean Ratings of the Four Sections for All Respondents and by Program",
            height=410,
        )

    palette = [NAVY, STEEL, TEAL]
    fig = go.Figure()
    for col, color in zip(series_cols, palette):
        fig.add_trace(
            go.Bar(
                name=col,
                x=df["Section"],
                y=df[col],
                marker=dict(color=color, cornerradius=4),
                text=[f"{v:.2f}" if v > 0 else "—" for v in df[col]],
                textposition="outside",
                textfont=dict(size=10.5, color=DEEP_INK),
                hovertemplate=f"<b>%{{x}}</b><br>{col}: <b>%{{y:.2f}}</b><extra></extra>",
            )
        )

    fig.update_layout(
        **_base_layout(
            "Figure 20: Mean Ratings of the Four Sections for All Respondents and by Program",
            height=415,
            margin=dict(l=46, r=16, t=84, b=66),
        ),
        barmode="group",
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="right",
            x=1.0,
            font=dict(size=10.5),
        ),
        xaxis=dict(showgrid=False, tickfont=dict(size=10.5)),
        yaxis=dict(
            title="Weighted Mean (1–5)",
            showgrid=True,
            gridcolor=GRID_COLOR,
            zerolinecolor=BORDER_COLOR,
            range=[0, 4.9],
            dtick=1,
        ),
        bargap=0.22,
        bargroupgap=0.08,
    )
    return fig


def _interp_blue_hex(val: float, vmin: float, vmax: float) -> tuple[str, str]:
    """Interpolate a blue shade matching Excel's conditional formatting (darker = higher)."""
    t = max(0.0, min(1.0, (val - vmin) / max(vmax - vmin, 1e-6)))
    r = int(round(232 + (43 - 232) * t))
    g = int(round(241 + (108 - 241) * t))
    b = int(round(248 + (176 - 248) * t))
    bg = f"#{r:02X}{g:02X}{b:02X}"
    fg = "#FFFFFF" if t > 0.58 else "#14233C"
    return bg, fg


def render_fig14_matrix_html(df: pd.DataFrame, group_n: dict[str, int]) -> str:
    """Figure 14: Styled Competency Correspondence Matrix matching the Excel Dashboard table."""
    num_cols = ["All respondents", "BSIT", "BSIS", "IT/IS-related job", "Non-IT/IS job"]
    numeric_vals = [
        float(v)
        for col in num_cols
        for v in df[col].tolist()
        if v is not None and not pd.isna(v)
    ]
    vmin = min(numeric_vals) if numeric_vals else 3.5
    vmax = max(numeric_vals) if numeric_vals else 4.2

    header_cells = "".join(
        f"<th style='background:{DEEP_INK};color:#FFFFFF;padding:9px 10px;text-align:{'left' if i == 0 else 'center'};"
        f"font-size:11px;font-weight:600;border:1px solid #2A3F5F;letter-spacing:0.01em;'>{col}</th>"
        for i, col in enumerate(["Alignment indicator"] + num_cols)
    )

    body_rows = []
    for row in df.itertuples(index=False):
        indicator = row[0]
        cells = [
            f"<td class='mtx-label' style='padding:7px 10px;font-size:11.5px;color:{TEXT_COLOR};"
            f"background:#FFFFFF;border:1px solid {BORDER_COLOR};text-align:left;'>{indicator}</td>"
        ]
        for col_name, val in zip(num_cols, row[1:]):
            if val is None or pd.isna(val):
                cells.append(
                    f"<td class='mtx-cell' style='padding:7px 8px;font-size:11.5px;color:#94A3B8;font-family:{MONO_FONT};"
                    f"background:#FAF9F6;border:1px solid {BORDER_COLOR};text-align:center;'>—</td>"
                )
            else:
                v_f = float(val)
                bg, fg = _interp_blue_hex(v_f, vmin, vmax)
                cells.append(
                    f"<td class='mtx-cell' title='{indicator} · {col_name}: {v_f:.2f}' "
                    f"style='padding:7px 8px;font-size:11.5px;font-weight:600;font-family:{MONO_FONT};"
                    f"background:{bg};color:{fg};border:1px solid {BORDER_COLOR};text-align:center;'>{v_f:.2f}</td>"
                )
        body_rows.append(f"<tr class='mtx-row'>{''.join(cells)}</tr>")

    footnote = (
        f"Group sizes: All n = {group_n['all']} · BSIT {group_n['bsit']} · "
        f"BSIS {group_n['bsis']} · IT/IS-related {group_n['it']} · "
        f"Non-IT/IS {group_n['non_it']}"
    )

    return f"""
    <div class="editorial-matrix-card" style="background:#FFFFFF;border:1px solid {BORDER_COLOR};border-radius:10px;
                padding:18px 20px;box-shadow:0 1px 2px rgba(20,35,60,0.04);font-family:{FONT_FAMILY};">
      <div style="display:flex;justify-content:space-between;align-items:flex-end;flex-wrap:wrap;gap:8px;margin-bottom:12px;">
        <div>
          <div style="font-size:10.5px;font-weight:700;color:{TEAL};letter-spacing:0.08em;text-transform:uppercase;">Figure 14</div>
          <div style="font-size:14px;font-weight:700;color:{DEEP_INK};margin-top:1px;">
            Competency Correspondence Matrix (Weighted Means by Program &amp; Job Relatedness)
          </div>
        </div>
        <div style="display:flex;align-items:center;gap:6px;font-size:10.5px;color:{MUTED_TEXT};font-family:{MONO_FONT};">
          <span>{vmin:.2f}</span>
          <span style="display:inline-block;width:64px;height:7px;border-radius:4px;
                       background:linear-gradient(90deg,#E8F1F8,#2B6CB0);"></span>
          <span>{vmax:.2f}</span>
        </div>
      </div>
      <div style="overflow-x:auto;">
        <table style="width:100%;border-collapse:collapse;">
          <thead><tr>{header_cells}</tr></thead>
          <tbody>{''.join(body_rows)}</tbody>
        </table>
      </div>
      <div style="font-size:11px;color:{MUTED_TEXT};margin-top:10px;">{footnote} (darker = stronger agreement)</div>
    </div>
    """


# Exact hex fills extracted from the Excel Dashboard sheet (R186:V190)
_SPEARMAN_EXACT_FILLS = {
    None: ("#F1F0EC", "#646D7A"),
    0.19: ("#E3EEEE", "#14233C"),
    0.20: ("#E2EDEE", "#14233C"),
    0.27: ("#D3E3EA", "#14233C"),
    0.34: ("#C4DAE7", "#14233C"),
    0.65: ("#84B1D6", "#0F172A"),
    0.66: ("#81AFD5", "#0F172A"),
    0.67: ("#80AED5", "#0F172A"),
    0.79: ("#669ECF", "#FFFFFF"),
    0.81: ("#619ACD", "#FFFFFF"),
    0.85: ("#5895CB", "#FFFFFF"),
}


def render_fig21_spearman_html(
    labels: list[str],
    values: list[list[float | None]],
    display: list[list[str]],
    salary_n: int = 110,
) -> str:
    """Figure 21: Styled Spearman Correlation Matrix with exact Excel cell shading."""
    header_cells = (
        f"<th style='background:{DEEP_INK};color:#FFFFFF;padding:9px 10px;text-align:left;"
        f"font-size:11px;border:1px solid #2A3F5F;'></th>"
        + "".join(
            f"<th style='background:{DEEP_INK};color:#FFFFFF;padding:9px 10px;text-align:center;"
            f"font-size:11px;font-weight:600;border:1px solid #2A3F5F;'>{lbl}</th>"
            for lbl in labels
        )
    )

    body_rows = []
    for row_lbl, val_row, disp_row in zip(labels, values, display):
        cells = [
            f"<td style='padding:10px 11px;font-size:11.5px;font-weight:600;color:{DEEP_INK};"
            f"background:#FAF9F6;border:1px solid {BORDER_COLOR};text-align:left;white-space:nowrap;'>{row_lbl}</td>"
        ]
        for col_lbl, v, text in zip(labels, val_row, disp_row):
            if v is None:
                bg, fg = "#F1F0EC", "#646D7A"
            elif round(v, 2) in _SPEARMAN_EXACT_FILLS:
                bg, fg = _SPEARMAN_EXACT_FILLS[round(v, 2)]
            else:
                bg, fg = _interp_blue_hex(v, 0.10, 0.90)
            cells.append(
                f"<td class='mtx-cell' title='{row_lbl} × {col_lbl}: ρ = {text}' "
                f"style='padding:10px 10px;font-size:12px;font-weight:600;font-family:{MONO_FONT};"
                f"background:{bg};color:{fg};border:1px solid {BORDER_COLOR};text-align:center;'>{text}</td>"
            )
        body_rows.append(f"<tr>{''.join(cells)}</tr>")

    footnote = (
        f"All correlations among sections: p &lt; .001 (baseline). Salary (n = {salary_n}): "
        "*p &lt; .05, **p &lt; .01, ***p &lt; .001. Computed live with SciPy."
    )

    return f"""
    <div class="editorial-matrix-card" style="background:#FFFFFF;border:1px solid {BORDER_COLOR};border-radius:10px;
                padding:18px 20px;box-shadow:0 1px 2px rgba(20,35,60,0.04);font-family:{FONT_FAMILY};">
      <div style="display:flex;justify-content:space-between;align-items:flex-end;flex-wrap:wrap;gap:8px;margin-bottom:12px;">
        <div>
          <div style="font-size:10.5px;font-weight:700;color:{TEAL};letter-spacing:0.08em;text-transform:uppercase;">Figure 21</div>
          <div style="font-size:14px;font-weight:700;color:{DEEP_INK};margin-top:1px;">
            Spearman Correlation Matrix of the Four Sections and Salary Range
          </div>
        </div>
        <div style="display:flex;align-items:center;gap:6px;font-size:10.5px;color:{MUTED_TEXT};">
          <span>Weak</span>
          <span style="display:inline-block;width:64px;height:7px;border-radius:4px;
                       background:linear-gradient(90deg,#E3EEEE,#5895CB);"></span>
          <span>Strong</span>
        </div>
      </div>
      <div style="overflow-x:auto;">
        <table style="width:100%;border-collapse:collapse;">
          <thead><tr>{header_cells}</tr></thead>
          <tbody>{''.join(body_rows)}</tbody>
        </table>
      </div>
      <div style="font-size:11px;color:{MUTED_TEXT};margin-top:10px;">{footnote}</div>
    </div>
    """
