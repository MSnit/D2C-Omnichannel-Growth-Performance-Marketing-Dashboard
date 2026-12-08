"""Build the interactive multi-panel Plotly HTML executive dashboard.

Generates ``output/D2C_Growth_Dashboard.html`` as a self-contained HTML file
featuring KPI summary cards and 5 interactive Plotly visualizations:
1. Channel-wise Spend vs. Revenue & ROAS (grouped bar + secondary-axis line).
2. Weekly CAC & AOV Trend Lines across channels.
3. Interactive Marketing Conversion Funnel (All Channels + channel selector).
4. Ad-Set Efficiency Bubble Scatter (Spend vs. ROAS, colored by action).
5. SKU Sales Velocity vs. Days of Inventory Risk Panel (25 SKUs).
"""

from __future__ import annotations

import html
from pathlib import Path

import plotly.graph_objects as go
import plotly.io as pio
from plotly.subplots import make_subplots

from src.analytics_engine import AnalyticsResults

CHANNEL_COLORS = {
    "Meta Ads": "#2563EB",
    "Google Ads": "#0F766E",
    "Marketplaces": "#D97706",
    "Quick Commerce": "#7C3AED",
}

ACTION_COLORS = {
    "Scale - Reallocate Budget": "#16A34A",
    "Maintain / Optimize": "#2563EB",
    "Underperforming - Cut/Optimize": "#DC2626",
}

RISK_COLORS = {
    "Critical (<7d)": "#DC2626",
    "Watch (7-14d)": "#D97706",
    "Healthy (>14d)": "#16A34A",
}

FONT_STACK = "Inter, -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif"


def _fmt_inr_compact(val: float) -> str:
    """Format INR values using Indian Lakhs / Crores notation for executive KPI cards."""
    abs_v = abs(val)
    sign = "-" if val < 0 else ""
    if abs_v >= 1e7:
        return f"{sign}\u20b9{abs_v / 1e7:.2f} Cr"
    if abs_v >= 1e5:
        return f"{sign}\u20b9{abs_v / 1e5:.2f} L"
    return f"{sign}\u20b9{abs_v:,.0f}"


def _chart_channel_spend_rev_roas(results: AnalyticsResults) -> go.Figure:
    """Create grouped bar (Spend vs. Revenue) + secondary line (ROAS) by channel."""
    df = results.channel_summary.copy()
    fig = make_subplots(specs=[[{"secondary_y": True}]])

    fig.add_trace(
        go.Bar(
            name="Ad Spend (INR)",
            x=df["channel"],
            y=df["spend_inr"],
            marker_color="#64748B",
            text=[_fmt_inr_compact(v) for v in df["spend_inr"]],
            textposition="outside",
            hovertemplate="<b>%{x}</b><br>Spend: \u20b9%{y:,.0f}<extra></extra>",
        ),
        secondary_y=False,
    )
    fig.add_trace(
        go.Bar(
            name="Attributed Revenue (INR)",
            x=df["channel"],
            y=df["revenue_inr"],
            marker_color="#0F766E",
            text=[_fmt_inr_compact(v) for v in df["revenue_inr"]],
            textposition="outside",
            hovertemplate="<b>%{x}</b><br>Revenue: \u20b9%{y:,.0f}<extra></extra>",
        ),
        secondary_y=False,
    )
    fig.add_trace(
        go.Scatter(
            name="Blended ROAS",
            x=df["channel"],
            y=df["roas"],
            mode="lines+markers+text",
            line=dict(color="#F59E0B", width=3),
            marker=dict(size=10, color="#F59E0B", line=dict(width=2, color="#FFFFFF")),
            text=[f"{v:.2f}x" for v in df["roas"]],
            textposition="top center",
            hovertemplate="<b>%{x}</b><br>ROAS: %{y:.2f}x<extra></extra>",
        ),
        secondary_y=True,
    )

    fig.update_layout(
        title="1. Channel Spend vs. Attributed Revenue & ROAS (12 Weeks)",
        barmode="group",
        template="plotly_white",
        font=dict(family=FONT_STACK, size=12, color="#0F172A"),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(t=75, b=45, l=65, r=60),
        height=430,
    )
    fig.update_yaxes(title_text="Amount (INR)", tickprefix="\u20b9", secondary_y=False)
    fig.update_yaxes(
        title_text="ROAS (x)",
        ticksuffix="x",
        range=[0, max(df["roas"].max() * 1.35, 4.2)],
        secondary_y=True,
        showgrid=False,
    )
    return fig


def _chart_weekly_cac_aov(results: AnalyticsResults) -> go.Figure:
    """Create dual-subplot weekly CAC & AOV trend lines across channels."""
    df = results.weekly_channel_summary.copy()
    fig = make_subplots(
        rows=1,
        cols=2,
        subplot_titles=("Weekly CAC Trend by Channel (INR)", "Weekly AOV Trend by Channel (INR)"),
        horizontal_spacing=0.09,
    )

    for ch in ["Meta Ads", "Google Ads", "Marketplaces", "Quick Commerce"]:
        sub = df[df["channel"] == ch].sort_values("week_num")
        color = CHANNEL_COLORS[ch]
        fig.add_trace(
            go.Scatter(
                x=sub["week_label"],
                y=sub["cac"],
                name=ch,
                legendgroup=ch,
                mode="lines+markers",
                line=dict(color=color, width=2.5),
                marker=dict(size=6),
                hovertemplate=f"<b>{ch}</b> (%{{x}})<br>CAC: \u20b9%{{y:,.0f}}<extra></extra>",
            ),
            row=1,
            col=1,
        )
        fig.add_trace(
            go.Scatter(
                x=sub["week_label"],
                y=sub["aov"],
                name=ch,
                legendgroup=ch,
                showlegend=False,
                mode="lines+markers",
                line=dict(color=color, width=2.5, dash="dot"),
                marker=dict(size=6),
                hovertemplate=f"<b>{ch}</b> (%{{x}})<br>AOV: \u20b9%{{y:,.0f}}<extra></extra>",
            ),
            row=1,
            col=2,
        )

    fig.update_layout(
        title="2. Weekly Customer Acquisition Cost (CAC) & Average Order Value (AOV) Trends",
        template="plotly_white",
        font=dict(family=FONT_STACK, size=12, color="#0F172A"),
        legend=dict(orientation="h", yanchor="bottom", y=1.06, xanchor="right", x=1),
        margin=dict(t=90, b=45, l=60, r=30),
        height=420,
    )
    fig.update_yaxes(title_text="CAC (INR)", tickprefix="\u20b9", row=1, col=1)
    fig.update_yaxes(title_text="AOV (INR)", tickprefix="\u20b9", row=1, col=2)
    return fig


def _chart_conversion_funnel(results: AnalyticsResults) -> go.Figure:
    """Create interactive conversion funnel with a channel filter dropdown."""
    ch_df = results.channel_summary
    stages = ["Impressions", "Clicks", "Add-to-Cart", "Orders (Purchases)"]

    all_vals = [
        int(ch_df["impressions"].sum()),
        int(ch_df["clicks"].sum()),
        int(ch_df["add_to_cart"].sum()),
        int(ch_df["orders"].sum()),
    ]
    traces_data: list[tuple[str, list[int], str]] = [("All Channels", all_vals, "#0F766E")]
    for ch in ["Meta Ads", "Google Ads", "Marketplaces", "Quick Commerce"]:
        row = ch_df[ch_df["channel"] == ch].iloc[0]
        vals = [int(row["impressions"]), int(row["clicks"]), int(row["add_to_cart"]), int(row["orders"])]
        traces_data.append((ch, vals, CHANNEL_COLORS[ch]))

    fig = go.Figure()
    for idx, (label, vals, color) in enumerate(traces_data):
        fig.add_trace(
            go.Funnel(
                name=label,
                y=stages,
                x=vals,
                visible=(idx == 0),
                textinfo="value+percent initial+percent previous",
                marker=dict(color=color),
                connector=dict(line=dict(color="#CBD5E1", width=1.5)),
            )
        )

    buttons = []
    for idx, (label, _, _) in enumerate(traces_data):
        vis = [i == idx for i in range(len(traces_data))]
        buttons.append(
            dict(
                label=label,
                method="update",
                args=[
                    {"visible": vis},
                    {"title": f"3. Marketing Conversion Funnel — {label}"},
                ],
            )
        )

    fig.update_layout(
        title="3. Marketing Conversion Funnel — All Channels",
        template="plotly_white",
        font=dict(family=FONT_STACK, size=12, color="#0F172A"),
        updatemenus=[
            dict(
                buttons=buttons,
                direction="down",
                showactive=True,
                x=1.0,
                xanchor="right",
                y=1.15,
                yanchor="top",
                bgcolor="#F1F5F9",
                bordercolor="#CBD5E1",
            )
        ],
        margin=dict(t=80, b=40, l=140, r=40),
        height=430,
    )
    return fig


def _chart_adset_scatter(results: AnalyticsResults) -> go.Figure:
    """Create Ad-Set Efficiency Scatter Plot (Spend vs. ROAS, bubble = Revenue)."""
    df = results.adset_audit.copy()
    fig = go.Figure()

    for action, color in ACTION_COLORS.items():
        sub = df[df["optimization_action"] == action]
        if sub.empty:
            continue
        custom = list(
            zip(
                sub["ad_set_name"],
                sub["channel"],
                sub["revenue_inr"],
                sub["cac"],
                sub["sku_id"],
                sub["sku_stock_status"],
                sub["bottleneck_alert"],
                sub["recommended_weekly_shift_inr"],
            )
        )
        symbols = ["diamond" if bn == "Inventory Bottleneck Alert" else "circle" for bn in sub["bottleneck_alert"]]
        fig.add_trace(
            go.Scatter(
                x=sub["spend_inr"],
                y=sub["roas"],
                mode="markers",
                name=action,
                marker=dict(
                    size=sub["revenue_inr"] / 180000.0 + 10,
                    color=color,
                    symbol=symbols,
                    opacity=0.85,
                    line=dict(width=1.5, color="#0F172A"),
                ),
                customdata=custom,
                hovertemplate=(
                    "<b>%{customdata[0]}</b> (%{customdata[1]})<br>"
                    "12W Spend: \u20b9%{x:,.0f} | ROAS: %{y:.2f}x<br>"
                    "12W Revenue: \u20b9%{customdata[2]:,.0f} | CAC: \u20b9%{customdata[3]:,.0f}<br>"
                    "SKU: %{customdata[4]} (%{customdata[5]})<br>"
                    "Alert: <b>%{customdata[6]}</b><br>"
                    "Weekly Shift: <b>\u20b9%{customdata[7]:+,.0f}</b><extra></extra>"
                ),
            )
        )

    fig.add_hline(
        y=3.5, line_dash="dash", line_color="#16A34A",
        annotation_text="Scale Threshold (3.5x ROAS)", annotation_position="top left",
    )
    fig.add_hline(
        y=2.0, line_dash="dash", line_color="#DC2626",
        annotation_text="Cut/Optimize Floor (2.0x ROAS)", annotation_position="bottom left",
    )

    fig.update_layout(
        title="4. Ad-Set Efficiency Scatter (Diamonds = Inventory Bottleneck Alert, Size = Revenue)",
        template="plotly_white",
        font=dict(family=FONT_STACK, size=12, color="#0F172A"),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(t=80, b=50, l=65, r=30),
        height=440,
    )
    fig.update_xaxes(title_text="12-Week Ad Set Spend (INR)", tickprefix="\u20b9")
    fig.update_yaxes(title_text="ROAS (x)", ticksuffix="x")
    return fig


def _chart_sku_velocity_doi(results: AnalyticsResults) -> go.Figure:
    """Create SKU Days of Inventory vs. Sales Velocity risk panel for all 25 SKUs."""
    sku_df = results.sku_forecast.copy()
    bn_skus = set(
        results.adset_audit.loc[
            results.adset_audit["bottleneck_alert"] == "Inventory Bottleneck Alert", "sku_id"
        ]
    )
    sku_df["display_label"] = sku_df.apply(
        lambda r: f"{r['sku_id']} {'[BN] ' if r['sku_id'] in bn_skus else ''}- {r['sku_name'][:26]}",
        axis=1,
    )
    # Cap displayed bar length for readability while preserving exact DOI in hover/text
    sku_df = sku_df.sort_values("doi_days", ascending=True).reset_index(drop=True)
    sku_df["doi_capped"] = sku_df["doi_days"].clip(upper=45.0)

    fig = make_subplots(
        rows=1,
        cols=2,
        shared_yaxes=True,
        column_widths=[0.62, 0.38],
        subplot_titles=("Days of Inventory Remaining (DOI, capped at 45d)", "4W WMA Daily Velocity (Units/Day)"),
        horizontal_spacing=0.05,
    )

    for risk_label, color in RISK_COLORS.items():
        sub = sku_df[sku_df["stockout_risk_status"] == risk_label]
        if sub.empty:
            continue
        fig.add_trace(
            go.Bar(
                name=risk_label,
                y=sub["display_label"],
                x=sub["doi_capped"],
                orientation="h",
                marker_color=color,
                text=[f"{v:.1f}d" for v in sub["doi_days"]],
                textposition="outside",
                customdata=list(zip(sub["doi_days"], sub["total_stock_units"], sub["fill_rate_pct"], sub["recommended_reorder_qty"])),
                hovertemplate=(
                    "<b>%{y}</b><br>"
                    "Exact DOI: %{customdata[0]:.1f} days<br>"
                    "Total Stock: %{customdata[1]:,.0f} units<br>"
                    "Fill Rate: %{customdata[2]:.1%}<br>"
                    "Recommended Reorder: %{customdata[3]:,.0f} units<extra></extra>"
                ),
            ),
            row=1,
            col=1,
        )

    # Right subplot: Heatmap-colored Sales Velocity bars
    fig.add_trace(
        go.Bar(
            name="Forecast Daily Velocity",
            y=sku_df["display_label"],
            x=sku_df["forecasted_daily_velocity"],
            orientation="h",
            marker=dict(
                color=sku_df["forecasted_daily_velocity"],
                colorscale="Teal",
                showscale=False,
            ),
            text=[f"{v:.1f}/d" for v in sku_df["forecasted_daily_velocity"]],
            textposition="outside",
            showlegend=False,
            customdata=list(zip(sku_df["wma_4w_weekly_demand"], sku_df["next_4w_demand_forecast"])),
            hovertemplate=(
                "<b>%{y}</b><br>"
                "Daily Velocity: %{x:.1f} units/day<br>"
                "4W WMA Weekly Demand: %{customdata[0]:,.0f} units<br>"
                "Next 4W Forecast: %{customdata[1]:,.0f} units<extra></extra>"
            ),
        ),
        row=1,
        col=2,
    )

    fig.add_vline(x=7, line_dash="dash", line_color="#DC2626", row=1, col=1)
    fig.add_vline(x=14, line_dash="dash", line_color="#D97706", row=1, col=1)

    fig.update_layout(
        title="5. SKU Stockout Risk & Sales Velocity Matrix ([BN] = High-ROAS Inventory Bottleneck SKU)",
        template="plotly_white",
        font=dict(family=FONT_STACK, size=11, color="#0F172A"),
        legend=dict(orientation="h", yanchor="bottom", y=1.03, xanchor="right", x=1),
        margin=dict(t=85, b=45, l=230, r=45),
        height=720,
    )
    fig.update_xaxes(title_text="Days of Inventory (DOI)", range=[0, 52], row=1, col=1)
    fig.update_xaxes(title_text="Units / Day", row=1, col=2)
    return fig


def _build_action_table_html(results: AnalyticsResults) -> str:
    """Render an HTML summary table of high-priority ad-set & bottleneck actions."""
    df = results.adset_audit[
        (results.adset_audit["optimization_action"] != "Maintain / Optimize")
        | (results.adset_audit["bottleneck_alert"] == "Inventory Bottleneck Alert")
    ].copy()
    df = df.sort_values(["bottleneck_alert", "recommended_weekly_shift_inr"], ascending=[True, True])

    rows_html = []
    for row in df.itertuples(index=False):
        action_cls = "badge-green" if "Scale" in row.optimization_action else "badge-red"
        bn_cls = (
            "badge-red"
            if row.bottleneck_alert == "Inventory Bottleneck Alert"
            else ("badge-amber" if row.bottleneck_alert == "Low Stock Watch" else "badge-green")
        )
        shift_str = f"\u20b9{row.recommended_weekly_shift_inr:+,.0f}"
        shift_cls = "pos" if row.recommended_weekly_shift_inr > 0 else ("neg" if row.recommended_weekly_shift_inr < 0 else "")
        rows_html.append(
            f"<tr>"
            f"<td><b>{html.escape(row.ad_set_id)}</b></td>"
            f"<td>{html.escape(row.ad_set_name)}</td>"
            f"<td>{html.escape(row.channel)}</td>"
            f"<td>{row.roas:.2f}x</td>"
            f"<td>\u20b9{row.cac:,.0f}</td>"
            f"<td><span class='badge {action_cls}'>{html.escape(row.optimization_action)}</span></td>"
            f"<td>{html.escape(row.sku_id)} ({row.sku_doi_days:.1f}d)</td>"
            f"<td><span class='badge {bn_cls}'>{html.escape(row.bottleneck_alert)}</span></td>"
            f"<td class='{shift_cls}'><b>{shift_str}</b></td>"
            f"<td>\u20b9{row.new_weekly_budget_inr:,.0f}</td>"
            f"</tr>"
        )

    return (
        "<div class='card full-width'>"
        "<h3>6. Priority Optimization & Inventory Bottleneck Action Plan</h3>"
        "<div class='table-wrap'>"
        "<table><thead><tr>"
        "<th>Ad Set ID</th><th>Ad Set Name</th><th>Channel</th><th>ROAS</th>"
        "<th>CAC</th><th>Optimization Action</th><th>SKU (DOI)</th>"
        "<th>Inventory Alert</th><th>Weekly Budget Shift</th><th>New Weekly Budget</th>"
        "</tr></thead><tbody>"
        + "".join(rows_html)
        + "</tbody></table></div></div>"
    )


def build_dashboard(
    results: AnalyticsResults,
    output_path: str | Path = "output/D2C_Growth_Dashboard.html",
) -> Path:
    """Render and write the self-contained interactive Plotly HTML dashboard."""
    out_file = Path(output_path)
    out_file.parent.mkdir(parents=True, exist_ok=True)

    k = results.executive_kpis
    fig1 = _chart_channel_spend_rev_roas(results)
    fig2 = _chart_weekly_cac_aov(results)
    fig3 = _chart_conversion_funnel(results)
    fig4 = _chart_adset_scatter(results)
    fig5 = _chart_sku_velocity_doi(results)

    # Embed Plotly JS once in the first figure so the file works 100% offline.
    div1 = pio.to_html(fig1, full_html=False, include_plotlyjs=True)
    div2 = pio.to_html(fig2, full_html=False, include_plotlyjs=False)
    div3 = pio.to_html(fig3, full_html=False, include_plotlyjs=False)
    div4 = pio.to_html(fig4, full_html=False, include_plotlyjs=False)
    div5 = pio.to_html(fig5, full_html=False, include_plotlyjs=False)
    table_html = _build_action_table_html(results)

    kpi_cards = [
        ("Total 12W Spend", _fmt_inr_compact(float(k["total_spend_inr"])), "Across 4 Paid Channels"),
        ("Total 12W Revenue", _fmt_inr_compact(float(k["total_revenue_inr"])), f"{k['total_orders']:,} Paid Orders"),
        ("Blended ROAS", f"{k['blended_roas']:.2f}x", "Target >= 2.50x"),
        ("Blended CAC", f"\u20b9{k['blended_cac_inr']:,.0f}", f"{k['total_new_customers']:,} New Customers"),
        ("Blended AOV", f"\u20b9{k['blended_aov_inr']:,.0f}", f"CTR {k['overall_ctr']:.2%} | CVR {k['overall_cvr']:.2%}"),
        ("Weekly Reallocation Pool", _fmt_inr_compact(float(k["weekly_reallocation_pool_inr"])), f"{k['underperforming_adsets']} Cut -> {k['scale_adsets']} Scale"),
        ("Inventory Bottlenecks", f"{k['bottleneck_alerts']}", "High-ROAS Ad Sets on Low Stock"),
        ("Critical SKUs (<7d)", f"{k['critical_skus']} / 25", f"+ {k['watch_skus']} SKUs on Watch (7-14d)"),
    ]

    cards_html = "".join(
        f"<div class='kpi-card'><div class='kpi-label'>{html.escape(lbl)}</div>"
        f"<div class='kpi-val'>{html.escape(val)}</div>"
        f"<div class='kpi-sub'>{html.escape(sub)}</div></div>"
        for lbl, val, sub in kpi_cards
    )

    page_html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>D2C Omnichannel Growth & Performance Marketing Dashboard</title>
  <style>
    :root {{
      --bg: #f1f5f9;
      --surface: #ffffff;
      --navy: #0f172a;
      --teal: #0f766e;
      --muted: #64748b;
      --border: #e2e8f0;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: {FONT_STACK};
      background: var(--bg);
      color: var(--navy);
    }}
    .topbar {{
      background: linear-gradient(135deg, #0f172a 0%, #0f766e 100%);
      color: #ffffff;
      padding: 24px 32px;
      box-shadow: 0 2px 10px rgba(15, 23, 42, 0.15);
    }}
    .topbar h1 {{ margin: 0 0 6px 0; font-size: 24px; font-weight: 700; }}
    .topbar p {{ margin: 0; color: #cbd5e1; font-size: 14px; }}
    .container {{ max-width: 1480px; margin: 0 auto; padding: 24px 28px 48px; }}
    .kpi-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(170px, 1fr));
      gap: 14px;
      margin-bottom: 22px;
    }}
    .kpi-card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-top: 4px solid var(--teal);
      border-radius: 10px;
      padding: 14px 16px;
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.06);
    }}
    .kpi-label {{ font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; color: var(--muted); }}
    .kpi-val {{ font-size: 24px; font-weight: 800; color: var(--navy); margin: 6px 0 4px; }}
    .kpi-sub {{ font-size: 12px; color: var(--muted); }}
    .chart-grid {{
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 18px;
    }}
    .card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 14px 16px;
      box-shadow: 0 1px 4px rgba(15, 23, 42, 0.06);
    }}
    .full-width {{ grid-column: 1 / -1; }}
    h3 {{ margin: 4px 0 14px; font-size: 16px; color: var(--navy); }}
    .table-wrap {{ overflow-x: auto; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
    th {{
      background: #0f172a; color: #ffffff; text-align: left;
      padding: 10px 12px; font-weight: 600; white-space: nowrap;
    }}
    td {{ padding: 9px 12px; border-bottom: 1px solid var(--border); white-space: nowrap; }}
    tr:nth-child(even) td {{ background: #f8fafc; }}
    .badge {{
      display: inline-block; padding: 3px 9px; border-radius: 999px;
      font-size: 11px; font-weight: 700;
    }}
    .badge-green {{ background: #dcfce7; color: #166534; }}
    .badge-amber {{ background: #fef3c7; color: #92400e; }}
    .badge-red {{ background: #fee2e2; color: #991b1b; }}
    .pos {{ color: #166534; }}
    .neg {{ color: #991b1b; }}
    @media (max-width: 1024px) {{
      .chart-grid {{ grid-template-columns: 1fr; }}
    }}
  </style>
</head>
<body>
  <header class="topbar">
    <h1>VedaGlow Naturals — D2C Omnichannel Growth &amp; Performance Marketing Dashboard</h1>
    <p>12-Week Growth Analytics | Meta Ads, Google Ads, Marketplaces (Amazon/Flipkart) &amp; Quick Commerce (Blinkit/Zepto) | 25-SKU Inventory Intelligence</p>
  </header>
  <main class="container">
    <section class="kpi-grid">{cards_html}</section>
    <section class="chart-grid">
      <div class="card">{div1}</div>
      <div class="card">{div3}</div>
      <div class="card full-width">{div2}</div>
      <div class="card full-width">{div4}</div>
      <div class="card full-width">{div5}</div>
      {table_html}
    </section>
  </main>
</body>
</html>
"""

    out_file.write_text(page_html, encoding="utf-8")
    return out_file


if __name__ == "__main__":
    from src.analytics_engine import run_analytics

    res = run_analytics()
    saved = build_dashboard(res)
    print(f"Saved Plotly dashboard: {saved}")
