"""Build the automated, formula-driven MS Excel workbook via openpyxl.

Generates ``output/D2C_Omnichannel_Performance_Tracker.xlsx`` with 5 tabs:
1. ``Executive_KPI_Summary``: Channel & weekly rollups using SUMIFS, AVERAGEIFS,
   XLOOKUP, and IFERROR plus native openpyxl bar and line charts.
2. ``Funnel_&_AdSet_Audit``: Ad-set diagnostics pulling SKU stock status via
   XLOOKUP, budget reallocation formulas, and red/amber/green conditional formats.
3. ``SKU_Inventory_&_Forecast``: Fill rate, DOI, reorder point, 4-week WMA
   demand forecast, conditional formatting, and DOI bar chart.
4. ``Raw_Campaign_Data``: Clean, flat 240-row source table.
5. ``Raw_SKU_Data``: Clean, flat 25-SKU source table with weekly units.
"""

from __future__ import annotations

from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.analytics_engine import AnalyticsResults

# Palette (Clean Executive Slate / Teal / Emerald / Coral)
NAVY_DARK = "1E293B"
TEAL_HEADER = "0F766E"
SLATE_SUB = "334155"
ZEBRA_FILL = "F8FAFC"
TOTAL_FILL = "E2E8F0"
CARD_BG = "F1F5F9"
CARD_ACCENT = "0F766E"

GREEN_BG = "DCFCE7"
GREEN_FG = "166534"
AMBER_BG = "FEF3C7"
AMBER_FG = "92400E"
RED_BG = "FEE2E2"
RED_FG = "991B1B"

THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)
TOTAL_BORDER = Border(
    top=Side(style="thin", color="475569"),
    bottom=Side(style="double", color="1E293B"),
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
)

FONT_FAMILY = "Calibri"
INR_FMT = '"\u20b9"#,##0'
INR_DEC_FMT = '"\u20b9"#,##0.00'
INT_FMT = "#,##0"
DEC1_FMT = "#,##0.0"
ROAS_FMT = '0.00"x"'
PCT_FMT = "0.00%"


def _xlookup_with_fallback(lookup_val: str, lookup_arr: str, return_arr: str, default: str) -> str:
    """Return an XLOOKUP formula wrapped in IFERROR+INDEX/MATCH for cross-version safety."""
    return (
        f"IFERROR(_xlfn.XLOOKUP({lookup_val},{lookup_arr},{return_arr},{default}),"
        f"IFERROR(INDEX({return_arr},MATCH({lookup_val},{lookup_arr},0)),{default}))"
    )


def _style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    """Apply a clean two-row executive banner at the top of an analytics sheet."""
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)

    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
    c1.fill = PatternFill("solid", fgColor=NAVY_DARK)
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = Font(name=FONT_FAMILY, size=10, italic=True, color="E2E8F0")
    c2.fill = PatternFill("solid", fgColor=SLATE_SUB)
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20


def _style_header_row(ws, row_idx: int, headers: list[str], fill_color: str = TEAL_HEADER) -> None:
    """Write and style a table header row."""
    ws.row_dimensions[row_idx].height = 26
    fill = PatternFill("solid", fgColor=fill_color)
    font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=text)
        cell.fill = fill
        cell.font = font
        cell.alignment = align
        cell.border = THIN_BORDER


def _style_data_row(ws, row_idx: int, max_col: int, is_total: bool = False) -> None:
    """Apply consistent row styling (zebra striping or total highlight)."""
    ws.row_dimensions[row_idx].height = 20
    if is_total:
        fill = PatternFill("solid", fgColor=TOTAL_FILL)
        font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY_DARK)
        border = TOTAL_BORDER
    else:
        bg = ZEBRA_FILL if row_idx % 2 == 0 else "FFFFFF"
        fill = PatternFill("solid", fgColor=bg)
        font = Font(name=FONT_FAMILY, size=10, color="0F172A")
        border = THIN_BORDER

    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.fill = fill
        cell.font = font
        cell.border = border
        if cell.alignment is None or cell.alignment.horizontal is None:
            cell.alignment = Alignment(vertical="center")


def _auto_fit_columns(ws, min_width: int = 11, max_width: int = 34, header_row: int = 1) -> None:
    """Set readable column widths based on cell content lengths."""
    for col_cells in ws.columns:
        col_idx = col_cells[0].column
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in col_cells:
            if cell.row < header_row:
                continue
            val = cell.value
            if val is None or (isinstance(val, str) and val.startswith("=")):
                continue
            text_len = len(str(val))
            if text_len > max_len:
                max_len = text_len
        header_val = ws.cell(row=header_row, column=col_idx).value
        if header_val:
            max_len = max(max_len, len(str(header_val)))
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, max_len + 4))


def _write_raw_campaign_sheet(wb: openpyxl.Workbook, results: AnalyticsResults) -> int:
    """Populate Tab 4: Raw_Campaign_Data (clean, Google-Sheets-ready table)."""
    ws = wb.create_sheet("Raw_Campaign_Data")
    ws.views.sheetView[0].showGridLines = True
    df = results.raw_campaigns

    headers = list(df.columns)
    _style_header_row(ws, 1, headers, fill_color=NAVY_DARK)

    num_formats = {
        "week_num": INT_FMT,
        "spend_inr": INR_DEC_FMT,
        "impressions": INT_FMT,
        "clicks": INT_FMT,
        "add_to_cart": INT_FMT,
        "orders": INT_FMT,
        "new_customers": INT_FMT,
        "revenue_inr": INR_DEC_FMT,
    }

    for r_idx, row in enumerate(df.itertuples(index=False), start=2):
        for c_idx, (col_name, val) in enumerate(zip(headers, row), start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            if col_name in num_formats:
                cell.number_format = num_formats[col_name]
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = THIN_BORDER
            cell.font = Font(name=FONT_FAMILY, size=10, color="0F172A")

    last_row = len(df) + 1
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last_row}"
    _auto_fit_columns(ws, min_width=12, max_width=28, header_row=1)
    return last_row


def _write_raw_sku_sheet(wb: openpyxl.Workbook, results: AnalyticsResults) -> int:
    """Populate Tab 5: Raw_SKU_Data (clean, Google-Sheets-ready table)."""
    ws = wb.create_sheet("Raw_SKU_Data")
    ws.views.sheetView[0].showGridLines = True
    df = results.raw_sku_enriched

    headers = list(df.columns)
    _style_header_row(ws, 1, headers, fill_color=NAVY_DARK)

    inr_cols = {"mrp_inr", "selling_price_inr", "cogs_inr"}
    text_cols = {"sku_id", "sku_name", "category"}

    for r_idx, row in enumerate(df.itertuples(index=False), start=2):
        for c_idx, (col_name, val) in enumerate(zip(headers, row), start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            if col_name in inr_cols:
                cell.number_format = INR_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name not in text_cols:
                cell.number_format = INT_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = THIN_BORDER
            cell.font = Font(name=FONT_FAMILY, size=10, color="0F172A")

    last_row = len(df) + 1
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last_row}"
    _auto_fit_columns(ws, min_width=10, max_width=36, header_row=1)
    return last_row


def _add_status_cf(ws, cell_range: str, text: str, bg: str, fg: str) -> None:
    """Add an exact-text conditional formatting rule to a range."""
    rule = CellIsRule(
        operator="equal",
        formula=[f'"{text}"'],
        stopIfTrue=True,
        fill=PatternFill("solid", fgColor=bg),
        font=Font(name=FONT_FAMILY, size=10, bold=True, color=fg),
    )
    ws.conditional_formatting.add(cell_range, rule)


def _write_sku_inventory_tab(
    wb: openpyxl.Workbook, results: AnalyticsResults, camp_last: int, sku_last: int
) -> tuple[int, int]:
    """Populate Tab 3: SKU_Inventory_&_Forecast with live formulas and DOI chart."""
    ws = wb.create_sheet("SKU_Inventory_&_Forecast")
    ws.views.sheetView[0].showGridLines = False

    headers = [
        "SKU_ID", "SKU_Name", "Category", "Selling_Price_INR",
        "Warehouse_Stock", "Dark_Store_Stock", "Total_Stock_Units",
        "Safety_Stock_Units", "Lead_Time_Days", "Open_PO_Units",
        "12W_Units_Ordered", "12W_Units_Fulfilled", "Fill_Rate_%",
        "Hist_Daily_Velocity", "4W_WMA_Weekly_Forecast", "Forecast_Daily_Velocity",
        "Days_of_Inventory_DOI", "Stockout_Risk_Status", "Reorder_Point_Units",
        "Next_4W_Demand_Forecast", "Recommended_Reorder_Qty",
        "Linked_Ad_Spend_INR", "Linked_Ad_Revenue_INR",
    ]
    n_cols = len(headers)
    _style_banner(
        ws, n_cols,
        "SKU-Level Inventory Health, Fill Rate & 4-Week WMA Demand Forecast",
        "Dynamic formulas pulling Raw_SKU_Data (W09-W12 weighted 10%/20%/30%/40%) and Raw_Campaign_Data",
    )

    ws.cell(row=4, column=1, value="25-SKU Inventory & Demand Forecasting Matrix").font = Font(
        name=FONT_FAMILY, size=11, bold=True, color=NAVY_DARK
    )
    _style_header_row(ws, 5, headers, fill_color=TEAL_HEADER)

    sku_ids = results.sku_forecast["sku_id"].sort_values().tolist()
    sku_rng_id = f"Raw_SKU_Data!$A$2:$A${sku_last}"
    camp_sku_rng = f"Raw_Campaign_Data!$J$2:$J${camp_last}"
    camp_spend_rng = f"Raw_Campaign_Data!$K$2:$K${camp_last}"
    camp_rev_rng = f"Raw_Campaign_Data!$Q$2:$Q${camp_last}"

    start_row = 6
    for idx, sku_id in enumerate(sku_ids):
        r = start_row + idx
        ws.cell(row=r, column=1, value=sku_id)
        ws.cell(row=r, column=2, value=f"={_xlookup_with_fallback(f'A{r}', sku_rng_id, f'Raw_SKU_Data!$B$2:$B${sku_last}', '\"\"')}")
        ws.cell(row=r, column=3, value=f"={_xlookup_with_fallback(f'A{r}', sku_rng_id, f'Raw_SKU_Data!$C$2:$C${sku_last}', '\"\"')}")
        ws.cell(row=r, column=4, value=f"={_xlookup_with_fallback(f'A{r}', sku_rng_id, f'Raw_SKU_Data!$E$2:$E${sku_last}', '0')}")
        ws.cell(row=r, column=5, value=f"={_xlookup_with_fallback(f'A{r}', sku_rng_id, f'Raw_SKU_Data!$G$2:$G${sku_last}', '0')}")
        ws.cell(row=r, column=6, value=f"={_xlookup_with_fallback(f'A{r}', sku_rng_id, f'Raw_SKU_Data!$H$2:$H${sku_last}', '0')}")
        ws.cell(row=r, column=7, value=f"=E{r}+F{r}")
        ws.cell(row=r, column=8, value=f"={_xlookup_with_fallback(f'A{r}', sku_rng_id, f'Raw_SKU_Data!$J$2:$J${sku_last}', '0')}")
        ws.cell(row=r, column=9, value=f"={_xlookup_with_fallback(f'A{r}', sku_rng_id, f'Raw_SKU_Data!$K$2:$K${sku_last}', '0')}")
        ws.cell(row=r, column=10, value=f"={_xlookup_with_fallback(f'A{r}', sku_rng_id, f'Raw_SKU_Data!$L$2:$L${sku_last}', '0')}")
        ws.cell(row=r, column=11, value=f"={_xlookup_with_fallback(f'A{r}', sku_rng_id, f'Raw_SKU_Data!$M$2:$M${sku_last}', '0')}")
        ws.cell(row=r, column=12, value=f"={_xlookup_with_fallback(f'A{r}', sku_rng_id, f'Raw_SKU_Data!$N$2:$N${sku_last}', '0')}")
        ws.cell(row=r, column=13, value=f"=IFERROR(L{r}/K{r},0)")
        ws.cell(row=r, column=14, value=f"=IFERROR(K{r}/84,0)")

        w09 = _xlookup_with_fallback(f"A{r}", sku_rng_id, f"Raw_SKU_Data!$W$2:$W${sku_last}", "0")
        w10 = _xlookup_with_fallback(f"A{r}", sku_rng_id, f"Raw_SKU_Data!$X$2:$X${sku_last}", "0")
        w11 = _xlookup_with_fallback(f"A{r}", sku_rng_id, f"Raw_SKU_Data!$Y$2:$Y${sku_last}", "0")
        w12 = _xlookup_with_fallback(f"A{r}", sku_rng_id, f"Raw_SKU_Data!$Z$2:$Z${sku_last}", "0")
        ws.cell(row=r, column=15, value=f"=0.1*{w09}+0.2*{w10}+0.3*{w11}+0.4*{w12}")
        ws.cell(row=r, column=16, value=f"=IFERROR(O{r}/7,0)")
        ws.cell(row=r, column=17, value=f"=IFERROR(G{r}/P{r},0)")
        ws.cell(row=r, column=18, value=f'=IF(Q{r}<7,"Critical (<7d)",IF(Q{r}<=14,"Watch (7-14d)","Healthy (>14d)"))')
        ws.cell(row=r, column=19, value=f"=(P{r}*I{r})+H{r}")
        ws.cell(row=r, column=20, value=f"=O{r}*4")
        ws.cell(row=r, column=21, value=f"=MAX(0,(T{r}+H{r})-(G{r}+J{r}))")
        ws.cell(row=r, column=22, value=f"=SUMIFS({camp_spend_rng},{camp_sku_rng},A{r})")
        ws.cell(row=r, column=23, value=f"=SUMIFS({camp_rev_rng},{camp_sku_rng},A{r})")

        _style_data_row(ws, r, n_cols)

        # Format cells
        for c in (4, 22, 23):
            ws.cell(row=r, column=c).number_format = INR_FMT
        for c in (5, 6, 7, 8, 9, 10, 11, 12, 19, 20, 21):
            ws.cell(row=r, column=c).number_format = INT_FMT
        ws.cell(row=r, column=13).number_format = PCT_FMT
        for c in (14, 15, 16, 17):
            ws.cell(row=r, column=c).number_format = DEC1_FMT
        ws.cell(row=r, column=18).alignment = Alignment(horizontal="center", vertical="center")

    end_row = start_row + len(sku_ids) - 1
    tot_row = end_row + 1
    ws.cell(row=tot_row, column=1, value="Total / Avg")
    for c in (5, 6, 7, 8, 10, 11, 12, 15, 19, 20, 21, 22, 23):
        col_ltr = get_column_letter(c)
        ws.cell(row=tot_row, column=c, value=f"=SUM({col_ltr}{start_row}:{col_ltr}{end_row})")
    ws.cell(row=tot_row, column=13, value=f"=IFERROR(L{tot_row}/K{tot_row},0)")
    ws.cell(row=tot_row, column=14, value=f"=AVERAGE(N{start_row}:N{end_row})")
    ws.cell(row=tot_row, column=16, value=f"=AVERAGE(P{start_row}:P{end_row})")
    ws.cell(row=tot_row, column=17, value=f"=AVERAGE(Q{start_row}:Q{end_row})")
    _style_data_row(ws, tot_row, n_cols, is_total=True)

    for c in (22, 23):
        ws.cell(row=tot_row, column=c).number_format = INR_FMT
    for c in (5, 6, 7, 8, 10, 11, 12, 19, 20, 21):
        ws.cell(row=tot_row, column=c).number_format = INT_FMT
    ws.cell(row=tot_row, column=13).number_format = PCT_FMT
    for c in (14, 15, 16, 17):
        ws.cell(row=tot_row, column=c).number_format = DEC1_FMT

    # Conditional formatting
    risk_rng = f"R{start_row}:R{end_row}"
    _add_status_cf(ws, risk_rng, "Critical (<7d)", RED_BG, RED_FG)
    _add_status_cf(ws, risk_rng, "Watch (7-14d)", AMBER_BG, AMBER_FG)
    _add_status_cf(ws, risk_rng, "Healthy (>14d)", GREEN_BG, GREEN_FG)

    fill_rng = f"M{start_row}:M{end_row}"
    ws.conditional_formatting.add(
        fill_rng,
        CellIsRule(operator="lessThan", formula=["0.92"], stopIfTrue=True, fill=PatternFill("solid", fgColor=RED_BG), font=Font(color=RED_FG, bold=True)),
    )
    ws.conditional_formatting.add(
        fill_rng,
        CellIsRule(operator="greaterThanOrEqual", formula=["0.97"], stopIfTrue=True, fill=PatternFill("solid", fgColor=GREEN_BG), font=Font(color=GREEN_FG)),
    )

    # Native BarChart: Days of Inventory (DOI) by SKU
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Days of Inventory Remaining (DOI) by SKU"
    chart.y_axis.title = "Days of Inventory"
    chart.x_axis.title = "SKU ID"
    chart.legend = None
    data_ref = Reference(ws, min_col=17, min_row=5, max_row=end_row)
    cats_ref = Reference(ws, min_col=1, min_row=start_row, max_row=end_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 28
    chart.height = 12
    ws.add_chart(chart, f"A{tot_row + 2}")

    ws.freeze_panes = "C6"
    _auto_fit_columns(ws, min_width=12, max_width=34, header_row=5)
    return start_row, end_row


def _write_adset_audit_tab(
    wb: openpyxl.Workbook,
    results: AnalyticsResults,
    camp_last: int,
    sku_start: int,
    sku_end: int,
) -> tuple[int, int]:
    """Populate Tab 2: Funnel_&_AdSet_Audit with XLOOKUP & Optimization rules."""
    ws = wb.create_sheet("Funnel_&_AdSet_Audit")
    ws.views.sheetView[0].showGridLines = False

    headers = [
        "Ad_Set_ID", "Ad_Set_Name", "Channel", "Subchannel", "Primary_SKU_ID",
        "SKU_Name", "Spend_12W_INR", "Avg_Weekly_Spend_INR", "Impressions",
        "Clicks", "Add_to_Cart", "Orders", "New_Customers", "Revenue_12W_INR",
        "CTR", "ATC_Rate", "CVR", "AOV_INR", "ROAS", "CAC_INR",
        "Channel_Avg_CAC_INR", "CAC_vs_Channel_Avg", "Optimization_Action",
        "SKU_DOI_Days", "SKU_Stock_Status", "Bottleneck_Alert",
        "Scale_Weight", "Recommended_Weekly_Shift_INR", "New_Weekly_Budget_INR",
    ]
    n_cols = len(headers)
    _style_banner(
        ws, n_cols,
        "Funnel & Ad-Set Diagnostic Audit + Inventory Bottleneck Alerts",
        "12-week funnel conversion audit, ROAS/CAC optimization triggers, XLOOKUP SKU stock status & zero-sum weekly budget shifts",
    )

    ws.cell(row=4, column=1, value="Ad-Set Funnel & Optimization Matrix").font = Font(
        name=FONT_FAMILY, size=11, bold=True, color=NAVY_DARK
    )
    _style_header_row(ws, 5, headers, fill_color=TEAL_HEADER)

    audit_df = results.adset_audit
    start_row = 6
    end_row = start_row + len(audit_df) - 1

    camp_adset_rng = f"Raw_Campaign_Data!$H$2:$H${camp_last}"
    sku_id_rng = f"'SKU_Inventory_&_Forecast'!$A${sku_start}:$A${sku_end}"
    sku_name_rng = f"'SKU_Inventory_&_Forecast'!$B${sku_start}:$B${sku_end}"
    sku_doi_rng = f"'SKU_Inventory_&_Forecast'!$Q${sku_start}:$Q${sku_end}"
    sku_stat_rng = f"'SKU_Inventory_&_Forecast'!$R${sku_start}:$R${sku_end}"
    ch_name_rng = "Executive_KPI_Summary!$A$10:$A$13"
    ch_cac_rng = "Executive_KPI_Summary!$J$10:$J$13"

    for idx, row in enumerate(audit_df.itertuples(index=False)):
        r = start_row + idx
        ws.cell(row=r, column=1, value=row.ad_set_id)
        ws.cell(row=r, column=2, value=row.ad_set_name)
        ws.cell(row=r, column=3, value=row.channel)
        ws.cell(row=r, column=4, value=row.platform_subchannel)
        ws.cell(row=r, column=5, value=row.sku_id)

        ws.cell(row=r, column=6, value=f"={_xlookup_with_fallback(f'E{r}', sku_id_rng, sku_name_rng, '\"\"')}")
        ws.cell(row=r, column=7, value=f"=SUMIFS(Raw_Campaign_Data!$K$2:$K${camp_last},{camp_adset_rng},A{r})")
        ws.cell(row=r, column=8, value=f"=G{r}/12")
        ws.cell(row=r, column=9, value=f"=SUMIFS(Raw_Campaign_Data!$L$2:$L${camp_last},{camp_adset_rng},A{r})")
        ws.cell(row=r, column=10, value=f"=SUMIFS(Raw_Campaign_Data!$M$2:$M${camp_last},{camp_adset_rng},A{r})")
        ws.cell(row=r, column=11, value=f"=SUMIFS(Raw_Campaign_Data!$N$2:$N${camp_last},{camp_adset_rng},A{r})")
        ws.cell(row=r, column=12, value=f"=SUMIFS(Raw_Campaign_Data!$O$2:$O${camp_last},{camp_adset_rng},A{r})")
        ws.cell(row=r, column=13, value=f"=SUMIFS(Raw_Campaign_Data!$P$2:$P${camp_last},{camp_adset_rng},A{r})")
        ws.cell(row=r, column=14, value=f"=SUMIFS(Raw_Campaign_Data!$Q$2:$Q${camp_last},{camp_adset_rng},A{r})")

        ws.cell(row=r, column=15, value=f"=IFERROR(J{r}/I{r},0)")
        ws.cell(row=r, column=16, value=f"=IFERROR(K{r}/J{r},0)")
        ws.cell(row=r, column=17, value=f"=IFERROR(L{r}/J{r},0)")
        ws.cell(row=r, column=18, value=f"=IFERROR(N{r}/L{r},0)")
        ws.cell(row=r, column=19, value=f"=IFERROR(N{r}/G{r},0)")
        ws.cell(row=r, column=20, value=f"=IFERROR(G{r}/M{r},0)")
        ws.cell(row=r, column=21, value=f"={_xlookup_with_fallback(f'C{r}', ch_name_rng, ch_cac_rng, '0')}")
        ws.cell(row=r, column=22, value=f"=IFERROR(T{r}/U{r},0)")
        ws.cell(
            row=r,
            column=23,
            value=f'=IF(OR(S{r}<2,T{r}>1.3*U{r}),"Underperforming - Cut/Optimize",IF(S{r}>3.5,"Scale - Reallocate Budget","Maintain / Optimize"))',
        )
        ws.cell(row=r, column=24, value=f"={_xlookup_with_fallback(f'E{r}', sku_id_rng, sku_doi_rng, '0')}")
        ws.cell(row=r, column=25, value=f"={_xlookup_with_fallback(f'E{r}', sku_id_rng, sku_stat_rng, '\"Unknown\"')}")
        ws.cell(
            row=r,
            column=26,
            value=f'=IF(AND(S{r}>3.5,X{r}<=14),"Inventory Bottleneck Alert",IF(X{r}<=14,"Low Stock Watch","OK"))',
        )
        ws.cell(row=r, column=27, value=f'=IF(AND(W{r}="Scale - Reallocate Budget",Z{r}="OK"),H{r}*S{r},0)')
        ws.cell(
            row=r,
            column=28,
            value=(
                f'=IF(W{r}="Underperforming - Cut/Optimize",-0.3*H{r},'
                f'IF(AA{r}>0,(AA{r}/SUM($AA${start_row}:$AA${end_row}))*'
                f'SUMIFS($H${start_row}:$H${end_row},$W${start_row}:$W${end_row},"Underperforming - Cut/Optimize")*0.3,0))'
            ),
        )
        ws.cell(row=r, column=29, value=f"=H{r}+AB{r}")

        _style_data_row(ws, r, n_cols)

        for c in (7, 8, 14, 18, 20, 21, 28, 29):
            ws.cell(row=r, column=c).number_format = INR_FMT
        for c in (9, 10, 11, 12, 13):
            ws.cell(row=r, column=c).number_format = INT_FMT
        for c in (15, 16, 17):
            ws.cell(row=r, column=c).number_format = PCT_FMT
        for c in (19, 22):
            ws.cell(row=r, column=c).number_format = ROAS_FMT
        ws.cell(row=r, column=24).number_format = DEC1_FMT
        ws.cell(row=r, column=27).number_format = INT_FMT
        for c in (23, 25, 26):
            ws.cell(row=r, column=c).alignment = Alignment(horizontal="center", vertical="center")

    tot_row = end_row + 1
    ws.cell(row=tot_row, column=1, value="Total / Blended")
    for c in (7, 8, 9, 10, 11, 12, 13, 14, 27, 28, 29):
        col_ltr = get_column_letter(c)
        ws.cell(row=tot_row, column=c, value=f"=SUM({col_ltr}{start_row}:{col_ltr}{end_row})")
    ws.cell(row=tot_row, column=15, value=f"=IFERROR(J{tot_row}/I{tot_row},0)")
    ws.cell(row=tot_row, column=16, value=f"=IFERROR(K{tot_row}/J{tot_row},0)")
    ws.cell(row=tot_row, column=17, value=f"=IFERROR(L{tot_row}/J{tot_row},0)")
    ws.cell(row=tot_row, column=18, value=f"=IFERROR(N{tot_row}/L{tot_row},0)")
    ws.cell(row=tot_row, column=19, value=f"=IFERROR(N{tot_row}/G{tot_row},0)")
    ws.cell(row=tot_row, column=20, value=f"=IFERROR(G{tot_row}/M{tot_row},0)")
    _style_data_row(ws, tot_row, n_cols, is_total=True)

    for c in (7, 8, 14, 18, 20, 28, 29):
        ws.cell(row=tot_row, column=c).number_format = INR_FMT
    for c in (9, 10, 11, 12, 13, 27):
        ws.cell(row=tot_row, column=c).number_format = INT_FMT
    for c in (15, 16, 17):
        ws.cell(row=tot_row, column=c).number_format = PCT_FMT
    ws.cell(row=tot_row, column=19).number_format = ROAS_FMT

    # Conditional formatting (Red / Amber / Green)
    opt_rng = f"W{start_row}:W{end_row}"
    _add_status_cf(ws, opt_rng, "Scale - Reallocate Budget", GREEN_BG, GREEN_FG)
    _add_status_cf(ws, opt_rng, "Underperforming - Cut/Optimize", RED_BG, RED_FG)
    _add_status_cf(ws, opt_rng, "Maintain / Optimize", AMBER_BG, AMBER_FG)

    stock_rng = f"Y{start_row}:Y{end_row}"
    _add_status_cf(ws, stock_rng, "Critical (<7d)", RED_BG, RED_FG)
    _add_status_cf(ws, stock_rng, "Watch (7-14d)", AMBER_BG, AMBER_FG)
    _add_status_cf(ws, stock_rng, "Healthy (>14d)", GREEN_BG, GREEN_FG)

    bn_rng = f"Z{start_row}:Z{end_row}"
    _add_status_cf(ws, bn_rng, "Inventory Bottleneck Alert", RED_BG, RED_FG)
    _add_status_cf(ws, bn_rng, "Low Stock Watch", AMBER_BG, AMBER_FG)
    _add_status_cf(ws, bn_rng, "OK", GREEN_BG, GREEN_FG)

    roas_rng = f"S{start_row}:S{end_row}"
    ws.conditional_formatting.add(
        roas_rng,
        CellIsRule(operator="lessThan", formula=["2"], stopIfTrue=True, fill=PatternFill("solid", fgColor=RED_BG), font=Font(color=RED_FG, bold=True)),
    )
    ws.conditional_formatting.add(
        roas_rng,
        CellIsRule(operator="greaterThan", formula=["3.5"], stopIfTrue=True, fill=PatternFill("solid", fgColor=GREEN_BG), font=Font(color=GREEN_FG, bold=True)),
    )

    ws.freeze_panes = "D6"
    _auto_fit_columns(ws, min_width=12, max_width=32, header_row=5)
    return start_row, end_row


def _write_executive_summary_tab(
    wb: openpyxl.Workbook,
    results: AnalyticsResults,
    camp_last: int,
    audit_start: int,
    audit_end: int,
) -> None:
    """Populate Tab 1: Executive_KPI_Summary with KPI cards, rollups & charts."""
    ws = wb["Executive_KPI_Summary"]
    ws.views.sheetView[0].showGridLines = False

    ch_headers = [
        "Channel", "Spend_INR", "Impressions", "Clicks", "Orders",
        "New_Customers", "Revenue_INR", "Blended_ROAS", "Avg_AdSet_ROAS",
        "CAC_INR", "CTR", "CVR", "AOV_INR",
        "Net_Weekly_Shift_INR", "Bottleneck_Alerts", "Top_ROAS_AdSet",
    ]
    n_ch_cols = len(ch_headers)
    _style_banner(
        ws, n_ch_cols,
        "VedaGlow Naturals — D2C Omnichannel Growth & Performance Marketing Dashboard",
        "12-Week Executive Summary | Live Excel Formulas (SUMIFS, AVERAGEIFS, XLOOKUP, IFERROR) | Channels: Meta, Google, Marketplaces, Quick Commerce",
    )

    # Executive KPI Cards (Rows 4-6)
    cards = [
        (1, 2, "Total 12W Ad Spend", "=B14", INR_FMT),
        (3, 4, "Total 12W Revenue", "=G14", INR_FMT),
        (5, 6, "Blended ROAS", "=H14", ROAS_FMT),
        (7, 8, "Blended CAC", "=J14", INR_FMT),
        (9, 10, "Blended AOV", "=M14", INR_FMT),
        (11, 12, "Weekly Reallocation Pool", f"=SUMIFS('Funnel_&_AdSet_Audit'!$AB${audit_start}:$AB${audit_end},'Funnel_&_AdSet_Audit'!$AB${audit_start}:$AB${audit_end},\">0\")", INR_FMT),
        (13, 14, "High-ROAS Bottlenecks", f'=COUNTIF(\'Funnel_&_AdSet_Audit\'!$Z${audit_start}:$Z${audit_end},"Inventory Bottleneck Alert")', INT_FMT),
        (15, 16, "Critical Stock SKUs (<7d)", "=COUNTIF('SKU_Inventory_&_Forecast'!$R$6:$R$30,\"Critical (<7d)\")", INT_FMT),
    ]
    ws.row_dimensions[4].height = 18
    ws.row_dimensions[5].height = 28
    for c_start, c_end, label, formula, fmt in cards:
        ws.merge_cells(start_row=4, start_column=c_start, end_row=4, end_column=c_end)
        ws.merge_cells(start_row=5, start_column=c_start, end_row=5, end_column=c_end)
        lbl_cell = ws.cell(row=4, column=c_start, value=label)
        lbl_cell.font = Font(name=FONT_FAMILY, size=9, bold=True, color=SLATE_SUB)
        lbl_cell.fill = PatternFill("solid", fgColor=CARD_BG)
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center")

        val_cell = ws.cell(row=5, column=c_start, value=formula)
        val_cell.font = Font(name=FONT_FAMILY, size=14, bold=True, color=CARD_ACCENT)
        val_cell.fill = PatternFill("solid", fgColor=CARD_BG)
        val_cell.alignment = Alignment(horizontal="center", vertical="center")
        val_cell.number_format = fmt
        for r_card in (4, 5):
            for c_card in range(c_start, c_end + 1):
                ws.cell(row=r_card, column=c_card).border = THIN_BORDER

    # Section 1: Channel Rollup (Rows 8..14)
    ws.cell(row=8, column=1, value="1. Omnichannel Campaign Performance & Budget Reallocation Rollup").font = Font(
        name=FONT_FAMILY, size=11, bold=True, color=NAVY_DARK
    )
    _style_header_row(ws, 9, ch_headers, fill_color=TEAL_HEADER)

    channels = ["Meta Ads", "Google Ads", "Marketplaces", "Quick Commerce"]
    camp_ch_rng = f"Raw_Campaign_Data!$D$2:$D${camp_last}"
    audit_ch_rng = f"'Funnel_&_AdSet_Audit'!$C${audit_start}:$C${audit_end}"
    audit_roas_rng = f"'Funnel_&_AdSet_Audit'!$S${audit_start}:$S${audit_end}"
    audit_shift_rng = f"'Funnel_&_AdSet_Audit'!$AB${audit_start}:$AB${audit_end}"
    audit_bn_rng = f"'Funnel_&_AdSet_Audit'!$Z${audit_start}:$Z${audit_end}"
    audit_name_rng = f"'Funnel_&_AdSet_Audit'!$B${audit_start}:$B${audit_end}"

    for idx, ch in enumerate(channels):
        r = 10 + idx
        ws.cell(row=r, column=1, value=ch)
        ws.cell(row=r, column=2, value=f"=SUMIFS(Raw_Campaign_Data!$K$2:$K${camp_last},{camp_ch_rng},A{r})")
        ws.cell(row=r, column=3, value=f"=SUMIFS(Raw_Campaign_Data!$L$2:$L${camp_last},{camp_ch_rng},A{r})")
        ws.cell(row=r, column=4, value=f"=SUMIFS(Raw_Campaign_Data!$M$2:$M${camp_last},{camp_ch_rng},A{r})")
        ws.cell(row=r, column=5, value=f"=SUMIFS(Raw_Campaign_Data!$O$2:$O${camp_last},{camp_ch_rng},A{r})")
        ws.cell(row=r, column=6, value=f"=SUMIFS(Raw_Campaign_Data!$P$2:$P${camp_last},{camp_ch_rng},A{r})")
        ws.cell(row=r, column=7, value=f"=SUMIFS(Raw_Campaign_Data!$Q$2:$Q${camp_last},{camp_ch_rng},A{r})")
        ws.cell(row=r, column=8, value=f"=IFERROR(G{r}/B{r},0)")
        ws.cell(row=r, column=9, value=f"=IFERROR(AVERAGEIFS({audit_roas_rng},{audit_ch_rng},A{r}),0)")
        ws.cell(row=r, column=10, value=f"=IFERROR(B{r}/F{r},0)")
        ws.cell(row=r, column=11, value=f"=IFERROR(D{r}/C{r},0)")
        ws.cell(row=r, column=12, value=f"=IFERROR(E{r}/D{r},0)")
        ws.cell(row=r, column=13, value=f"=IFERROR(G{r}/E{r},0)")
        ws.cell(row=r, column=14, value=f"=SUMIFS({audit_shift_rng},{audit_ch_rng},A{r})")
        ws.cell(row=r, column=15, value=f'=COUNTIFS({audit_ch_rng},A{r},{audit_bn_rng},"Inventory Bottleneck Alert")')
        ws.cell(row=r, column=16, value=f"={_xlookup_with_fallback(f'A{r}', audit_ch_rng, audit_name_rng, '\"\"')}")

        _style_data_row(ws, r, n_ch_cols)
        for c in (2, 7, 10, 13, 14):
            ws.cell(row=r, column=c).number_format = INR_FMT
        for c in (3, 4, 5, 6, 15):
            ws.cell(row=r, column=c).number_format = INT_FMT
        for c in (8, 9):
            ws.cell(row=r, column=c).number_format = ROAS_FMT
        for c in (11, 12):
            ws.cell(row=r, column=c).number_format = PCT_FMT

    # Row 14: Channel Totals
    ws.cell(row=14, column=1, value="Total / Blended")
    for c in (2, 3, 4, 5, 6, 7, 14, 15):
        ltr = get_column_letter(c)
        ws.cell(row=14, column=c, value=f"=SUM({ltr}10:{ltr}13)")
    ws.cell(row=14, column=8, value="=IFERROR(G14/B14,0)")
    ws.cell(row=14, column=9, value="=AVERAGE(I10:I13)")
    ws.cell(row=14, column=10, value="=IFERROR(B14/F14,0)")
    ws.cell(row=14, column=11, value="=IFERROR(D14/C14,0)")
    ws.cell(row=14, column=12, value="=IFERROR(E14/D14,0)")
    ws.cell(row=14, column=13, value="=IFERROR(G14/E14,0)")
    ws.cell(row=14, column=16, value="All Channels")
    _style_data_row(ws, 14, n_ch_cols, is_total=True)

    for c in (2, 7, 10, 13, 14):
        ws.cell(row=14, column=c).number_format = INR_FMT
    for c in (3, 4, 5, 6, 15):
        ws.cell(row=14, column=c).number_format = INT_FMT
    for c in (8, 9):
        ws.cell(row=14, column=c).number_format = ROAS_FMT
    for c in (11, 12):
        ws.cell(row=14, column=c).number_format = PCT_FMT

    # Section 2: Weekly Rollup (Rows 17..31)
    wk_headers = [
        "Week_Label", "Week_Start_Date", "Spend_INR", "Impressions", "Clicks",
        "Orders", "New_Customers", "Revenue_INR", "ROAS", "CAC_INR",
        "CTR", "CVR", "AOV_INR",
    ]
    ws.cell(row=17, column=1, value="2. Weekly Omnichannel Performance Rollup (W01 - W12)").font = Font(
        name=FONT_FAMILY, size=11, bold=True, color=NAVY_DARK
    )
    _style_header_row(ws, 18, wk_headers, fill_color=SLATE_SUB)

    camp_wk_rng = f"Raw_Campaign_Data!$B$2:$B${camp_last}"
    camp_dt_rng = f"Raw_Campaign_Data!$C$2:$C${camp_last}"
    weeks = results.weekly_summary["week_label"].tolist()
    wk_start_row = 19
    for idx, w_lbl in enumerate(weeks):
        r = wk_start_row + idx
        ws.cell(row=r, column=1, value=w_lbl)
        ws.cell(row=r, column=2, value=f"={_xlookup_with_fallback(f'A{r}', camp_wk_rng, camp_dt_rng, '\"\"')}")
        ws.cell(row=r, column=3, value=f"=SUMIFS(Raw_Campaign_Data!$K$2:$K${camp_last},{camp_wk_rng},A{r})")
        ws.cell(row=r, column=4, value=f"=SUMIFS(Raw_Campaign_Data!$L$2:$L${camp_last},{camp_wk_rng},A{r})")
        ws.cell(row=r, column=5, value=f"=SUMIFS(Raw_Campaign_Data!$M$2:$M${camp_last},{camp_wk_rng},A{r})")
        ws.cell(row=r, column=6, value=f"=SUMIFS(Raw_Campaign_Data!$O$2:$O${camp_last},{camp_wk_rng},A{r})")
        ws.cell(row=r, column=7, value=f"=SUMIFS(Raw_Campaign_Data!$P$2:$P${camp_last},{camp_wk_rng},A{r})")
        ws.cell(row=r, column=8, value=f"=SUMIFS(Raw_Campaign_Data!$Q$2:$Q${camp_last},{camp_wk_rng},A{r})")
        ws.cell(row=r, column=9, value=f"=IFERROR(H{r}/C{r},0)")
        ws.cell(row=r, column=10, value=f"=IFERROR(C{r}/G{r},0)")
        ws.cell(row=r, column=11, value=f"=IFERROR(E{r}/D{r},0)")
        ws.cell(row=r, column=12, value=f"=IFERROR(F{r}/E{r},0)")
        ws.cell(row=r, column=13, value=f"=IFERROR(H{r}/F{r},0)")

        _style_data_row(ws, r, len(wk_headers))
        for c in (3, 8, 10, 13):
            ws.cell(row=r, column=c).number_format = INR_FMT
        for c in (4, 5, 6, 7):
            ws.cell(row=r, column=c).number_format = INT_FMT
        ws.cell(row=r, column=9).number_format = ROAS_FMT
        for c in (11, 12):
            ws.cell(row=r, column=c).number_format = PCT_FMT

    wk_end_row = wk_start_row + len(weeks) - 1
    wk_tot_row = wk_end_row + 1
    ws.cell(row=wk_tot_row, column=1, value="Total / Avg")
    ws.cell(row=wk_tot_row, column=2, value="12 Weeks")
    for c in (3, 4, 5, 6, 7, 8):
        ltr = get_column_letter(c)
        ws.cell(row=wk_tot_row, column=c, value=f"=SUM({ltr}{wk_start_row}:{ltr}{wk_end_row})")
    ws.cell(row=wk_tot_row, column=9, value=f"=IFERROR(H{wk_tot_row}/C{wk_tot_row},0)")
    ws.cell(row=wk_tot_row, column=10, value=f"=IFERROR(C{wk_tot_row}/G{wk_tot_row},0)")
    ws.cell(row=wk_tot_row, column=11, value=f"=IFERROR(E{wk_tot_row}/D{wk_tot_row},0)")
    ws.cell(row=wk_tot_row, column=12, value=f"=IFERROR(F{wk_tot_row}/E{wk_tot_row},0)")
    ws.cell(row=wk_tot_row, column=13, value=f"=IFERROR(H{wk_tot_row}/F{wk_tot_row},0)")
    _style_data_row(ws, wk_tot_row, len(wk_headers), is_total=True)

    for c in (3, 8, 10, 13):
        ws.cell(row=wk_tot_row, column=c).number_format = INR_FMT
    for c in (4, 5, 6, 7):
        ws.cell(row=wk_tot_row, column=c).number_format = INT_FMT
    ws.cell(row=wk_tot_row, column=9).number_format = ROAS_FMT
    for c in (11, 12):
        ws.cell(row=wk_tot_row, column=c).number_format = PCT_FMT

    # Native Charts on Executive_KPI_Summary
    # Chart 1: Channel Spend vs. Revenue BarChart
    bar_chart = BarChart()
    bar_chart.type = "col"
    bar_chart.grouping = "clustered"
    bar_chart.style = 10
    bar_chart.title = "Channel Spend vs. Revenue (12W INR)"
    bar_chart.y_axis.title = "Amount (INR)"
    bar_chart.x_axis.title = "Channel"
    cats_ch = Reference(ws, min_col=1, min_row=10, max_row=13)
    spend_ref = Reference(ws, min_col=2, min_row=9, max_row=13)
    rev_ref = Reference(ws, min_col=7, min_row=9, max_row=13)
    bar_chart.add_data(spend_ref, titles_from_data=True)
    bar_chart.add_data(rev_ref, titles_from_data=True)
    bar_chart.set_categories(cats_ch)
    bar_chart.width = 18
    bar_chart.height = 11
    ws.add_chart(bar_chart, "A34")

    # Chart 2: Weekly ROAS Trend LineChart
    roas_chart = LineChart()
    roas_chart.style = 10
    roas_chart.title = "Weekly Blended ROAS Trend (W01 - W12)"
    roas_chart.y_axis.title = "ROAS (x)"
    roas_chart.x_axis.title = "Week"
    cats_wk = Reference(ws, min_col=1, min_row=wk_start_row, max_row=wk_end_row)
    roas_ref = Reference(ws, min_col=9, min_row=18, max_row=wk_end_row)
    roas_chart.add_data(roas_ref, titles_from_data=True)
    roas_chart.set_categories(cats_wk)
    roas_chart.width = 18
    roas_chart.height = 11
    ws.add_chart(roas_chart, "I34")

    # Chart 3: Weekly Spend vs. Revenue Trend LineChart
    rev_line = LineChart()
    rev_line.style = 10
    rev_line.title = "Weekly Spend & Revenue Trajectory (INR)"
    rev_line.y_axis.title = "INR"
    rev_line.x_axis.title = "Week"
    wk_spend_ref = Reference(ws, min_col=3, min_row=18, max_row=wk_end_row)
    wk_rev_ref = Reference(ws, min_col=8, min_row=18, max_row=wk_end_row)
    rev_line.add_data(wk_spend_ref, titles_from_data=True)
    rev_line.add_data(wk_rev_ref, titles_from_data=True)
    rev_line.set_categories(cats_wk)
    rev_line.width = 24
    rev_line.height = 11
    ws.add_chart(rev_line, "A57")

    _auto_fit_columns(ws, min_width=12, max_width=28, header_row=9)


def build_workbook(
    results: AnalyticsResults,
    output_path: str | Path = "output/D2C_Omnichannel_Performance_Tracker.xlsx",
) -> Path:
    """Create and save the 5-tab formula-driven Excel workbook."""
    out_file = Path(output_path)
    out_file.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    # Rename default sheet as Tab 1 so tab order matches spec cleanly
    wb.active.title = "Executive_KPI_Summary"
    wb.create_sheet("Funnel_&_AdSet_Audit")
    wb.create_sheet("SKU_Inventory_&_Forecast")
    # Remove placeholder tabs temporarily so we build cleanly in order
    del wb["Funnel_&_AdSet_Audit"]
    del wb["SKU_Inventory_&_Forecast"]

    # Build source tabs first to know exact last row numbers, then reorder sheets
    camp_last = _write_raw_campaign_sheet(wb, results)
    sku_last = _write_raw_sku_sheet(wb, results)

    # Reorder: Executive, Funnel, SKU, Raw_Campaign, Raw_SKU
    sku_start, sku_end = _write_sku_inventory_tab(wb, results, camp_last, sku_last)
    audit_start, audit_end = _write_adset_audit_tab(wb, results, camp_last, sku_start, sku_end)
    _write_executive_summary_tab(wb, results, camp_last, audit_start, audit_end)

    desired_order = [
        "Executive_KPI_Summary",
        "Funnel_&_AdSet_Audit",
        "SKU_Inventory_&_Forecast",
        "Raw_Campaign_Data",
        "Raw_SKU_Data",
    ]
    wb._sheets = [wb[name] for name in desired_order]

    wb.save(out_file)
    return out_file


if __name__ == "__main__":
    from src.analytics_engine import run_analytics

    res = run_analytics()
    saved = build_workbook(res)
    print(f"Saved Excel workbook: {saved}")
