"""Core analytics engine for D2C Omnichannel Marketing & Inventory Intelligence.

Cleans raw CSV datasets, computes marketing funnel KPIs, executes the ad-set
optimization & budget reallocation engine, runs 4-week weighted moving average
(WMA) demand forecasting, and detects high-ROAS inventory bottlenecks.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd

ROAS_UNDERPERFORM_THRESHOLD = 2.0
ROAS_SCALE_THRESHOLD = 3.5
CAC_CHANNEL_MULTIPLIER = 1.30
CUT_FRACTION = 0.30
CRITICAL_DOI_DAYS = 7.0
WATCH_DOI_DAYS = 14.0
WMA_WEIGHTS = (0.10, 0.20, 0.30, 0.40)  # W09, W10, W11, W12


@dataclass
class AnalyticsResults:
    """Container holding cleaned source tables and computed analytics outputs."""

    raw_campaigns: pd.DataFrame
    raw_orders: pd.DataFrame
    raw_sku_enriched: pd.DataFrame
    channel_summary: pd.DataFrame
    weekly_summary: pd.DataFrame
    weekly_channel_summary: pd.DataFrame
    adset_audit: pd.DataFrame
    sku_forecast: pd.DataFrame
    executive_kpis: dict[str, float | int]


def _safe_div(numerator: pd.Series | float, denominator: pd.Series | float) -> pd.Series | float:
    """Divide safely, returning 0.0 wherever denominator is zero or NaN."""
    if isinstance(numerator, pd.Series) or isinstance(denominator, pd.Series):
        den = pd.Series(denominator).replace(0, np.nan)
        return (numerator / den).fillna(0.0)
    return 0.0 if (denominator == 0 or pd.isna(denominator)) else float(numerator) / float(denominator)


def _add_marketing_rates(df: pd.DataFrame) -> pd.DataFrame:
    """Compute ROAS, CAC, CTR, ATC_Rate, CVR, and AOV in-place on a copy."""
    out = df.copy()
    out["roas"] = _safe_div(out["revenue_inr"], out["spend_inr"])
    out["cac"] = _safe_div(out["spend_inr"], out["new_customers"])
    out["ctr"] = _safe_div(out["clicks"], out["impressions"])
    out["atc_rate"] = _safe_div(out["add_to_cart"], out["clicks"])
    out["cvr"] = _safe_div(out["orders"], out["clicks"])
    out["aov"] = _safe_div(out["revenue_inr"], out["orders"])
    return out


def _clean_inputs(
    campaigns: pd.DataFrame, orders: pd.DataFrame, sku_inv: pd.DataFrame
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Validate and standardize types across the three raw datasets."""
    camp = campaigns.drop_duplicates().copy()
    ord_df = orders.drop_duplicates(subset=["order_id"]).copy()
    sku = sku_inv.drop_duplicates(subset=["sku_id"]).copy()

    numeric_camp = [
        "week_num", "spend_inr", "impressions", "clicks",
        "add_to_cart", "orders", "new_customers", "revenue_inr",
    ]
    for col in numeric_camp:
        camp[col] = pd.to_numeric(camp[col], errors="coerce").fillna(0)

    ord_df["units"] = pd.to_numeric(ord_df["units"], errors="coerce").fillna(0).astype(int)
    ord_df["order_revenue_inr"] = pd.to_numeric(ord_df["order_revenue_inr"], errors="coerce").fillna(0.0)
    ord_df["is_new_customer"] = pd.to_numeric(ord_df["is_new_customer"], errors="coerce").fillna(0).astype(int)

    sku["warehouse_stock_units"] = pd.to_numeric(sku["warehouse_stock_units"], errors="coerce").fillna(0)
    sku["dark_store_stock_units"] = pd.to_numeric(sku["dark_store_stock_units"], errors="coerce").fillna(0)
    sku["total_stock_units"] = sku["warehouse_stock_units"] + sku["dark_store_stock_units"]
    return camp, ord_df, sku


def _compute_sku_inventory_forecast(
    sku_df: pd.DataFrame, orders_df: pd.DataFrame, camp_df: pd.DataFrame
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Compute SKU velocity, fill rate, DOI, stockout risk, and 4W WMA forecast."""
    week_cols = [f"W{w:02d}" for w in range(1, 13)]

    weekly_units = (
        orders_df.pivot_table(
            index="sku_id", columns="week_label", values="units", aggfunc="sum", fill_value=0
        )
        .reindex(columns=week_cols, fill_value=0)
        .reset_index()
    )

    orders_df = orders_df.copy()
    orders_df["fulfilled_units"] = np.where(
        orders_df["order_status"] == "Fulfilled", orders_df["units"], 0
    )
    sku_order_agg = (
        orders_df.groupby("sku_id", as_index=False)
        .agg(
            total_12w_units_ordered=("units", "sum"),
            total_12w_units_fulfilled=("fulfilled_units", "sum"),
            total_12w_sku_revenue=("order_revenue_inr", "sum"),
        )
    )

    paid_sku_agg = (
        camp_df.groupby("sku_id", as_index=False)
        .agg(
            linked_ad_spend_inr=("spend_inr", "sum"),
            linked_ad_revenue_inr=("revenue_inr", "sum"),
        )
    )

    merged = (
        sku_df.merge(weekly_units, on="sku_id", how="left")
        .merge(sku_order_agg, on="sku_id", how="left")
        .merge(paid_sku_agg, on="sku_id", how="left")
    )
    for col in week_cols + [
        "total_12w_units_ordered", "total_12w_units_fulfilled",
        "total_12w_sku_revenue", "linked_ad_spend_inr", "linked_ad_revenue_inr",
    ]:
        merged[col] = merged[col].fillna(0)

    # Raw_SKU_Data carries clean SKU master + W01..W12 unit demand + fulfillment totals
    raw_sku_enriched = merged[
        [
            "sku_id", "sku_name", "category", "mrp_inr", "selling_price_inr",
            "cogs_inr", "warehouse_stock_units", "dark_store_stock_units",
            "total_stock_units", "safety_stock_units", "lead_time_days",
            "open_po_units", "total_12w_units_ordered", "total_12w_units_fulfilled",
        ] + week_cols
    ].copy()

    # Forecasting & inventory risk calculations
    forecast = merged.copy()
    forecast["fill_rate_pct"] = _safe_div(
        forecast["total_12w_units_fulfilled"], forecast["total_12w_units_ordered"]
    )
    forecast["historical_daily_velocity"] = forecast["total_12w_units_ordered"] / 84.0

    # 4-week weighted moving average (W09*0.1 + W10*0.2 + W11*0.3 + W12*0.4)
    forecast["wma_4w_weekly_demand"] = (
        WMA_WEIGHTS[0] * forecast["W09"]
        + WMA_WEIGHTS[1] * forecast["W10"]
        + WMA_WEIGHTS[2] * forecast["W11"]
        + WMA_WEIGHTS[3] * forecast["W12"]
    )
    forecast["forecasted_daily_velocity"] = forecast["wma_4w_weekly_demand"] / 7.0
    forecast["doi_days"] = _safe_div(
        forecast["total_stock_units"], forecast["forecasted_daily_velocity"]
    )

    conditions = [
        forecast["doi_days"] < CRITICAL_DOI_DAYS,
        forecast["doi_days"] <= WATCH_DOI_DAYS,
    ]
    choices = ["Critical (<7d)", "Watch (7-14d)"]
    forecast["stockout_risk_status"] = np.select(conditions, choices, default="Healthy (>14d)")

    forecast["reorder_point_units"] = (
        forecast["forecasted_daily_velocity"] * forecast["lead_time_days"]
        + forecast["safety_stock_units"]
    )
    forecast["next_4w_demand_forecast"] = forecast["wma_4w_weekly_demand"] * 4.0
    forecast["recommended_reorder_qty"] = np.maximum(
        0.0,
        (forecast["next_4w_demand_forecast"] + forecast["safety_stock_units"])
        - (forecast["total_stock_units"] + forecast["open_po_units"]),
    )

    return raw_sku_enriched, forecast


def _compute_adset_audit(
    camp_df: pd.DataFrame, sku_forecast: pd.DataFrame
) -> pd.DataFrame:
    """Aggregate ad sets, score optimization actions, and flag SKU bottlenecks."""
    num_weeks = max(1, camp_df["week_num"].nunique())

    adset = (
        camp_df.groupby(
            ["ad_set_id", "ad_set_name", "channel", "platform_subchannel", "campaign_name", "sku_id"],
            as_index=False,
        )
        .agg(
            spend_inr=("spend_inr", "sum"),
            impressions=("impressions", "sum"),
            clicks=("clicks", "sum"),
            add_to_cart=("add_to_cart", "sum"),
            orders=("orders", "sum"),
            new_customers=("new_customers", "sum"),
            revenue_inr=("revenue_inr", "sum"),
        )
    )
    adset["avg_weekly_spend_inr"] = adset["spend_inr"] / float(num_weeks)
    adset = _add_marketing_rates(adset)

    # Channel average CAC benchmark (channel spend / channel new customers)
    ch_agg = (
        camp_df.groupby("channel", as_index=False)
        .agg(ch_spend=("spend_inr", "sum"), ch_new_cust=("new_customers", "sum"))
    )
    ch_agg["channel_avg_cac"] = _safe_div(ch_agg["ch_spend"], ch_agg["ch_new_cust"])
    adset = adset.merge(ch_agg[["channel", "channel_avg_cac"]], on="channel", how="left")
    adset["cac_vs_channel_avg"] = _safe_div(adset["cac"], adset["channel_avg_cac"])

    # Optimization classification
    under_mask = (adset["roas"] < ROAS_UNDERPERFORM_THRESHOLD) | (
        adset["cac"] > CAC_CHANNEL_MULTIPLIER * adset["channel_avg_cac"]
    )
    scale_mask = (~under_mask) & (adset["roas"] > ROAS_SCALE_THRESHOLD)
    adset["optimization_action"] = np.select(
        [under_mask, scale_mask],
        ["Underperforming - Cut/Optimize", "Scale - Reallocate Budget"],
        default="Maintain / Optimize",
    )

    # Merge SKU inventory status
    sku_cols = sku_forecast[
        ["sku_id", "sku_name", "doi_days", "stockout_risk_status", "fill_rate_pct"]
    ].rename(columns={"doi_days": "sku_doi_days", "stockout_risk_status": "sku_stock_status"})
    adset = adset.merge(sku_cols, on="sku_id", how="left")

    # High-ROAS + low-stock SKU bottleneck detection
    bottleneck_mask = (adset["roas"] > ROAS_SCALE_THRESHOLD) & (adset["sku_doi_days"] <= WATCH_DOI_DAYS)
    watch_mask = (~bottleneck_mask) & (adset["sku_doi_days"] <= WATCH_DOI_DAYS)
    adset["bottleneck_alert"] = np.select(
        [bottleneck_mask, watch_mask],
        ["Inventory Bottleneck Alert", "Low Stock Watch"],
        default="OK",
    )

    # Zero-sum weekly budget reallocation: cut 30% from underperformers and
    # redistribute proportionally to unconstrained Scale ad sets.
    cut_pool = np.where(
        adset["optimization_action"] == "Underperforming - Cut/Optimize",
        -CUT_FRACTION * adset["avg_weekly_spend_inr"],
        0.0,
    )
    total_savings_pool = float(np.abs(cut_pool.sum()))

    scale_weight = np.where(
        (adset["optimization_action"] == "Scale - Reallocate Budget")
        & (adset["bottleneck_alert"] == "OK"),
        adset["avg_weekly_spend_inr"] * adset["roas"],
        0.0,
    )
    total_scale_weight = float(scale_weight.sum())

    if total_scale_weight > 0:
        reallocation = np.where(
            scale_weight > 0,
            (scale_weight / total_scale_weight) * total_savings_pool,
            0.0,
        )
    else:
        reallocation = np.zeros(len(adset))

    adset["recommended_weekly_shift_inr"] = np.where(
        cut_pool < 0, cut_pool, reallocation
    )
    adset["new_weekly_budget_inr"] = (
        adset["avg_weekly_spend_inr"] + adset["recommended_weekly_shift_inr"]
    )

    adset = adset.sort_values(["channel", "roas"], ascending=[True, False]).reset_index(drop=True)
    return adset


def run_analytics(data_dir: str | Path = "data/raw") -> AnalyticsResults:
    """Run the full marketing & inventory analytics pipeline."""
    in_dir = Path(data_dir)
    raw_camp = pd.read_csv(in_dir / "ad_campaigns.csv")
    raw_ord = pd.read_csv(in_dir / "orders.csv")
    raw_sku = pd.read_csv(in_dir / "sku_inventory.csv")

    camp_df, ord_df, sku_df = _clean_inputs(raw_camp, raw_ord, raw_sku)

    raw_sku_enriched, sku_forecast = _compute_sku_inventory_forecast(sku_df, ord_df, camp_df)
    adset_audit = _compute_adset_audit(camp_df, sku_forecast)

    # Channel summary
    ch_shift = (
        adset_audit.groupby("channel", as_index=False)["recommended_weekly_shift_inr"].sum()
    )
    ch_bottlenecks = (
        adset_audit.assign(is_bn=(adset_audit["bottleneck_alert"] == "Inventory Bottleneck Alert").astype(int))
        .groupby("channel", as_index=False)["is_bn"]
        .sum()
        .rename(columns={"is_bn": "bottleneck_count"})
    )
    channel_summary = (
        camp_df.groupby("channel", as_index=False)
        .agg(
            spend_inr=("spend_inr", "sum"),
            impressions=("impressions", "sum"),
            clicks=("clicks", "sum"),
            add_to_cart=("add_to_cart", "sum"),
            orders=("orders", "sum"),
            new_customers=("new_customers", "sum"),
            revenue_inr=("revenue_inr", "sum"),
        )
    )
    channel_summary = _add_marketing_rates(channel_summary)
    channel_summary = (
        channel_summary.merge(ch_shift, on="channel", how="left")
        .merge(ch_bottlenecks, on="channel", how="left")
        .sort_values("revenue_inr", ascending=False)
        .reset_index(drop=True)
    )

    # Weekly summary (overall + per channel)
    weekly_summary = (
        camp_df.groupby(["week_num", "week_label", "week_start_date"], as_index=False)
        .agg(
            spend_inr=("spend_inr", "sum"),
            impressions=("impressions", "sum"),
            clicks=("clicks", "sum"),
            add_to_cart=("add_to_cart", "sum"),
            orders=("orders", "sum"),
            new_customers=("new_customers", "sum"),
            revenue_inr=("revenue_inr", "sum"),
        )
        .sort_values("week_num")
        .reset_index(drop=True)
    )
    weekly_summary = _add_marketing_rates(weekly_summary)

    weekly_channel_summary = (
        camp_df.groupby(["week_num", "week_label", "channel"], as_index=False)
        .agg(
            spend_inr=("spend_inr", "sum"),
            impressions=("impressions", "sum"),
            clicks=("clicks", "sum"),
            add_to_cart=("add_to_cart", "sum"),
            orders=("orders", "sum"),
            new_customers=("new_customers", "sum"),
            revenue_inr=("revenue_inr", "sum"),
        )
        .sort_values(["week_num", "channel"])
        .reset_index(drop=True)
    )
    weekly_channel_summary = _add_marketing_rates(weekly_channel_summary)

    tot_spend = float(camp_df["spend_inr"].sum())
    tot_rev = float(camp_df["revenue_inr"].sum())
    tot_orders = int(camp_df["orders"].sum())
    tot_new_cust = int(camp_df["new_customers"].sum())
    tot_clicks = int(camp_df["clicks"].sum())
    tot_impr = int(camp_df["impressions"].sum())

    executive_kpis: dict[str, float | int] = {
        "total_spend_inr": tot_spend,
        "total_revenue_inr": tot_rev,
        "blended_roas": _safe_div(tot_rev, tot_spend),
        "blended_cac_inr": _safe_div(tot_spend, tot_new_cust),
        "overall_ctr": _safe_div(tot_clicks, tot_impr),
        "overall_cvr": _safe_div(tot_orders, tot_clicks),
        "blended_aov_inr": _safe_div(tot_rev, tot_orders),
        "total_orders": tot_orders,
        "total_new_customers": tot_new_cust,
        "underperforming_adsets": int((adset_audit["optimization_action"] == "Underperforming - Cut/Optimize").sum()),
        "scale_adsets": int((adset_audit["optimization_action"] == "Scale - Reallocate Budget").sum()),
        "bottleneck_alerts": int((adset_audit["bottleneck_alert"] == "Inventory Bottleneck Alert").sum()),
        "critical_skus": int((sku_forecast["stockout_risk_status"] == "Critical (<7d)").sum()),
        "watch_skus": int((sku_forecast["stockout_risk_status"] == "Watch (7-14d)").sum()),
        "weekly_reallocation_pool_inr": float(
            adset_audit.loc[adset_audit["recommended_weekly_shift_inr"] > 0, "recommended_weekly_shift_inr"].sum()
        ),
    }

    return AnalyticsResults(
        raw_campaigns=camp_df,
        raw_orders=ord_df,
        raw_sku_enriched=raw_sku_enriched,
        channel_summary=channel_summary,
        weekly_summary=weekly_summary,
        weekly_channel_summary=weekly_channel_summary,
        adset_audit=adset_audit,
        sku_forecast=sku_forecast,
        executive_kpis=executive_kpis,
    )


if __name__ == "__main__":
    res = run_analytics()
    print("Executive KPIs:", res.executive_kpis)
    print("\nAd-Set Optimization Breakdown:")
    print(res.adset_audit["optimization_action"].value_counts())
    print("\nBottleneck Alerts:")
    print(res.adset_audit["bottleneck_alert"].value_counts())
    print("\nSKU Stockout Risk:")
    print(res.sku_forecast["stockout_risk_status"].value_counts())
