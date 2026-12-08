"""Generate realistic 12-week Indian D2C marketing, order, and SKU inventory CSVs.

Outputs three relational CSV files in ``data/raw/``:
- ``sku_inventory.csv``: 25 SKUs across 4 personal care & wellness categories.
- ``ad_campaigns.csv``: 12 weeks x 20 ad sets across Meta Ads, Google Ads,
  Marketplaces (Amazon/Flipkart), and Quick Commerce (Blinkit/Zepto).
- ``orders.csv``: Order-level transactions reconciled with paid ad sets and
  organic/repeat demand across all 25 SKUs.
"""

from __future__ import annotations

from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

SEED = 42
NUM_WEEKS = 12
START_DATE = date(2026, 9, 14)  # Monday of W01


def _build_sku_catalog() -> pd.DataFrame:
    """Return the 25-SKU master catalog with calibrated stock and cost parameters."""
    # Target DOI profiles:
    # Critical (<7d): SKU-001, SKU-012, SKU-015, SKU-017, SKU-024
    # Watch (7-14d):  SKU-005, SKU-007, SKU-014, SKU-016, SKU-020, SKU-022
    # Healthy (>14d): remaining 14 SKUs (incl. hero scale SKUs 002, 003, 006, 010)
    sku_specs = [
        ("SKU-001", "GlowC 15% Vitamin C Serum 30ml", "Serums & Actives", 799, 699, 210, 210, 55, 350, 14, 900, 14, "critical"),
        ("SKU-002", "VedaGlow Saffron Kumkumadi Oil 30ml", "Serums & Actives", 1199, 999, 290, 1650, 320, 320, 14, 500, 16, "healthy"),
        ("SKU-003", "ClearSkin 10% Niacinamide Serum 30ml", "Serums & Actives", 699, 599, 175, 2250, 520, 420, 12, 800, 20, "healthy"),
        ("SKU-004", "RetiNight 0.5% Bakuchiol Serum 30ml", "Serums & Actives", 899, 799, 240, 580, 90, 140, 14, 0, 10, "healthy"),
        ("SKU-005", "HydraPlump Hyaluronic Booster 30ml", "Serums & Actives", 749, 649, 195, 85, 20, 100, 12, 250, 42, "watch"),
        ("SKU-006", "Ceramide Barrier Repair Cream 50g", "Sunscreen & Moisturizers", 649, 579, 170, 2400, 560, 450, 10, 700, 22, "healthy"),
        ("SKU-007", "UltraMatte Invisible SPF 50 Gel 50g", "Sunscreen & Moisturizers", 599, 529, 155, 820, 210, 380, 14, 950, 18, "watch"),
        ("SKU-008", "AquaDew Gel Moisturizer 50g", "Sunscreen & Moisturizers", 549, 489, 145, 920, 200, 200, 10, 0, 15, "healthy"),
        ("SKU-009", "Detan Mineral SPF 50 Lotion 100ml", "Sunscreen & Moisturizers", 699, 619, 185, 960, 220, 220, 12, 300, 16, "healthy"),
        ("SKU-010", "Neem & Salicylic Gentle Face Wash 100ml", "Sunscreen & Moisturizers", 399, 349, 105, 3100, 880, 550, 10, 1200, 28, "healthy"),
        ("SKU-011", "Shea & Kokum Deep Body Lotion 250ml", "Sunscreen & Moisturizers", 499, 449, 140, 540, 110, 130, 10, 0, 14, "healthy"),
        ("SKU-012", "Rosehip Peptide Lip Balm 10g", "Sunscreen & Moisturizers", 349, 299, 85, 290, 95, 340, 10, 1100, 18, "critical"),
        ("SKU-013", "Redensyl & Rosemary Hair Growth Tonic 50ml", "Haircare & Scalp", 849, 749, 225, 520, 100, 140, 14, 200, 12, "healthy"),
        ("SKU-014", "Argan & Keratin Frizz Control Serum 100ml", "Haircare & Scalp", 599, 549, 165, 340, 80, 210, 12, 450, 14, "watch"),
        ("SKU-015", "Bhringraj Cold-Pressed Hair Oil 200ml", "Haircare & Scalp", 649, 579, 175, 230, 65, 310, 14, 850, 16, "critical"),
        ("SKU-016", "Onion & Biotin Anti-Hairfall Shampoo 250ml", "Haircare & Scalp", 499, 449, 135, 430, 120, 240, 10, 550, 18, "watch"),
        ("SKU-017", "Peptide Scalp Exfoliating Scrub 150g", "Haircare & Scalp", 699, 629, 190, 42, 12, 110, 14, 350, 58, "critical"),
        ("SKU-018", "Amla & Shikakai Conditioning Mask 200g", "Haircare & Scalp", 549, 499, 150, 460, 90, 130, 12, 0, 22, "healthy"),
        ("SKU-019", "Marine Collagen Glow Sachets (30s)", "Daily Wellness", 1499, 1299, 440, 480, 80, 130, 18, 200, 8, "healthy"),
        ("SKU-020", "Ashwagandha KSM-66 Calm Capsules (60s)", "Daily Wellness", 799, 699, 215, 76, 18, 100, 14, 300, 40, "watch"),
        ("SKU-021", "Biotin & Zinc Hair Gummies (30s)", "Daily Wellness", 699, 599, 180, 620, 120, 140, 14, 0, 10, "healthy"),
        ("SKU-022", "Apple Cider Vinegar Effervescent Tabs (20s)", "Daily Wellness", 499, 429, 125, 280, 60, 180, 12, 450, 16, "watch"),
        ("SKU-023", "Nimbu Fizz Hydration Electrolytes (15s)", "Daily Wellness", 399, 349, 100, 640, 170, 140, 10, 0, 12, "healthy"),
        ("SKU-024", "Complete AM-PM Skincare Travel Kit", "Serums & Actives", 999, 899, 280, 92, 28, 190, 14, 500, 14, "critical"),
        ("SKU-025", "Turmeric & Kojic Brightening Soap Bar 100g", "Sunscreen & Moisturizers", 299, 249, 70, 840, 220, 190, 10, 300, 32, "healthy"),
    ]
    cols = [
        "sku_id", "sku_name", "category", "mrp_inr", "selling_price_inr",
        "cogs_inr", "warehouse_stock_units", "dark_store_stock_units",
        "safety_stock_units", "lead_time_days", "open_po_units",
        "_organic_weekly_base", "_stock_profile",
    ]
    df = pd.DataFrame(sku_specs, columns=cols)
    df["total_stock_units"] = df["warehouse_stock_units"] + df["dark_store_stock_units"]
    return df


def _build_ad_set_blueprints() -> list[dict]:
    """Return blueprints for 20 ad sets across 4 channels.

    Calibrated so every channel contains Scale (>3.5 ROAS), Maintain (2.0-3.5),
    and Underperforming (<2.0 ROAS or CAC > 1.3x channel avg) cohorts.
    """
    return [
        # Meta Ads (avg CAC ~500; Scale ROAS 3.9-4.5; Maintain ~2.7; Under <1.8)
        {"channel": "Meta Ads", "subchannel": "Instagram Reels", "campaign_id": "CMP-M01",
         "campaign_name": "Meta_Prospecting_Serums", "ad_set_id": "META-AS01",
         "ad_set_name": "UGC_Reels_VitC_Serum", "sku_id": "SKU-001",
         "weekly_spend": 115000, "cpm": 185, "ctr": 0.024, "atc_rate": 0.18, "cvr": 0.036, "new_cust_share": 0.72},
        {"channel": "Meta Ads", "subchannel": "Advantage+ Shopping", "campaign_id": "CMP-M02",
         "campaign_name": "Meta_ASC_BarrierCare", "ad_set_id": "META-AS02",
         "ad_set_name": "AdvantagePlus_DPA_Ceramide", "sku_id": "SKU-006",
         "weekly_spend": 135000, "cpm": 175, "ctr": 0.023, "atc_rate": 0.17, "cvr": 0.038, "new_cust_share": 0.66},
        {"channel": "Meta Ads", "subchannel": "Facebook Broad", "campaign_id": "CMP-M03",
         "campaign_name": "Meta_Broad_HairGrowth", "ad_set_id": "META-AS03",
         "ad_set_name": "Broad_Static_HairTonic", "sku_id": "SKU-013",
         "weekly_spend": 95000, "cpm": 215, "ctr": 0.011, "atc_rate": 0.09, "cvr": 0.021, "new_cust_share": 0.78},
        {"channel": "Meta Ads", "subchannel": "Instagram Carousel", "campaign_id": "CMP-M04",
         "campaign_name": "Meta_Retargeting_Moisturizer", "ad_set_id": "META-AS04",
         "ad_set_name": "Carousel_RTG_AquaDew", "sku_id": "SKU-008",
         "weekly_spend": 70000, "cpm": 195, "ctr": 0.019, "atc_rate": 0.15, "cvr": 0.033, "new_cust_share": 0.56},
        {"channel": "Meta Ads", "subchannel": "Creator Whitelisting", "campaign_id": "CMP-M05",
         "campaign_name": "Meta_Collagen_Launch", "ad_set_id": "META-AS05",
         "ad_set_name": "Creator_Collagen_Broad", "sku_id": "SKU-019",
         "weekly_spend": 88000, "cpm": 230, "ctr": 0.012, "atc_rate": 0.08, "cvr": 0.016, "new_cust_share": 0.80},

        # Google Ads (Brand Search ~5.5x, PMax ~4.1x, Shopping ~2.8x, NonBrand/YT ~1.5-1.7x)
        {"channel": "Google Ads", "subchannel": "Brand Search", "campaign_id": "CMP-G01",
         "campaign_name": "Google_Brand_Exact", "ad_set_id": "GOOG-AS01",
         "ad_set_name": "Brand_Exact_Kumkumadi", "sku_id": "SKU-002",
         "weekly_spend": 85000, "cpm": 520, "ctr": 0.055, "atc_rate": 0.22, "cvr": 0.036, "new_cust_share": 0.55},
        {"channel": "Google Ads", "subchannel": "Performance Max", "campaign_id": "CMP-G02",
         "campaign_name": "Google_PMax_Sunscreen", "ad_set_id": "GOOG-AS02",
         "ad_set_name": "PMax_Hero_SPF50_Gel", "sku_id": "SKU-007",
         "weekly_spend": 120000, "cpm": 230, "ctr": 0.031, "atc_rate": 0.19, "cvr": 0.044, "new_cust_share": 0.68},
        {"channel": "Google Ads", "subchannel": "Non-Brand Search", "campaign_id": "CMP-G03",
         "campaign_name": "Google_Generic_Skincare", "ad_set_id": "GOOG-AS03",
         "ad_set_name": "NonBrand_AntiAging_Keywords", "sku_id": "SKU-004",
         "weekly_spend": 92000, "cpm": 360, "ctr": 0.024, "atc_rate": 0.11, "cvr": 0.022, "new_cust_share": 0.82},
        {"channel": "Google Ads", "subchannel": "Standard Shopping", "campaign_id": "CMP-G04",
         "campaign_name": "Google_Shopping_Haircare", "ad_set_id": "GOOG-AS04",
         "ad_set_name": "Shopping_Argan_Serum", "sku_id": "SKU-014",
         "weekly_spend": 68000, "cpm": 215, "ctr": 0.025, "atc_rate": 0.14, "cvr": 0.027, "new_cust_share": 0.66},
        {"channel": "Google Ads", "subchannel": "YouTube Action", "campaign_id": "CMP-G05",
         "campaign_name": "Google_YT_Wellness", "ad_set_id": "GOOG-AS05",
         "ad_set_name": "YT_Shorts_BiotinGummies", "sku_id": "SKU-021",
         "weekly_spend": 78000, "cpm": 155, "ctr": 0.011, "atc_rate": 0.09, "cvr": 0.022, "new_cust_share": 0.84},

        # Marketplaces (Amazon / Flipkart)
        {"channel": "Marketplaces", "subchannel": "Amazon Sponsored Products", "campaign_id": "CMP-A01",
         "campaign_name": "AMZ_SP_Niacinamide_Exact", "ad_set_id": "MKTP-AS01",
         "ad_set_name": "AMZ_SP_Niacinamide_Top", "sku_id": "SKU-003",
         "weekly_spend": 105000, "cpm": 240, "ctr": 0.031, "atc_rate": 0.24, "cvr": 0.045, "new_cust_share": 0.64},
        {"channel": "Marketplaces", "subchannel": "Flipkart PLA", "campaign_id": "CMP-F01",
         "campaign_name": "FK_PLA_Sunscreen", "ad_set_id": "MKTP-AS02",
         "ad_set_name": "FK_PLA_MineralSPF", "sku_id": "SKU-009",
         "weekly_spend": 74000, "cpm": 200, "ctr": 0.022, "atc_rate": 0.17, "cvr": 0.030, "new_cust_share": 0.64},
        {"channel": "Marketplaces", "subchannel": "Amazon Sponsored Brands", "campaign_id": "CMP-A02",
         "campaign_name": "AMZ_SB_HairOil_Hero", "ad_set_id": "MKTP-AS03",
         "ad_set_name": "AMZ_SB_Bhringraj_Oil", "sku_id": "SKU-015",
         "weekly_spend": 82000, "cpm": 225, "ctr": 0.029, "atc_rate": 0.22, "cvr": 0.044, "new_cust_share": 0.62},
        {"channel": "Marketplaces", "subchannel": "Flipkart Display", "campaign_id": "CMP-F02",
         "campaign_name": "FK_Display_BodyCare", "ad_set_id": "MKTP-AS04",
         "ad_set_name": "FK_Banner_SheaLotion", "sku_id": "SKU-011",
         "weekly_spend": 64000, "cpm": 170, "ctr": 0.013, "atc_rate": 0.10, "cvr": 0.024, "new_cust_share": 0.78},
        {"channel": "Marketplaces", "subchannel": "Amazon Competitor", "campaign_id": "CMP-A03",
         "campaign_name": "AMZ_PAT_Wellness", "ad_set_id": "MKTP-AS05",
         "ad_set_name": "AMZ_Conquest_ACV_Tabs", "sku_id": "SKU-022",
         "weekly_spend": 58000, "cpm": 215, "ctr": 0.021, "atc_rate": 0.15, "cvr": 0.034, "new_cust_share": 0.68},

        # Quick Commerce (Blinkit / Zepto)
        {"channel": "Quick Commerce", "subchannel": "Blinkit Search", "campaign_id": "CMP-Q01",
         "campaign_name": "Blinkit_TopSlot_Cleansers", "ad_set_id": "QCOM-AS01",
         "ad_set_name": "Blinkit_Search_NeemFaceWash", "sku_id": "SKU-010",
         "weekly_spend": 90000, "cpm": 260, "ctr": 0.036, "atc_rate": 0.28, "cvr": 0.058, "new_cust_share": 0.62},
        {"channel": "Quick Commerce", "subchannel": "Zepto Brand Booster", "campaign_id": "CMP-Q02",
         "campaign_name": "Zepto_Boost_LipCare", "ad_set_id": "QCOM-AS02",
         "ad_set_name": "Zepto_InApp_LipBalm", "sku_id": "SKU-012",
         "weekly_spend": 65000, "cpm": 230, "ctr": 0.036, "atc_rate": 0.28, "cvr": 0.062, "new_cust_share": 0.63},
        {"channel": "Quick Commerce", "subchannel": "Blinkit Category Banner", "campaign_id": "CMP-Q03",
         "campaign_name": "Blinkit_Banner_Haircare", "ad_set_id": "QCOM-AS03",
         "ad_set_name": "Blinkit_Banner_OnionShampoo", "sku_id": "SKU-016",
         "weekly_spend": 72000, "cpm": 220, "ctr": 0.026, "atc_rate": 0.19, "cvr": 0.035, "new_cust_share": 0.65},
        {"channel": "Quick Commerce", "subchannel": "Zepto Evening Impulse", "campaign_id": "CMP-Q04",
         "campaign_name": "Zepto_Impulse_Hydration", "ad_set_id": "QCOM-AS04",
         "ad_set_name": "Zepto_Slot_Electrolytes", "sku_id": "SKU-023",
         "weekly_spend": 56000, "cpm": 245, "ctr": 0.017, "atc_rate": 0.13, "cvr": 0.030, "new_cust_share": 0.76},
        {"channel": "Quick Commerce", "subchannel": "Blinkit Cart Builder", "campaign_id": "CMP-Q05",
         "campaign_name": "Blinkit_Cart_TravelKit", "ad_set_id": "QCOM-AS05",
         "ad_set_name": "Blinkit_Cart_AMPM_Kit", "sku_id": "SKU-024",
         "weekly_spend": 62000, "cpm": 265, "ctr": 0.023, "atc_rate": 0.18, "cvr": 0.025, "new_cust_share": 0.60},
    ]


def generate_all_data(output_dir: str | Path = "data/raw") -> dict[str, Path]:
    """Generate and save realistic raw CSV files to ``output_dir``.

    Returns a dictionary mapping dataset keys to generated CSV paths.
    """
    rng = np.random.default_rng(SEED)
    out_path = Path(output_dir)
    out_path.mkdir(parents=True, exist_ok=True)

    sku_df = _build_sku_catalog()
    sku_lookup = sku_df.set_index("sku_id").to_dict("index")
    ad_blueprints = _build_ad_set_blueprints()

    # Festive seasonality + steady post-festive growth across W01..W12
    week_multipliers = [
        0.86, 0.89, 0.93, 0.96,
        1.04, 1.18, 1.24, 1.15,
        1.00, 1.05, 1.10, 1.14,
    ]

    campaign_rows: list[dict] = []
    order_rows: list[dict] = []
    order_counter = 100001
    cust_pool_size = 14000

    for week_idx in range(NUM_WEEKS):
        week_num = week_idx + 1
        week_label = f"W{week_num:02d}"
        wk_start = START_DATE + timedelta(days=7 * week_idx)
        w_mult = week_multipliers[week_idx]

        # 1) Paid ad-set rows + reconciled paid orders
        for bp in ad_blueprints:
            sku_info = sku_lookup[bp["sku_id"]]
            unit_price = float(sku_info["selling_price_inr"])

            spend_noise = rng.normal(1.0, 0.04)
            spend = round(bp["weekly_spend"] * w_mult * spend_noise, 2)

            cpm_eff = bp["cpm"] * rng.normal(1.0, 0.04) * (1.0 + 0.006 * week_idx)
            impressions = max(1000, int((spend / cpm_eff) * 1000))

            ctr_eff = np.clip(bp["ctr"] * rng.normal(1.0, 0.05), 0.004, 0.12)
            clicks = max(20, int(round(impressions * ctr_eff)))

            atc_eff = np.clip(bp["atc_rate"] * rng.normal(1.0, 0.05), 0.04, 0.42)
            add_to_cart = max(5, int(round(clicks * atc_eff)))

            cvr_eff = np.clip(bp["cvr"] * rng.normal(1.0, 0.05), 0.005, 0.10)
            num_orders = max(2, int(round(clicks * cvr_eff)))

            new_cust_prob = float(np.clip(bp["new_cust_share"] + rng.normal(0, 0.02), 0.30, 0.90))
            is_new_flags = rng.random(num_orders) < new_cust_prob
            new_customers = int(is_new_flags.sum())

            stock_prof = sku_info["_stock_profile"]
            cancel_prob = 0.095 if stock_prof == "critical" else (0.045 if stock_prof == "watch" else 0.015)

            adset_revenue = 0.0
            for idx_ord in range(num_orders):
                if bp["channel"] in ("Meta Ads", "Google Ads"):
                    units = int(rng.choice([1, 2, 3], p=[0.68, 0.26, 0.06]))
                elif bp["channel"] == "Marketplaces":
                    units = int(rng.choice([1, 2], p=[0.74, 0.26]))
                else:
                    units = int(rng.choice([1, 2, 3], p=[0.66, 0.28, 0.06]))

                disc_pct = float(rng.choice([0.0, 0.05, 0.08], p=[0.50, 0.30, 0.20]))
                gross = unit_price * units
                discount = round(gross * disc_pct, 2)
                addon = float(rng.choice([0.0, 129.0, 199.0], p=[0.78, 0.15, 0.07]))
                order_rev = round(gross - discount + addon, 2)
                adset_revenue += order_rev

                ord_date = wk_start + timedelta(days=int(rng.integers(0, 7)))
                is_new = bool(is_new_flags[idx_ord])
                cust_id = f"CUST-{rng.integers(1, cust_pool_size):05d}"
                status = "Cancelled" if rng.random() < cancel_prob else "Fulfilled"

                order_rows.append({
                    "order_id": f"ORD-{order_counter}",
                    "order_date": ord_date.isoformat(),
                    "week_num": week_num,
                    "week_label": week_label,
                    "channel": bp["channel"],
                    "ad_set_id": bp["ad_set_id"],
                    "sku_id": bp["sku_id"],
                    "customer_id": cust_id,
                    "is_new_customer": int(is_new),
                    "units": units,
                    "unit_price_inr": unit_price,
                    "discount_inr": discount,
                    "order_revenue_inr": order_rev,
                    "order_status": status,
                })
                order_counter += 1

            campaign_rows.append({
                "week_num": week_num,
                "week_label": week_label,
                "week_start_date": wk_start.isoformat(),
                "channel": bp["channel"],
                "platform_subchannel": bp["subchannel"],
                "campaign_id": bp["campaign_id"],
                "campaign_name": bp["campaign_name"],
                "ad_set_id": bp["ad_set_id"],
                "ad_set_name": bp["ad_set_name"],
                "sku_id": bp["sku_id"],
                "spend_inr": round(spend, 2),
                "impressions": impressions,
                "clicks": clicks,
                "add_to_cart": add_to_cart,
                "orders": num_orders,
                "new_customers": new_customers,
                "revenue_inr": round(adset_revenue, 2),
            })

        # 2) Organic / Direct Repeat Orders across all 25 SKUs
        for _, srow in sku_df.iterrows():
            org_orders = max(3, int(round(srow["_organic_weekly_base"] * w_mult * rng.normal(1.0, 0.10))))
            stock_prof = srow["_stock_profile"]
            cancel_prob = 0.085 if stock_prof == "critical" else (0.04 if stock_prof == "watch" else 0.012)
            unit_price = float(srow["selling_price_inr"])

            for _ in range(org_orders):
                units = int(rng.choice([1, 2], p=[0.78, 0.22]))
                disc_pct = float(rng.choice([0.0, 0.05], p=[0.75, 0.25]))
                gross = unit_price * units
                discount = round(gross * disc_pct, 2)
                order_rev = round(gross - discount, 2)
                ord_date = wk_start + timedelta(days=int(rng.integers(0, 7)))
                status = "Cancelled" if rng.random() < cancel_prob else "Fulfilled"

                order_rows.append({
                    "order_id": f"ORD-{order_counter}",
                    "order_date": ord_date.isoformat(),
                    "week_num": week_num,
                    "week_label": week_label,
                    "channel": "Organic/Direct",
                    "ad_set_id": "ORGANIC",
                    "sku_id": srow["sku_id"],
                    "customer_id": f"CUST-{rng.integers(1, cust_pool_size):05d}",
                    "is_new_customer": int(rng.random() < 0.22),
                    "units": units,
                    "unit_price_inr": unit_price,
                    "discount_inr": discount,
                    "order_revenue_inr": order_rev,
                    "order_status": status,
                })
                order_counter += 1

    sku_export = sku_df.drop(columns=["_organic_weekly_base", "_stock_profile"])
    campaigns_df = pd.DataFrame(campaign_rows)
    orders_df = pd.DataFrame(order_rows)

    sku_path = out_path / "sku_inventory.csv"
    camp_path = out_path / "ad_campaigns.csv"
    orders_path = out_path / "orders.csv"

    sku_export.to_csv(sku_path, index=False)
    campaigns_df.to_csv(camp_path, index=False)
    orders_df.to_csv(orders_path, index=False)

    return {
        "sku_inventory": sku_path,
        "ad_campaigns": camp_path,
        "orders": orders_path,
    }


if __name__ == "__main__":
    paths = generate_all_data()
    for name, path in paths.items():
        print(f"Generated {name}: {path}")
