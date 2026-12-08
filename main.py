"""Single end-to-end entry point for the D2C Omnichannel Growth Dashboard pipeline.

Executes:
1. Synthetic 12-week Indian D2C data generation (`data/raw/*.csv`).
2. Marketing KPI aggregation, ad-set optimization, budget reallocation, and
   4-week weighted moving average (WMA) SKU demand forecasting.
3. Automated formula-driven Excel workbook creation (`output/D2C_Omnichannel_Performance_Tracker.xlsx`).
4. Interactive Plotly HTML executive dashboard creation (`output/D2C_Growth_Dashboard.html`).
"""

from __future__ import annotations

from pathlib import Path

from src.analytics_engine import run_analytics
from src.build_excel_workbook import build_workbook
from src.build_plotly_dashboard import build_dashboard
from src.generate_data import generate_all_data


def run_pipeline(
    raw_dir: str | Path = "data/raw",
    output_dir: str | Path = "output",
) -> None:
    """Run the complete data generation, analytics, Excel, and Plotly pipeline."""
    out_path = Path(output_dir)
    out_path.mkdir(parents=True, exist_ok=True)

    print("[1/4] Generating 12-week Indian D2C raw datasets...")
    raw_paths = generate_all_data(output_dir=raw_dir)
    for name, path in raw_paths.items():
        print(f"      - {name}: {path}")

    print("[2/4] Running omnichannel analytics & 4W WMA inventory forecasting...")
    results = run_analytics(data_dir=raw_dir)
    k = results.executive_kpis
    print(
        f"      - Spend: INR {k['total_spend_inr']:,.0f} | "
        f"Revenue: INR {k['total_revenue_inr']:,.0f} | "
        f"Blended ROAS: {k['blended_roas']:.2f}x | "
        f"Blended CAC: INR {k['blended_cac_inr']:,.0f}"
    )
    print(
        f"      - Ad Sets: {k['scale_adsets']} Scale | "
        f"{k['underperforming_adsets']} Cut/Optimize | "
        f"{k['bottleneck_alerts']} High-ROAS Inventory Bottlenecks"
    )
    print(
        f"      - SKUs: {k['critical_skus']} Critical (<7d) | "
        f"{k['watch_skus']} Watch (7-14d) | "
        f"Weekly Budget Reallocation Pool: INR {k['weekly_reallocation_pool_inr']:,.0f}"
    )

    print("[3/4] Building formula-driven MS Excel workbook...")
    excel_path = build_workbook(
        results, output_path=out_path / "D2C_Omnichannel_Performance_Tracker.xlsx"
    )
    print(f"      - Saved: {excel_path}")

    print("[4/4] Building interactive Plotly HTML dashboard...")
    html_path = build_dashboard(
        results, output_path=out_path / "D2C_Growth_Dashboard.html"
    )
    print(f"      - Saved: {html_path}")
    print("\nPipeline completed successfully.")


if __name__ == "__main__":
    run_pipeline()
