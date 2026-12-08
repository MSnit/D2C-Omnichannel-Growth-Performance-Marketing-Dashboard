# D2C Omnichannel Growth & Performance Marketing Dashboard

An end-to-end, portfolio-ready analytics pipeline for an Indian D2C personal care & wellness brand (**VedaGlow Naturals**) operating across **Meta Ads**, **Google Ads**, **Marketplaces (Amazon.in / Flipkart)**, and **Quick Commerce (Blinkit / Zepto)**.

The pipeline generates 12 weeks of reconciled campaign, order, and 25-SKU inventory datasets, runs marketing optimization and 4-week weighted moving average (WMA) demand forecasting, and produces both:
1. A **5-tab, live-formula MS Excel workbook** (`output/D2C_Omnichannel_Performance_Tracker.xlsx`) compatible with Excel and Google Sheets.
2. A **self-contained interactive Plotly HTML executive dashboard** (`output/D2C_Growth_Dashboard.html`).

---

## Architecture Diagram

```mermaid
flowchart LR
    A["src/generate_data.py<br/>12W Campaigns, Orders & 25 SKUs"] --> B[("data/raw/<br/>ad_campaigns.csv<br/>orders.csv<br/>sku_inventory.csv")]
    B --> C["src/analytics_engine.py<br/>Cleaning, KPIs, Optimization,<br/>4W WMA Forecast & Bottlenecks"]
    C --> D["src/build_excel_workbook.py<br/>openpyxl + Live Formulas & Charts"]
    C --> E["src/build_plotly_dashboard.py<br/>Interactive Multi-Panel HTML"]
    D --> F["output/D2C_Omnichannel_<br/>Performance_Tracker.xlsx"]
    E --> G["output/D2C_Growth_<br/>Dashboard.html"]
```

---

## Repository Structure

```text
.
├── data/
│   └── raw/
│       ├── ad_campaigns.csv          # 240 weekly ad-set rows (12W x 20 ad sets)
│       ├── orders.csv                # Order-level transactions (paid + organic)
│       └── sku_inventory.csv         # 25-SKU master stock, COGS & lead-time catalog
├── output/
│   ├── D2C_Omnichannel_Performance_Tracker.xlsx
│   └── D2C_Growth_Dashboard.html
├── src/
│   ├── __init__.py
│   ├── generate_data.py              # Synthetic Indian D2C data generator
│   ├── analytics_engine.py           # KPI computation, optimization & WMA forecasting
│   ├── build_excel_workbook.py       # 5-tab formula-driven Excel builder
│   └── build_plotly_dashboard.py     # Self-contained Plotly HTML dashboard builder
├── main.py                           # Single end-to-end pipeline entry point
├── requirements.txt
└── README.md
```

---

## KPI Definitions & Business Logic

### 1. Omnichannel Marketing Metrics
| Metric | Formula | Purpose |
| :--- | :--- | :--- |
| **ROAS** | `Revenue / Spend` | Return on Ad Spend per channel, week, and ad set |
| **CAC** | `Spend / New Customers` | Cost to acquire a first-time D2C buyer |
| **CTR** | `Clicks / Impressions` | Creative & placement engagement rate |
| **ATC Rate** | `Add_to_Cart / Clicks` | Product-page intent conversion |
| **CVR** | `Orders / Clicks` | Click-to-order conversion efficiency |
| **AOV** | `Revenue / Orders` | Average Order Value in INR |

### 2. Ad-Set Optimization & Zero-Sum Budget Reallocation
- **`Underperforming - Cut/Optimize`**: Triggered when `ROAS < 2.0` **or** `CAC > 1.3 × Channel Average CAC`. Recommends a **30% weekly spend reduction**, pooling those savings.
- **`Scale - Reallocate Budget`**: Triggered when `ROAS > 3.5` (and not underperforming). Unconstrained scale ad sets absorb the pooled savings proportionally weighted by `Weekly Spend × ROAS`, keeping total weekly spend budget-neutral.
- **`Maintain / Optimize`**: Remaining healthy ad sets (`2.0 <= ROAS <= 3.5` and `CAC <= 1.3 × Channel Avg CAC`).

### 3. SKU Inventory, 4-Week WMA Forecasting & Bottleneck Alerts
- **4-Week Weighted Moving Average (WMA):**
  $$\text{WMA}_{\text{weekly}} = 0.10 \cdot W_{09} + 0.20 \cdot W_{10} + 0.30 \cdot W_{11} + 0.40 \cdot W_{12}$$
- **Forecasted Daily Velocity:** `WMA_weekly / 7`
- **Days of Inventory Remaining (DOI):** `Total Stock Units / Forecasted Daily Velocity`
- **Fill Rate (%):** `Fulfilled Units / Total Ordered Units`
- **Stockout Risk Tiers:**
  - `Critical (<7d)`: `DOI < 7 days`
  - `Watch (7-14d)`: `7 <= DOI <= 14 days`
  - `Healthy (>14d)`: `DOI > 14 days`
- **Reorder Point (ROP):** `(Forecasted Daily Velocity × Lead Time Days) + Safety Stock`
- **`Inventory Bottleneck Alert`**: Flags high-ROAS ad sets (`ROAS > 3.5`) driving traffic to SKUs with `DOI <= 14 days` so budget is held back until replenishment arrives.

---

## Outputs Overview

### MS Excel Workbook (`D2C_Omnichannel_Performance_Tracker.xlsx`)
1. **`Executive_KPI_Summary`**: KPI summary cards, Channel & Weekly rollups powered by `SUMIFS`, `AVERAGEIFS`, `XLOOKUP` (with `INDEX/MATCH` fallback for legacy Excel compatibility), and `IFERROR`, plus native clustered bar and trend line charts.
2. **`Funnel_&_AdSet_Audit`**: 20-ad-set diagnostic table pulling SKU stock status via `XLOOKUP`, conditional formatting (red/amber/green), and zero-sum weekly budget shift formulas.
3. **`SKU_Inventory_&_Forecast`**: 25-SKU velocity, fill rate, DOI, reorder point, 4-week WMA demand forecast, conditional formatting, and DOI bar chart.
4. **`Raw_Campaign_Data`** & 5. **`Raw_SKU_Data`**: Clean, flat source tables ready for direct Excel querying or Google Sheets upload.

### Interactive Plotly Dashboard (`D2C_Growth_Dashboard.html`)
- Top executive KPI strip (Spend, Revenue, ROAS, CAC, AOV, Reallocation Pool, Bottlenecks, Critical SKUs)
- Channel Spend vs. Revenue & ROAS grouped bar + line chart
- Weekly CAC & AOV multi-channel trend lines
- Interactive Conversion Funnel with channel selector dropdown (`All Channels`, `Meta Ads`, `Google Ads`, `Marketplaces`, `Quick Commerce`)
- Ad-Set Efficiency scatter plot (Spend vs. ROAS, bubble size = Revenue, diamond markers = Inventory Bottleneck Alert)
- SKU Stockout Risk & Daily Sales Velocity side-by-side matrix + Priority Action Plan table

---

## Setup & Execution

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Run the full end-to-end pipeline
python main.py
```

Outputs will be written to:
- `data/raw/ad_campaigns.csv`, `data/raw/orders.csv`, `data/raw/sku_inventory.csv`
- `output/D2C_Omnichannel_Performance_Tracker.xlsx`
- `output/D2C_Growth_Dashboard.html`
