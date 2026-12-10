# ONLYAURA · Brand Ambassador Analytics Pipeline

![Python](https://img.shields.io/badge/Python-3.9%2B-2E5A44?logo=python&logoColor=white)
![Power BI](https://img.shields.io/badge/Power%20BI-star%20schema%20%2B%20DAX-E9C46A)
![Status](https://img.shields.io/badge/data-catalog%20real%20%C2%B7%20sales%20simulated-D4A373)

An end-to-end **retail & Brand Ambassador (BA) analytics pipeline**. One command fetches a real skincare catalog, builds a star-schema data model, validates it, and shows the whole process **live in your browser** while saving everything to disk, ready for Power BI or a standalone HTML dashboard.

https://github.com/user-attachments/assets/ac907310-b36a-4711-975a-4738f165bd8c

> [!WARNING]
> **Data disclaimer.** Product catalog metadata (names, regular prices, stock status, URLs) is sourced from the public website [onlyaura.com.pk](https://onlyaura.com.pk). **Stores, brand ambassadors, targets and every transaction record are synthetic demo data** generated for portfolio demonstration. They do not represent real sales or real people. This project is independent and not affiliated with or endorsed by ONLYAURA.

---

## Table of contents
- [What it does](#what-it-does)
- [Architecture](#architecture)
- [Live pipeline view](#live-pipeline-view)
- [Data model](#data-model)
- [Business KPIs and DAX](#business-kpis-and-dax)
- [What the demo data shows](#what-the-demo-data-shows)
- [Folder structure](#folder-structure)
- [Quick start](#quick-start)
- [Command-line options](#command-line-options)
- [Using the output in Power BI](#using-the-output-in-power-bi)
- [Data quality checks](#data-quality-checks)
- [Notes and limitations](#notes-and-limitations)
- [Roadmap](#roadmap)

## What it does

- **Live catalog ingestion:** reads the brand's public Shopify catalog feed (299 SKUs across 5 categories: Skin Care, Hair Care, Personal Care, Kids Care, Accessories). If the site is unreachable, it falls back to a bundled snapshot and says so clearly.
- **Python ETL:** classifies products into categories and sub-categories, builds store and BA master tables, and simulates 180 realistic sales transactions (weekend spikes, planned performance tiers, 25-55% demo-to-sale conversion).
- **Automated validation:** eight integrity checks run on every execution.
- **Real-time visualization:** a local web page (Server-Sent Events) shows each step, each page fetched, each product found and each file saved as it happens.
- **Deliverables:** a 4-sheet Excel workbook, a custom Power BI theme, and a standalone interactive HTML dashboard.
- **Reproducible:** fixed random seeds, so the same inputs always give the same numbers.

## Architecture

```mermaid
flowchart LR
    A["onlyaura.com.pk<br/>/products.json"] -->|live| C
    B["Offline snapshot<br/>app/seed/catalog_snapshot.json"] -->|fallback| C
    C["Python ETL<br/>classify · masters · simulate · validate"] --> D[("data/<br/>raw · processed · output")]
    C -->|"Server-Sent Events"| E["Live pipeline UI<br/>127.0.0.1:8765"]
    D --> F["Excel star schema<br/>+ Power BI theme"]
    F --> G["Power BI report<br/>(DAX measures)"]
    D --> H["Standalone HTML dashboard"]
```

| # | Step | What happens | Saved to |
|---|------|--------------|----------|
| 1 | Fetch catalog | Pages through `/products.json`; regular price is used (the *compare-at* price when a sale is running) | `data/raw/` |
| 2 | Classify products | Rule-based Category and Sub_Category mapping | `data/processed/product_master.csv` |
| 3 | Stores and BAs | 5 mall stores, 6 promoters with monthly targets | `data/processed/*_master.csv` |
| 4 | Simulate sales | 180 transactions, 1-27 Nov 2026, then 8 validation checks | `data/processed/sales_data.csv` |
| 5 | Write Excel | 4 formatted sheets (star schema) | `data/output/ONLYAURA_BA_Demo_Data.xlsx` |
| 6 | Power BI theme | Brand colors, Segoe UI, rounded cards | `data/output/ONLYAURA_Theme.json` |
| 7 | HTML dashboard | Self-contained interactive dashboard | `data/output/ONLYAURA_BA_Dashboard.html` |

## Live pipeline view

Run the app and your browser opens a page that shows the pipeline working in real time: a stepper with timings, a mock browser bar with the URL being fetched, products streaming into a table, BA bars filling toward their targets, and every saved file appearing with its size.

![Live Pipeline](screenshots/live-pipeline.png)

## Data model

Star schema: three dimension tables, one fact table.

| Table | Grain | Key columns |
|-------|-------|-------------|
| `Product_Master` | one row per SKU (299) | `SKU_ID`, `Product_Name`, `Category`, `Sub_Category`, `Unit_Price_PKR`, `Website_Stock_Status`, `Product_URL` |
| `Store_Master` | one row per store (5) | `Store_ID`, `Store_Name`, `City`, `Region` |
| `BA_Master` | one row per promoter (6) | `BA_ID`, `BA_Name`, `Store_ID`, `Monthly_Target_PKR`, `Hire_Date` |
| `Sales_Data` | one row per sales line (180) | `Transaction_ID`, `Date`, `BA_ID`, `Store_ID`, `SKU_ID`, `Units_Sold`, `Total_Sales_PKR`, `Customer_Demos_Given`, ... |

**Relationships** (one-to-many, single direction, dimension to fact):

```
Product_Master[SKU_ID]  1 ──► *  Sales_Data[SKU_ID]
BA_Master[BA_ID]        1 ──► *  Sales_Data[BA_ID]
Store_Master[Store_ID]  1 ──► *  Sales_Data[Store_ID]
```

> Do **not** also relate `Store_Master` to `BA_Master`. That would create a second path to `Sales_Data` and Power BI would deactivate one relationship.

## Business KPIs and DAX

| KPI | Business question it answers |
|-----|------------------------------|
| **Total Revenue** | How much did we sell? |
| **Target Achievement %** | Who is ahead of or behind their monthly target? |
| **Conversion Rate %** | Of the customers who got a demo, how many bought? A low value points to a coaching need. |
| **Average Basket Size** | How much does a typical transaction bring in? |
| **Weekend vs Weekday** | Where should we concentrate staff and stock? |
| **Active SKU Count** | How wide is the range actually being sold? |

```dax
Total Revenue = SUM ( Sales_Data[Total_Sales_PKR] )

Total Units = SUM ( Sales_Data[Units_Sold] )

-- Targets live on BA_Master, which store slicers do not reach through Sales_Data.
-- TREATAS carries the selected stores across so the target follows the filters.
Monthly Target =
CALCULATE (
    SUM ( BA_Master[Monthly_Target_PKR] ),
    TREATAS ( VALUES ( Store_Master[Store_ID] ), BA_Master[Store_ID] )
)

Target Achievement % = DIVIDE ( [Total Revenue], [Monthly Target] )

Conversion Rate % =
DIVIDE ( [Total Units], SUM ( Sales_Data[Customer_Demos_Given] ) )

Average Basket Size =
DIVIDE ( [Total Revenue], DISTINCTCOUNT ( Sales_Data[Transaction_ID] ) )

Active SKU Count = DISTINCTCOUNT ( Sales_Data[SKU_ID] )
```

Weekend (Friday to Sunday) versus weekday performance:

```dax
Weekend Revenue =
CALCULATE (
    [Total Revenue],
    FILTER ( VALUES ( Sales_Data[Date] ), WEEKDAY ( Sales_Data[Date], 2 ) >= 5 )
)

Weekday Revenue =
CALCULATE (
    [Total Revenue],
    FILTER ( VALUES ( Sales_Data[Date] ), WEEKDAY ( Sales_Data[Date], 2 ) <= 4 )
)

Weekend Days =
CALCULATE (
    DISTINCTCOUNT ( Sales_Data[Date] ),
    FILTER ( VALUES ( Sales_Data[Date] ), WEEKDAY ( Sales_Data[Date], 2 ) >= 5 )
)

Weekday Days =
CALCULATE (
    DISTINCTCOUNT ( Sales_Data[Date] ),
    FILTER ( VALUES ( Sales_Data[Date] ), WEEKDAY ( Sales_Data[Date], 2 ) <= 4 )
)

Weekend Lift =
DIVIDE (
    DIVIDE ( [Weekend Revenue], [Weekend Days] ),
    DIVIDE ( [Weekday Revenue], [Weekday Days] )
)
```

> The target is a **full-month** figure. If you filter the date slicer to part of the month, achievement will look artificially low.

![Power BI Preview](screenshots/powerbi.png)

## What the demo data shows

Because the data is simulated, these patterns are **designed into the demo** to show what the dashboard can reveal:

- Two top performers at about 97% to 106% of target, converting roughly 46% of demos.
- Three mid-tier BAs at about 72% to 83%.
- One underperformer at about 50% of target with the lowest conversion (about 30%). Low achievement together with low conversion points to a **coaching gap**, whereas low achievement with healthy conversion would point to a **footfall gap**.
- Friday-to-Sunday revenue per day is about **2.4x** a weekday, which supports weekend staffing and stock planning.
- Facewash is the leading sub-category at about a third of revenue.

## Folder structure

```
ONLYAURA/
├── onlyaura.py                 # the only file you run (self-contained app + pipeline)
├── setup.bat                   # one-time: creates .venv and installs requirements
├── run.bat                     # starts the app using .venv
├── requirements.txt            # openpyxl
├── README.md
├── .gitignore
├── app/
│   ├── web/
│   │   ├── live.html               # real-time pipeline visualization page
│   │   └── dashboard_template.html # standalone dashboard template
│   └── seed/
│       └── catalog_snapshot.json   # offline copy of the catalog (27 Nov 2026)
├── data/
│   ├── raw/                    # exact responses from the website (generated)
│   ├── processed/              # CSV copies of the four tables (generated)
│   └── output/                 # Excel, Power BI theme, HTML dashboard (generated)
├── logs/                       # one log file per run (generated, not committed)
├── screenshots/                # images used in this README
└── .vscode/                    # interpreter path and F5 run configurations
```

## Quick start

**Requirements:** Windows, Python 3.9 or newer (tick *Add Python to PATH* when installing).

```bat
git clone https://github.com/<your-username>/onlyaura-ba-analytics-pipeline.git
cd onlyaura-ba-analytics-pipeline

setup.bat      :: one time - creates .venv and installs openpyxl
run.bat        :: starts the pipeline and opens http://127.0.0.1:8765
```

Prefer the command line, or on macOS/Linux?

```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python onlyaura.py
```

The page opens automatically. Use **Run live** or **Run offline** to repeat the pipeline, and **Open output folder** to jump to the generated files.

## Command-line options

| Option | Effect |
|--------|--------|
| `--offline` | Skip the website and use the bundled snapshot (reproduces the demo numbers exactly) |
| `--fast` | No animation delays |
| `--no-browser` | Start the server without opening a browser |
| `--headless` | Run once in the console, no web page |
| `--port N` | Use a different port (default 8765; the next free port is chosen automatically) |
| `--base URL` | Use a different catalog base URL |
| `--init` | Only create the folder structure |

## Using the output in Power BI

1. **Get Data > Excel** and load all four sheets from `data/output/ONLYAURA_BA_Demo_Data.xlsx`.
2. Check the three relationships shown in [Data model](#data-model).
3. **View > Themes > Browse for themes** and select `ONLYAURA_Theme.json`.
4. Add the DAX measures above, then build the visuals: KPI cards, BA revenue versus target, daily revenue with weekends highlighted, category mix, store scorecard, top products, and conversion versus achievement.
5. Sanity check: with the default data, **Total Revenue = 756,120**.

## Data quality checks

Run automatically every time and shown live on the page:

1. 180 sales rows generated
2. `Total_Sales_PKR` = price x units on every row
3. Customer demos always greater than units sold
4. Conversion per row between 25% and 55%
5. Every sale matches `Product_Master` (name, price, category)
6. Only *In Stock* SKUs are sold
7. All 27 days (1-27 Nov 2026) have sales
8. BA performance tiers land in their planned ranges

## Notes and limitations

- **Prices** are regular (list) prices, not temporary sale prices.
- **Live mode** reads `https://onlyaura.com.pk/products.json`. If a site blocks or changes that feed, the app reports the error on the page and uses the snapshot instead. The request volume is tiny (one request per catalog page); please review the site's terms before any heavier use.
- **Live catalogs change**, so SKU numbering, sales rows and some validation checks can differ from the snapshot run.
- **Sub-categories** follow the site's menu; items outside a menu collection were mapped by product type.
- Sales data is simulated, so the insights are illustrative only.

## Roadmap

- Replace the simulated `Sales_Data` with real POS or BA daily reports (the model and DAX stay the same)
- Add a Date table and month-over-month comparisons
- Scheduled refresh and unit tests for the classifier and validators
- Publish the Power BI report file

## Author

**[Muhammad Asif Maqsood]** · [LinkedIn](https://www.linkedin.com/in/muhammad-asif-maqsood/) · [GitHub](https://github.com/AsifMaqsood494)

Built with Python, HTML/JS and Power BI, accelerated with AI-assisted workflows.
