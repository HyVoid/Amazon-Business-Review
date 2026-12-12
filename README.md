# Amazon WBR, SQP & Profitability Analytics Excel Template (Weekly Business Review & Profit Diagnostics)

<img width="2357" height="1228" alt="Amazon WBR, SQP & Profitability Analytics Dashboard" src="https://github.com/user-attachments/assets/2ed924df-0f35-4981-bd63-adeaf6b87875" />

An **Amazon Weekly Business Review (WBR), Search Query Performance (SQP), and Profitability Analytics Excel Template (`.xlsx`)** built for solo Amazon FBA sellers, small brand owners, freelance PPC specialists, and lean e-commerce operators. It connects three standard operational exports—**Amazon Seller Central Business Reports**, **Amazon Search Query Performance (SQP)**, and **Sellerboard Profit & Loss (P&L)**—inside one structured offline workbook to diagnose weekly sales and profit swings, rank Parent ASIN and Child SKU variance drivers, and compare Brand vs. Market CTR/CVR funnel metrics across WoW, MoM, and YoY periods.

**Try the workflow:** [Open the Interactive Browser Trial Experience](https://hyvoid.github.io/Amazon-Business-Review/) — Explore a representative single-period Amazon diagnostic workflow in your browser to see how traffic, keyword funnel, and profit signals connect. This browser trial demonstrates the problem-solving process; it does not include the full nine-worksheet Excel architecture, permanent SKU-to-Parent ASIN mapping, or multi-period local WBR/MBR archiving.

**Use the Excel workbench:** [Get the Amazon WBR, SQP & Profitability Analytics Excel Workbook (`.xlsx`)](https://www.theseusworkshop.com/l/vfywnz?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=amazon-business-review-analytics) — Run recurring weekly and monthly reviews locally on your own CSV exports, keep COGS and P&L data offline, and maintain a reusable historical performance archive.

---

## Browser Demo vs. Excel Workbook at a Glance

The **Browser Demo** (hosted via GitHub Pages) is a lightweight trial experience designed to demonstrate the diagnostic logic on a single-period snapshot before you adopt the spreadsheet. The **Excel Workbook (`.xlsx`)** is the complete offline operational tool structured across nine worksheets (`Config_Param`, three `Raw_` intake sheets, two standardized `Fact_` layers, two `Anly_` engines, and `Dash_Executive`).

| Capability / Component | Browser Demo (Trial Experience) | Excel Workbook (`.xlsx`) |
| :--- | :--- | :--- |
| **Best For** | Testing how the multi-source diagnostic logic evaluates a single snapshot | Running recurring Weekly (WBR) and Monthly (MBR) reviews on real store exports |
| **Access & Format** | Free browser walkthrough (no installation or signup required) | Local Microsoft Excel `.xlsx` workbook (available via [Theseus Workshop](https://www.theseusworkshop.com/l/vfywnz?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=amazon-business-review-analytics)) |
| **Privacy / Offline Use** | Runs in a web browser; use anonymized or synthetic test figures only | Runs fully offline on your local computer or private OneDrive; COGS and P&L stay in your own files |
| **Permanent SKU-to-Parent ASIN Mapping** | Session-based only | Saved permanently in `Config_Param` alongside optional categories, marketplaces, and FX settings |
| **Multi-Period Archive (WoW / MoM / YoY)** | Single-period preview | Permanent local archive supporting automated Week-over-Week, Month-over-Month, and Year-over-Year comparisons |
| **Three-Source Canonical Data Model** | Simplified web logic | Full `Raw_` -> `Fact_Sales` / `Fact_SQP` alignment across Seller Central, Sellerboard, and SQP CSV exports |
| **Parent ASIN & Child SKU Variance Ranking** | Representative output | Automated `Anly_SKU_Performance` ranking top gainers and top bleeders by profit variance ($\Delta\$$) |
| **SQP Keyword Funnel Diagnostics** | Representative preview | Dedicated `Anly_Keyword_Performance` comparing Brand vs. Market CTR, CVR, and Purchase Share shifts |
| **Formula Transparency & Auditability** | Fixed web interface | Inspectable native modern Excel formulas (`LET`, `XLOOKUP`, `FILTER`, `MAP`, `LAMBDA`, `HSTACK`, `SORTBY`) |

*Note: Current pricing, licensing, and delivery details for the Excel workbook are listed on the [official product page](https://www.theseusworkshop.com/l/vfywnz?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=amazon-business-review-analytics).*

---

## What It Helps You Track

Amazon splits one cause-and-effect chain across three incompatible reports: Seller Central shows traffic and ordered revenue, Sellerboard shows COGS and net profit, and SQP shows search volume and keyword share. This workbook unifies all three exports so you can answer five recurring operational questions:

| User Question / Seller Pain Point | What the Workbook Handles | Result or Decision Supported |
| :--- | :--- | :--- |
| **Why did weekly sales or net profit move this week?** | Aligns Seller Central traffic, Sellerboard P&L, and SQP demand onto one WoW/MoM/YoY calendar inside `Fact_Sales` and `Fact_SQP`. | Pinpoints whether a swing came from category demand, listing conversion, ad spend, or fee/refund changes before you touch PPC bids. |
| **Which exact Parent ASINs and Child SKUs drove the profit change?** | Maps Child SKUs to Parent ASINs in `Config_Param` and ranks catalog movements by period-over-period profit variance ($\Delta\$$) in `Anly_SKU_Performance`. | Highlights the specific gainers and bleeders driving your weekly swing instead of sorting only by static profit totals. |
| **Is our revenue growth actually profitable after all fees and total ads?** | Combines ordered sales with COGS, Amazon FBA/storage fees, refunds, and total ad spend to calculate **Net Profit**, **Contribution Margin**, **ACoS**, and **TACoS**. | Prevents scaling campaigns or promotions that grow top-line revenue while quietly eroding net margin. |
| **Are we losing clicks on the search page or losing conversions on the listing?** | Compares **Brand CTR vs. Market CTR**, **Brand CVR vs. Market CVR**, and **Purchase Share** per search term in `Anly_Keyword_Performance`. | Distinguishes main-image/price issues (low CTR) from review/detail-page/stockout issues (low CVR) and surfaces early keyword share losses. |
| **How do we keep weekly CSV imports repeatable without fixing broken formulas?** | Separates unmodified `Raw_` paste tabs from the `Fact_` schema layer with built-in blank-row, duplicate `Date + SKU`, and `"Unmapped"` SKU safeguards. | Lets operators paste raw exports as-is and refresh `Dash_Executive` cleanly across review cycles. |

---

## Quick Start Workflow

The workbook follows a straightforward routine: **configure once, paste raw exports as-is, and refresh**.

### Step 1: One-Time Configuration (`Config_Param`)

1. Select your review cadence: **Weekly (WBR)** or **Monthly (MBR)**.
2. Choose your **Current Period** and **Comparison Period** (Week-over-Week, Month-over-Month, or Year-over-Year).
3. Enter your **Child SKU-to-Parent ASIN mapping** (along with optional product categories, marketplaces, or FX rates).

### Step 2: Paste Your 3 Raw CSV Exports (`Raw_Seller_Central`, `Raw_Sellerboard`, `Raw_SQP`)

Export standard row-level CSV reports from the tools you already use and paste them directly into their matching `Raw_` tabs without renaming columns:

1. **Amazon Seller Central** (`Detail Page Sales and Traffic by Child Item` CSV — `Date + SKU` granularity)
2. **Amazon Brand Analytics — Search Query Performance (SQP)** (ASIN or Brand Search Query CSV — `Reporting Period + Search Query` granularity)
3. **Sellerboard Profit & Loss (P&L)** (Product / SKU Profitability CSV — `Date + SKU` granularity)

**Export hygiene rules for automated WoW / MoM / YoY matching:**
- **Keep original headers intact:** Do not rename columns, remove header rows, or manually reformat numeric columns.
- **Export row-level time granularity:** Avoid collapsed single-total monthly exports so the engine can align weekly, monthly, and year-over-year periods accurately.
- **Built-in edge-case safeguards:** Blank rows are ignored automatically, duplicate `Date + SKU` entries are aggregated, and newly launched SKUs missing from `Config_Param` are flagged as `"Unmapped"` instead of breaking formulas.

### Step 3: Refresh and Review Prioritized Actions (`Dash_Executive`, `Anly_SKU_Performance`, `Anly_Keyword_Performance`)

Run **`Data -> Refresh All`** in Excel and review your diagnostic outputs:
- **Executive KPI Scorecard:** Gross Sales, Units, Net Profit, Contribution/Net Margin %, PPC Spend, ACoS, TACoS, and period-over-period comparisons.
- **SKU Variance Ranking:** Parent ASIN and Child SKU Top Gainers and Top Bleeders ordered by $\Delta\$$.
- **SQP Keyword Diagnostics:** Search Volume, Impression Share, Click Share, Cart Add Share, Purchase Share shifts, and Brand vs. Market CTR/CVR gaps.

> **Browser Demo vs. Full Excel Scope:** You can test a simplified single-period version of this diagnostic flow in the [Interactive Browser Trial Experience](https://hyvoid.github.io/Amazon-Business-Review/). Permanent SKU-to-ASIN mapping, raw three-source CSV ingestion, full `Fact_` and `Anly_` tables, and multi-period local archiving require the [Excel Workbook (`.xlsx`)](https://www.theseusworkshop.com/l/vfywnz?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=amazon-business-review-analytics).

---

## The Business Logic & Methodology

### The Industry Logic Behind Amazon Profit Diagnostics (and 4 Costly Blind Spots)

> **Core Principle:** Every dollar of weekly Amazon profit moves through one connected chain—**Market Demand -> Listing Competitiveness -> Catalog Concentration -> True Bottom-Line Economics**. Diagnosing a profit swing from any single report treats symptoms instead of root causes.

At the top-line level, revenue follows one multiplicative funnel:

$$
\text{Revenue} = \text{Market Search Volume} \times \text{Impression Share} \times \text{Click-Through Rate (CTR)} \times \text{Conversion Rate (CVR)} \times \text{Average Selling Price (ASP)}
$$

True **Net Profit** sits one layer deeper—after COGS, FBA and storage fees, refunds, promotions, and total advertising spend (**TACoS**). Because Seller Central, Sellerboard, and SQP each expose only one slice of this chain, reviewing them separately leads to four recurring blind spots:

#### 1. Raising PPC Bids During a Market-Wide Demand Dip
- **What happens in practice:** Weekly revenue drops by $10\%$, so the operator increases PPC bids or daily budgets to recover lost sales volume.
- **Why the common approach fails:** Revenue declines stem from distinct causes—category seasonality, a lost Buy Box, a new negative review, or an out-of-stock variation. If SQP Search Volume fell while **Brand CTR**, **Brand CVR**, and **Purchase Share** held steady, the category slowed down rather than your ads failing.
- **The consequence:** Pushing bids higher during a market dip inflates ACoS and burns margin without creating additional shopper demand.
- **How this workbook addresses it:** `Anly_Keyword_Performance` aligns SQP Search Volume, Brand vs. Market CTR/CVR, and Purchase Share side by side so you can separate external demand dips from internal listing issues.

#### 2. Celebrating Top-Line Growth and Healthy ACoS While True Profit Shrinks
- **What happens in practice:** Storefront sales rise $15\%$ and Campaign Manager ACoS looks stable, so the week is treated as a win.
- **Why the common approach fails:** ACoS only reflects ad-attributed sales; it conceals organic rank erosion, higher FBA or storage charges, coupon redemptions, and refund spikes. **TACoS** ($\text{Total Ad Spend} \div \text{Total Sales}$) can climb while net profit contracts.
- **The consequence:** Sellers scale promotions or campaigns that appear strong inside Seller Central while losing money on incremental units.
- **How this workbook addresses it:** `Fact_Sales` merges Seller Central traffic with Sellerboard P&L so every review evaluates **Net Profit**, **Contribution Margin**, **ACoS**, and **TACoS** together.

#### 3. Fixing the Lowest-Profit SKU Instead of the Largest Variance Leak ($\Delta\$$)
- **What happens in practice:** An operator sorts the catalog from lowest to highest weekly profit, sees SKU B earned $\$65$ while SKU A earned $\$340$, and spends time troubleshooting SKU B.
- **Why the common approach fails:** In typical multi-SKU catalogs, weekly profit swings concentrate heavily in a small share of hero items. Static totals hide direction of change—in that illustrative case, **SKU A** may have dropped by $-\$680$ week-over-week (actively bleeding margin), while **SKU B** actually improved by $+\$45$.
- **The consequence:** Attention gets spent on low-impact SKUs while a hero Parent ASIN continues leaking cash.
- **How this workbook addresses it:** `Anly_SKU_Performance` rolls Child SKUs into Parent ASINs automatically and ranks the catalog by **period-over-period profit variance ($\Delta\$$)** so the biggest movers surface first.

#### 4. Bidding on High-Volume Keywords Without Checking Funnel Competitiveness
- **What happens in practice:** A seller spots a high-volume search term and bids aggressively to capture traffic.
- **Why the common approach fails:** Search volume measures audience size, not whether your listing wins the click and converts against competing offers. Funnel erosion (**Impression Share** $\rightarrow$ **Click Share** $\rightarrow$ **Cart Add Share** $\rightarrow$ **Purchase Share**) shows up in SQP well before organic rank visibly collapses.
- **The consequence:** Paying for clicks where main image, price, or reviews trail category benchmarks wastes ad spend and weakens conversion history.
- **How this workbook addresses it:** `Anly_Keyword_Performance` compares **Brand CTR vs. Market CTR** and **Brand CVR vs. Market CVR** on each query to point directly to the required fix:

| Brand CTR vs. Market | Brand CVR vs. Market | Operational Diagnosis | Recommended Next Action |
| :--- | :--- | :--- | :--- |
| **Low CTR** | **High CVR** | Shoppers who click convert well, but too few click from search results. | Review main image, title, price, or coupon badge before raising bids. |
| **High CTR** | **Low CVR** | Search appearance wins clicks, but the product detail page under-converts. | Audit reviews, A+ content, offer pricing, Buy Box, or variation stockouts before scaling PPC. |
| **Low CTR** | **Low CVR** | Current offer is uncompetitive on this search query. | Trim inefficient ad spend until listing fundamentals improve. |
| **High CTR** | **High CVR** | Strong listing-market fit with a conversion edge. | Protect Purchase Share and scale visibility thoughtfully. |

---

### Why Understanding Amazon Diagnostics Is Easy — But Applying It Yourself Breaks Down

Understanding the revenue chain takes minutes, yet maintaining a reliable weekly diagnostic sheet manually breaks down for two structural reasons: **one identical symptom can require opposite actions depending on five simultaneous variables**, and **your three raw Amazon CSV exports do not share column names, date formats, or primary keys**.

*Illustrative cross-factor check — why a single $-15\%$ weekly profit drop calls for five different actions:*

| Same Symptom: Weekly Profit Dropped $15\%$ | Search Volume | Brand CTR | Brand CVR | TACoS | Likely Root Cause | Appropriate Operational Focus |
| :--- | :---: | :---: | :---: | :---: | :--- | :--- |
| **Scenario A** | Down | Flat | Flat | Flat | Category-wide demand dip | Hold bids steady; protect cash margin |
| **Scenario B** | Flat | **Down** | Flat | Up | Competitor price cut or stronger main image | Revisit main image, coupon, or offer price |
| **Scenario C** | Flat | Flat | **Down** | Up | New negative review, Buy Box loss, or core variation stockout | Fix listing/stock immediately; curb wasted PPC |
| **Scenario D** | Flat | Flat | Flat | **Up** | Bid drift or inefficient search-term spend | Trim bleeding PPC campaigns; keep listing unchanged |
| **Scenario E** | Up | Up | Up | Flat | Fee, refund, or COGS spike on a specific Child SKU | Audit Sellerboard fee/return lines on that exact SKU |

When operators try to track these moving parts inside ad-hoc spreadsheets, six interacting technical hurdles repeatedly break the workflow:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Incompatible Export Schemas & Headers** | Seller Central (`Ordered Revenue`, `Date`), Sellerboard (`Sales`, `Ad Spend`), and SQP (`Reporting Period`, `Search Query`, `Spend`) use different labels and granularities, forcing manual column renaming every week. | Separates unmodified `Raw_` paste tabs from a unified canonical schema (`Fact_Sales`, `Fact_SQP`) that maps fields consistently. |
| **Multi-Period Calendar Alignment (WoW / MoM / YoY)** | Comparing the current week to prior week, prior month, or prior year manually breaks whenever date strings vary or calendar weeks cross year boundaries. | Centralizes cadence and period selection in `Config_Param` using `LET`, `EDATE`, `WEEKNUM`, and `TEXT` to lock all three sources to one calendar. |
| **Child SKU Roll-Up & New Unmapped SKUs** | Launching a new variation breaks manual `VLOOKUP` ranges or returns `#N/A` errors that cascade into summary totals. | Uses `Config_Param` SKU-to-Parent ASIN mapping with `XLOOKUP` and flags unmapped SKUs cleanly as `"Unmapped"` without crashing downstream views. |
| **Duplicate `Date + SKU` Rows & Blank Exports** | Overlapping date exports double-count revenue or leave blank trailing rows that corrupt pivot ranges. | Uses `UNIQUE`, `FILTER`, and `SUMIFS` in the `Fact_` layer to ignore blank rows and aggregate duplicate `Date + SKU` entries cleanly. |
| **Separating Traffic vs. Profit Attribution** | Viewing Seller Central revenue and Sellerboard P&L in separate tabs hides which exact SKUs drove net profit variance. | Joins traffic, ad spend, fees, refunds, and net profit in `Fact_Sales` and ranks Parent/Child variance contribution ($\Delta\$$) in `Anly_SKU_Performance`. |
| **Connecting Keyword Funnel Shifts to Action** | Raw SQP exports contain dozens of share columns that are hard to interpret alongside weekly store performance. | Computes Brand vs. Market CTR/CVR gaps and Purchase Share deltas inside `Anly_Keyword_Performance` using dynamic array formulas. |

---

### Everyday DIY Spreadsheets & Heavy SaaS Tools vs. This Workbook

Growing sellers typically weigh homemade spreadsheets against subscription analytics platforms. Each option carries clear trade-offs:

| Real-World Challenge | Common DIY Sheets / Subscription SaaS Platforms | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Weekly CSV Prep & Maintenance** | DIY sheets require repetitive header renaming, range extensions, and formula fixes; SaaS suites automate API pulls but add recurring monthly fees and rigid menus. | Keeps raw CSV paste tabs separate from calculation logic so you paste standard exports as-is and refresh locally without rebuilding tables. |
| **Multi-Source Transparency** | DIY joins break easily across three exports; many cloud dashboards present black-box profit or share numbers you cannot audit. | Uses an open `Raw -> Fact -> Analysis -> Dashboard` Excel model with inspectable native formulas across all three data sources. |
| **Data Ownership & Privacy** | Ad-hoc sheets scatter across unversioned files; SaaS tools require uploading sensitive COGS, supplier costs, and P&L data to third-party servers. | Runs fully offline in Microsoft Excel on your local drive or private OneDrive, preserving permanent local access to your historical WBR/MBR archive. |
| **Actionable Diagnostics vs. Raw Data** | Raw exports show static totals; heavy BI tools often require custom configuration to rank variance drivers alongside SQP CTR/CVR gaps. | Surfaces Parent/Child $\Delta\$$ variance rankings and SQP Brand vs. Market diagnostic cues directly inside `Dash_Executive`—while leaving final pricing, inventory, and PPC decisions under your control. |

---

## Who Uses It & Supported Scenarios

### Intended Users

- **Solo & Growing Amazon FBA Sellers:** Run a structured weekly business review across Seller Central, Sellerboard, and SQP without hiring a dedicated BI analyst.
- **Small Brand Owners & Marketplace Operators:** Replace repetitive manual CSV cleanup with one repeatable WBR/MBR workbook that ties keyword funnels to bottom-line profit.
- **Freelance Amazon PPC Specialists & Boutique Agencies:** Run consistent, auditable weekly client diagnostics across accounts in a portable Excel format.
- **Excel-First E-Commerce Finance & Ops Teams:** Maintain transparent, offline profit and variance archives with inspectable formula logic.

### Supported Scenarios

- **Weekly Business Review (WBR) Routine:** Combine last week's Seller Central, Sellerboard, and SQP CSVs into one prioritized diagnostic review.
- **Post-Prime Day & Q4 BFCM Margin Audits:** Compare promotional periods against baseline weeks to verify whether discounts increased net profit or diluted margin and elevated TACoS.
- **Catalog Pareto Reviews:** Separate underperforming Child SKUs leaking ad spend and storage fees from high-margin winners ready for scale.
- **Keyword Defense Early Warnings:** Detect competitors capturing Purchase Share or eroding your Brand CVR on core search queries before organic rankings drop.

### Scope Boundaries & Limitations

This workbook is built for **periodic (Weekly / Monthly) offline Amazon business review diagnostics** using standard Seller Central, Sellerboard, and SQP CSV exports. Out of the box, it is **not** intended for:

- Live, real-time **Amazon SP-API streaming pipelines** into cloud data warehouses (Snowflake, BigQuery, etc.).
- Automated PPC bid management, dayparting bots, or warehouse inventory/replenishment ERP execution.
- Multi-user web SaaS collaboration with automated scheduled data refreshes (exports are pasted manually into the `Raw_` worksheets).
- **Excel version requirement:** Uses modern Excel dynamic array, lambda, and array-shaping functions (`LET`, `XLOOKUP`, `FILTER`, `UNIQUE`, `SORT`, `SORTBY`, `MAP`, `LAMBDA`, `HSTACK`). **Microsoft 365 (Windows or Mac)** or **Excel 2024** (or Excel for the Web) is required for full compatibility; older perpetual Excel versions without `LAMBDA` / `MAP` / `HSTACK` support are not compatible.

---

## Technical Details

<details>
<summary><strong>Click to inspect the Raw -> Canonical -> Analysis workbook architecture, canonical schema, illustrative scenario, formula stack, and validation rules</strong></summary>

### Layered Analytical Architecture

The workbook enforces a four-layer **Raw -> Canonical Fact -> Analysis Engine -> Dashboard** pipeline driven by a centralized `Config_Param` sheet:

```text
                    Amazon Seller Central (Date + SKU)
                                   |
                    Sellerboard P&L Export (Date + SKU)
                                   |
                    Amazon SQP Export (Reporting Period + Search Query)
                                   |
                                   v
------------------------------------------------------------------------
1. Raw Data Layer (Unmodified CSV imports — keep original headers)
------------------------------------------------------------------------
        Raw_Seller_Central  |  Raw_Sellerboard  |  Raw_SQP
                                   |
                                   v
------------------------------------------------------------------------
2. Canonical Fact Layer (Field Mapping + Date Axis + Primary Key Alignment)
------------------------------------------------------------------------
                    Fact_Sales  |  Fact_SQP
                                   |
                                   v
------------------------------------------------------------------------
3. Business Analysis Engine (WoW / MoM / YoY + Variance Contribution)
------------------------------------------------------------------------
        Anly_SKU_Performance  |  Anly_Keyword_Performance
                                   |
                                   v
------------------------------------------------------------------------
4. Decision Dashboard Layer
------------------------------------------------------------------------
                       Dash_Executive
                                   ^
                                   |
                             Config_Param
```

### Worksheet Responsibilities

| Worksheet | Layer | Primary Responsibility |
| :--- | :--- | :--- |
| `Config_Param` | Configuration | Review cadence (`Weekly`/`Monthly`), current & comparison periods, Child SKU-to-Parent ASIN mapping, optional categories/marketplaces/FX |
| `Raw_Seller_Central` | Raw Input | Unmodified Amazon Business Report CSV paste (`Date + SKU` granularity) |
| `Raw_Sellerboard` | Raw Input | Unmodified Sellerboard P&L CSV paste (`Date + SKU` granularity) |
| `Raw_SQP` | Raw Input | Unmodified Amazon Search Query Performance CSV paste (`Reporting Period + Search Query` granularity) |
| `Fact_Sales` | Canonical Data | Unified sales, sessions, Buy Box %, ad spend, COGS, fees, refunds, contribution margin, and net profit table |
| `Fact_SQP` | Canonical Data | Standardized keyword search volume, funnel share, and Brand vs. Market CTR/CVR benchmark table |
| `Anly_SKU_Performance` | Business Engine | Parent ASIN and Child SKU WoW/MoM/YoY variance contribution ($\Delta\$$) ranking |
| `Anly_Keyword_Performance` | Business Engine | Keyword CTR/CVR gap diagnostics and Purchase Share defense tracking |
| `Dash_Executive` | Decision Output | Owner-ready KPI scorecard, top gainers/bleeders, and multi-period trend charts |

### Canonical Schema Alignment Across the 3 Source Exports

| Unified Engine Concept | Amazon Seller Central | Amazon SQP Export | Sellerboard P&L Export | Role in the Model |
| :--- | :--- | :--- | :--- | :--- |
| **Time Axis** | `Date` | `Reporting Period` | `Date` | Aligns all three exports onto one WoW / MoM / YoY calendar |
| **Primary Key** | `Date + SKU` (`Parent ASIN`) | `Reporting Period + Search Query` | `Date + SKU` (`Parent ASIN`) | Enables automated multi-period matching per SKU or keyword |
| **Revenue** | `Ordered Revenue` | — | `Sales` | Reconciles storefront ordered sales against P&L sales |
| **Ad Investment** | `PPC Spend` *(if included)* | `Spend` | `Ad Spend` | Prevents double-counting and feeds ACoS and TACoS |
| **True Economics** | — | — | `Profit`, `Contribution Margin`, `COGS`, `Fees`, `Refund` | Connects traffic and ad spend to bottom-line cash |
| **Funnel Diagnostics** | `Sessions`, `Buy Box %` | `Search Volume`, `Brand/Market CTR & CVR`, `Purchase Share` | — | Separates category demand shifts from listing conversion leaks |

### Browser Trial Architecture vs. Excel Workbook

The GitHub Pages trial (`https://hyvoid.github.io/Amazon-Business-Review/`) implements a lightweight, browser-based interactive walkthrough of the diagnostic logic on a single-period snapshot. It does not replicate the nine-worksheet Excel structure, persistent `Config_Param` SKU-to-Parent ASIN tables, raw three-file CSV ingestion, multi-period WoW/MoM/YoY archive, or offline `.xlsx` file storage.

### Illustrative Weekly Review Scenario (`2026-W27`)

*The following scenario is an illustrative example (not actual seller results) demonstrating how an 18-SKU home & kitchen store interprets weekly outputs:*

| Core Weekly KPI | Prior Week (`W26`) | Current Week (`W27`) | Change |
| :--- | ---: | ---: | :--- |
| **Revenue** | $\$16,200$ | $\$18,450$ | $+13.9\%$ |
| **Net Profit** | $\$3,180$ | $\$3,820$ | $+20.1\%$ |
| **PPC Spend** | $\$3,290$ | $\$3,120$ | $-5.2\%$ |
| **ACoS** | $20.31\%$ | $16.91\%$ | Improved |

**Diagnostic Breakdown Surfaced by the Workbook:**
- **SKU Attribution (`Anly_SKU_Performance`):** One hero Parent ASIN drove $52\%$ of total profit growth ($+\$335$), while two underperforming Child SKUs leaked $-\$210$ in excess ad spend and storage fees.
- **Early Keyword Warning (`Anly_Keyword_Performance`):** Despite higher storewide sales, two core search terms lost Purchase Share—Brand CTR held steady, while Brand CVR dipped after a competitor introduced a lower-priced bundle.
- **Resulting Focus:** Keep catalog-wide PPC pacing steady, pause wasted spend on the two bleeding Child SKUs, and address listing/offer conversion on the two flagged keywords.

### Core Diagnostic Formula Logic & Modern Excel Stack

#### Diagnostic Calculation Patterns

```excel
Revenue Change = Cur_Revenue - Pri_Revenue
Profit Change  = Cur_Profit - Pri_Profit
Profit Bleeder Rank = RANK(ProfitChange, NegativeChanges, 1)
CTR Gap = BrandCTR - MarketCTR
Keyword Cue = IF(BrandCTR < MarketCTR, "Improve Image / Price", "Improve Listing Conversion")
```

#### Modern Excel Formula Stack by Layer

| Layer | Core Functions Used | Purpose |
| :--- | :--- | :--- |
| **Configuration Layer** | `LET`, `EDATE`, `WEEKNUM`, `TEXT` | Parameter management and standardized weekly/monthly period alignment |
| **Canonical Fact Layer** | `UNIQUE`, `FILTER`, `SORT`, `XLOOKUP`, `MAP`, `LAMBDA`, `SUMIFS` | Field mapping, deduplication, blank-row filtering, Parent ASIN roll-up, and aggregation |
| **Analysis Engine** | `MAP`, `HSTACK`, `SORTBY`, `INDEX`, `RANK` | Multi-period WoW/MoM/YoY variance tables and contribution ranking |
| **Dashboard Layer** | `SORTBY`, `MAP`, `SUMIFS`, `INDEX` | Dynamic KPI scorecards and top gainers/bleeders extraction |

### Built-In Data Validation & Edge-Case Rules

| Field | Validation Rule | Error / Edge-Case Behavior |
| :--- | :--- | :--- |
| `Analysis_Type` | `Weekly` or `Monthly` only | Displays validation message |
| `Current_Period` | Valid reporting period | Prevents stale dashboard refresh |
| `SKU` | Cannot be blank | Automatically excluded from `Fact_Sales` |
| `Parent ASIN` | Must exist in `Config_Param` mapping table | Flagged clearly as `"Unmapped"` |
| `Date` / `Reporting Period` | Valid Excel date or reporting period | Invalid rows safely excluded |
| `Sales Revenue` / `Net Profit` | Numeric (not text) | Safely returns `0` |
| `Search Volume` | Integer $\ge 0$ | Displays validation warning |
| `Purchase Share` | Between $0\%$ and $100\%$ | Displays validation warning |
| `CTR` / `CVR` | Valid percentage | Displays validation warning |
| Duplicate `Date + SKU` | Automatically aggregated | No manual deduplication required |
| Blank Raw Rows | Ignored automatically | Prevents formula breakage or `#REF!` errors |

### Software Compatibility Note

Because the workbook relies on modern Excel dynamic array, lambda, and array-shaping functions (`LET`, `XLOOKUP`, `FILTER`, `UNIQUE`, `SORT`, `SORTBY`, `MAP`, `LAMBDA`, `HSTACK`), **Microsoft 365 (Windows or Mac)** or **Excel 2024** (or Excel for the Web) is required for full automated functionality. Earlier perpetual Excel versions (including Excel 2021) do not natively support `LAMBDA`, `MAP`, or `HSTACK`.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use the tool, you can ask questions, suggest improvements, report issues (including Amazon CSV format changes), or follow product updates through the links below:

- **Questions & workflow fit:** [Ask a question](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest an improvement](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or CSV export change:** [Open the Amazon WBR & SQP issue form](https://github.com/HyVoid/amazon-wbr-sqp-analytics-template/issues/new?template=bug-report.yml) *(include your workbook version, Excel version, report type, affected worksheet, expected vs. actual result, and reproducible steps)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

*Privacy & data handling reminder: Share only the report type, marketplace, and period using a small anonymized or synthetic sample. Do not publish raw workbooks, Seller Central credentials, API keys, buyer PII, supplier COGS sheets, or unredacted financial exports in public GitHub issues or discussions. For browser-based tools, do not infer data storage, transmission, or retention behavior from the user interface alone—check the current implementation before testing and use synthetic data whenever uncertain.*

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [Amazon WBR, SQP & Profitability Analytics Excel Workbook](https://www.theseusworkshop.com/l/vfywnz?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=amazon-business-review-analytics)
- **Browse all toolkits:** [Theseus Workshop](https://www.theseusworkshop.com/)

### Companion Tools

If you are managing unit profitability, landed costs, and cash flow alongside your weekly Amazon business reviews, these adjacent tools cover related e-commerce decisions:

- **[ecommerce-profit-calculator-excel](https://github.com/HyVoid/ecommerce-profit-calculator-excel)** — Reconciles sales payouts, shipping costs, payment fees, and marketplace commissions across channels and currencies to measure true order-level profitability.
- **[landed-cost-calculator-retail-deduction-excel](https://github.com/HyVoid/landed-cost-calculator-retail-deduction-excel)** — Reconciles PO-estimated landed costs against actual freight, duty, FX, drayage, and retailer deductions to expose true SKU-level net margin.
- **[rolling-cashflow-forecast](https://github.com/HyVoid/rolling-cashflow-forecast)** — Forecasts short- and medium-term cash liquidity under changing inventory purchasing, ad spend, and payout assumptions.
- **[shopify-pnl-reconciliation-excel](https://github.com/HyVoid/shopify-pnl-reconciliation-excel)** — Reconciles multi-store Shopify sales exports, SKU-level COGS, allocated multi-currency OPEX, and bank statements into a monthly P&L.
- **[Revenue-Management-Decision-Engine](https://github.com/HyVoid/Revenue-Management-Decision-Engine)** — Governs pricing adjustments using configurable analytical guardrails to prevent unnecessary margin volatility.

---

## License

The files in this repository are licensed under the **Apache License 2.0**.

You are free to use, modify, and distribute repository materials covered by this license in accordance with the terms of the Apache License 2.0. Please retain the original license and attribution notices in any redistribution or derivative work. If packaged Excel deliverables downloaded via external store listings specify additional or separate terms, refer to the license documentation included with that package.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your weekly business reviews clearer, smoother, and more rewarding.
