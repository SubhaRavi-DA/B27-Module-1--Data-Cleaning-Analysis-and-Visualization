# B27-Module-1--Data-Cleaning-Analysis-and-Visualization
## Workbook Architecture

| Sheet Name | Role in Workflow |
| :--- | :--- |
| `Raw Data` | Untouched source dataset preserved for auditability and reproducibility. |
| `Cleaned Data` | Deduplicated, standardized, and column-trimmed working dataset. |
| `Product Data` | Item-level catalog with conditional missing-value imputation (`IF` + `AVERAGEIF`). |
| `Sales Data` | Order-level revenue, cost, discount, Gross Profit (`GP`), and Gross Profit Margin (`GP %`) calculations. |
| `Descriptive Statistics` | Distribution summaries (central tendency, spread, skewness) generated via Excel Analysis ToolPak. |
| `Summary Report (VLOOKUP)` | Consolidated item/order reporting table linking attributes via `VLOOKUP`. |
| `Pivot Tables & Charts` | Multi-dimensional sales, profit/loss, and item performance summaries with slicers and charts. |
| `Dashboard` | Executive visual view combining multiple chart types and interactive filters. |

---

## Data Cleaning & Preparation Decisions

* **Duplicate Removal & Formatting:** Standardized text casing, symbols, and number/date formatting using Find and Replace, then removed duplicate records via **Data > Remove Duplicates** so revenue and quantity totals were not double-counted.
* **Irrelevant Columns:** Audited all fields and removed redundant or out-of-scope columns that did not support pricing, gross profit, or sales analysis.
* **Missing Value Detection (Power Query):** Loaded data into **Power Query** to inspect column quality and flag null/blank values systematically prior to downstream formulas and modeling.
* **Imputing Missing Values (`IF` + `AVERAGEIF`):** In `Product Data`, imputed missing numeric values conditionally using category/product averages rather than zeros:
  ```excel
  =IF(cell="", AVERAGEIF(Range, Criteria, AvgRange), Cell)
  ```
  *Decision rationale:* Preserves sample size and avoids pulling category or item averages downward with artificial zeros.
* **Data Validation & Tab Organization:** Separated raw inputs from processed sheets and applied Excel Data Validation rules where appropriate to keep categories and inputs consistent.

---

## Calculations, Lookup & Statistical Analysis

### 1. Sales & Profitability Formulas (`Sales Data`)
Calculated order-level and margin metrics across transactions:
* **Core Transaction Fields:** `Quantity`, `Unit Price`, `Discount`, and `Total Amount`
* **Gross Profit (`GP`):** `Total Amount - Cost`
* **Gross Profit Margin (`GP %`):** `GP / Total Amount`

*Why both `GP` and `GP %` matter:* High revenue does not guarantee healthy unit economics once discounts and product costs are factored in.

### 2. Descriptive Statistics (`Descriptive Statistics`)
Used Excel's **Data Analysis ToolPak > Descriptive Statistics** on key numeric metrics (including `Total Amount`, `GP`, and `GP %`) to inspect:
* **Central Tendency:** Mean, median, and mode
* **Spread:** Standard deviation and range
* **Shape:** Skewness, helping identify high-variance items, heavy discounting, or outliers

### 3. Consolidated Reporting (`Summary Report (VLOOKUP)`)
Used `VLOOKUP` to pull product and sales attributes into a unified summary view using clean lookup keys across tables.

---

## Visualization & Key Findings

Built **Pivot Tables**, **Slicers**, supporting charts, and a multi-chart **Dashboard** to evaluate sales volume and item-level profit or loss.

### Key Takeaways & Business Decisions
* **High-Revenue vs. High-Margin Items:** Comparing `Total Amount` against `GP` and `GP %` separates cash-flow drivers from high-margin items and highlights products slipping into low or negative margin after discounting.
* **Discount Impact:** Steep discounts can boost unit volume while compressing `GP %`, making item-level margin monitoring essential before launching promotions.
* **Data Hygiene Value:** Detecting gaps in Power Query and imputing via `IF` + `AVERAGEIF` prevented formula errors, skewed summary statistics, and broken `VLOOKUP` or Pivot outputs.

---

## Tools & Excel Features Used

* Microsoft Excel Tables & Data Validation
* Power Query (column quality & missing value inspection)
* `IF`, `AVERAGEIF`, `VLOOKUP`, and arithmetic margin formulas
* Data Analysis ToolPak (Descriptive Statistics)
* Pivot Tables, Slicers, Standard Charts & Interactive Dashboard

---

## Repository Contents
