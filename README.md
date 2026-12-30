<!-- Animated Header for Project Name -->
<p align="center">
  <img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=700&size=38&duration=3000&pause=1000&color=1F4E78&center=true&vCenter=true&width=780&lines=Data+Intelligence+Dashboard+%F0%9F%93%8A;Excel+Final+Project+(PR.+Final);Simple+%E2%80%A2+Clean+%E2%80%A2+Beginner-Friendly+%E2%9C%A8" alt="Data Intelligence Dashboard Typing Animation" />
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white" alt="Excel Badge" />
  <img src="https://img.shields.io/badge/Project-Final%20Submission-blue?style=for-the-badge" alt="Final Project Badge" />
  <img src="https://img.shields.io/badge/Level-Beginner%20Friendly-brightgreen?style=for-the-badge" alt="Beginner Friendly Badge" />
  <img src="https://img.shields.io/badge/Dataset-250%20Orders-orange?style=for-the-badge" alt="Dataset Badge" />
  <img src="https://img.shields.io/badge/Worksheets-9%20Organized%20Tabs-purple?style=for-the-badge" alt="Sheets Badge" />
  <img src="https://img.shields.io/badge/Formulas-100%25%20Universal-success?style=for-the-badge" alt="Universal Formulas Badge" />
</p>

---

## 📑 Table of Contents

1. [About the Project](#-about-the-project)
2. [Video Demo](#-video-demo)
3. [Key Highlights & KPI Snapshot](#-key-highlights--kpi-snapshot)
4. [Complete Workbook Architecture (9 Sheets)](#-complete-workbook-architecture-9-sheets)
5. [Deep Dive: Every Excel Function Used & Why](#-deep-dive-every-excel-function-used--why)
6. [Key Data Insights & Storytelling](#-key-data-insights--storytelling)
7. [Error-Free Design & Beginner-Friendly Decisions](#-error-free-design--beginner-friendly-decisions)
8. [How to Open, Explore & Use This Project](#-how-to-open-explore--use-this-project)
9. [Optional 2-Click Upgrade: Adding Slicers](#-optional-2-click-upgrade-adding-slicers)
10. [Folder & File Information](#-folder--file-information)
11. [Author & Credits](#-author--credits)

---

## 📖 About the Project

The **Data Intelligence Dashboard** (`PR_Final_Project_Completed.xlsx`) is a complete, clean, and beginner-friendly **Microsoft Excel Final Project** designed to turn **250 raw sales transactions** into clear, executive-ready business intelligence.

Just like Project 2 (*Analyser*), this workbook avoids confusing VBA macros and version-locked formulas. Every calculation uses **classic, universal Excel formulas** so that anyone can open the file on Windows, Mac, LibreOffice Calc, or Google Sheets with **zero `#NAME?` errors**, clear visuals, and formulas that are easy to read and explain during a viva or presentation.

---

## 🎥 Video Demo

> **Want to see the Data Intelligence Dashboard in action?** Watch the complete walkthrough below:
>
> 🔗 **Video Demo Link:** [Insert Your Video Demo Link Here](https://drive.google.com/file/d/1kGCpf1fKvHjaWV6KW-lov_12FOqarS4j/view?usp=sharing)
>


---

## 📌 Key Highlights & KPI Snapshot

| Metric | Value | Description |
|---|---|---|
| 💰 **Total Revenue** | **`$229,192`** | Total sales across all 250 transactions |
| 📦 **Total Orders** | **`250`** | Complete order records analyzed |
| 🛍️ **Units Sold** | **`753`** | Total product quantity purchased |
| 🧾 **Avg Order Value** | **`$916.77`** | Average revenue generated per order |
| 👥 **Unique Customers** | **`50`** | Distinct customers tracked & ranked |
| 🏆 **#1 Top Product** | **`Bookshelf`** | Most frequently purchased (**102 units sold**) |

---

## 🗂️ Complete Workbook Architecture (9 Sheets)

Every sheet in **`PR_Final_Project_Completed.xlsx`** is organized logically from executive summary down to raw data and statistical modeling:

| # | Sheet Name | Purpose | Key Elements Included |
|---|---|---|---|
| **1** | **`Dashboard`** 📊 | Executive overview | **5 KPI Cards** + **3 Charts** (Revenue by Region Bar Chart, Revenue by Category Pie Chart, Monthly Revenue Line Chart) + **Key Insights & Data Storytelling** panel arranged in a clean, non-overlapping 2-column grid. |
| **2** | **`Project Instructions`** 📝 | Checklist & mapping | Original instructions preserved alongside a **Completion Checklist** mapping every required task directly to its exact sheet. |
| **3** | **`Raw Data`** 🗃️ | Single source of truth | All **250 original records** untouched, plus required helper columns: `Order_Month`, `Timestamp (NOW)`, `Today (TODAY)`, `Month_End (EOMONTH)`, `Tenure_Months (DATEDIF)`, and `Cust_Abbrev (TEXT)`. |
| **4** | **`Top Customers`** 🏆 | Customer ranking & lookup | Aggregates all **50 unique customers** using `SUMIF`, `COUNTIF`, and `RANK`. Highlights the **Top 10 High-Value Customers** in green with **Conditional Formatting**, plus a side lookup table using **`INDEX()` + `MATCH()`**. |
| **5** | **`Products & Matching`** 🛍️ | Product ranking & list comparison | Ranks all **10 products** by Units Sold (**Bookshelf #1** highlighted in green) and compares **Top 10 Customers** vs. **Laptop Buyers** to extract matching names using `IF(COUNTIF(...))`. |
| **6** | **`Monthly Growth`** 📈 | Time-series trend tracking | Tracks monthly Revenue, Orders, Units Sold, and MoM Growth % (`2024-04` to `2025-04`). Features **green ▲ Up** and **red ▼ Down** arrows (both custom formatting & dedicated `Trend Arrow` column) plus a Line Chart. |
| **7** | **`Sales by Region & Category`** 🌍 | Multi-dimensional breakdown | Dynamic Pivot-style **`Region × Category`** matrix built with `SUMIFS`, plus summary tables for **Region**, **Category**, **Payment Method**, and **Customer Segment**. |
| **8** | **`What-If Analysis`** 💡 | Goal Seek & price scenarios | **Goal Seek Helper:** Enter any target revenue in the **yellow input cell** (default `$250,000`) to see the required price change (`+9.1%`). Includes a **`-10%` to `+20%` Scenario Table** and Bar Chart. |
| **9** | **`Stats & Regression`** 📉 | Statistical modeling | **Descriptive Statistics** for `Quantity`, `Unit Price`, and `Total Amount`, plus **Linear Regression (`Total Amount` vs `Quantity`)** with `SLOPE`, `INTERCEPT`, `RSQ` ($R^2 \approx 21.0\%$), `CORREL` ($+0.4581$), and `STEYX`. |

---

## 🛠️ Deep Dive: Every Excel Function Used & Why

Here is every formula used across the project, where it lives, and *why* it was chosen:

### 1. Aggregation & Conditional Math
| Function | Where It's Used | Why It Was Used |
|---|---|---|
| `SUMIF()` | `Top Customers`, `Monthly Growth`, `Products & Matching` | Sums revenue or units for a single condition (e.g., one customer, one month, or one product). |
| `SUMIFS()` | `Sales by Region & Category` | Sums revenue matching **two conditions at once** (`Region` AND `Category`), creating a live, auto-updating Pivot-style matrix. |
| `COUNTIF()` | `Top Customers`, `Monthly Growth`, `Products & Matching` | Counts orders per customer/month and checks whether a customer appears in both comparison lists. |
| `AVERAGE()`, `MIN()`, `MAX()`, `SUM()`, `COUNT()` | `Dashboard`, `Stats & Regression`, Totals | Powers KPI cards, summary rows, and descriptive statistic ranges. |

### 2. Lookup, Ranking & List Matching
| Function | Where It's Used | Why It Was Used |
|---|---|---|
| `RANK()` | `Top Customers`, `Products & Matching` | Automatically ranks all 50 customers by spend and all 10 products by units sold. |
| `INDEX()` + `MATCH()` | `Top Customers` | Flexible alternative to `VLOOKUP` that pulls the exact Customer ID, Revenue, and Orders for Ranks 1–10 cleanly. |
| `IF(COUNTIF(...))` | `Products & Matching` | Compares **Top 10 Customers** against **Laptop Buyers** to identify and extract matching names automatically. |

### 3. Date, Time & Text Functions
| Function | Where It's Used | Why It Was Used |
|---|---|---|
| `NOW()` | `Raw Data` | Inserts the current dynamic timestamp whenever the workbook recalculates. |
| `TODAY()` | `Raw Data` | Inserts today's current date without the time stamp. |
| `EOMONTH()` | `Raw Data` | Automatically finds the exact last day of each order's month (`Month_End`). |
| `DATEDIF()` | `Raw Data` | Calculates customer/order tenure in complete months (`Tenure_Months`). |
| `TEXT()` | `Raw Data` | Formats dates into sortable `yyyy-mm` (`Order_Month`) and generates clean customer abbreviations (`Cust_Abbrev`). |

### 4. Logic & Error Handling
| Function | Where It's Used | Why It Was Used |
|---|---|---|
| `IF()` | `Monthly Growth`, `Products & Matching` | Powers the readable `Trend Arrow` column (`▲ Up` / `▼ Down` / `— Flat`) and list-matching results. |
| `IFERROR()` | `Stats & Regression` | Keeps sheets clean and prevents `#N/A` or `#DIV/0!` errors from breaking the presentation. |

### 5. Statistics & Linear Regression
| Function | Where It's Used | Why It Was Used |
|---|---|---|
| `MEDIAN()` | `Stats & Regression` | Finds the exact middle value of `Quantity`, `Unit Price`, and `Total Amount` without being skewed by outliers. |
| `STDEV()` & `VAR()` | `Stats & Regression` | Measures data spread and variance using classic universal functions (no `#NAME?` errors). |
| `MODE()` | `Stats & Regression` | Identifies the most frequently occurring value in each numeric column. |
| `SLOPE()` & `INTERCEPT()` | `Stats & Regression` | Builds the linear regression line predicting **`Total Amount`** from **`Quantity`**. |
| `RSQ()` | `Stats & Regression` | Reports **$R^2 \approx 21.0\%$**, showing the proportion of revenue variance explained by order quantity. |
| `CORREL()` | `Stats & Regression` | Reports a positive correlation of **`+0.4581`** between `Quantity` and `Total Amount`. |
| `STEYX()` | `Stats & Regression` | Measures the standard error of the regression prediction. |

---

## 💡 Key Data Insights & Storytelling

- **🏆 Best-Selling Product:** **Bookshelf** leads all 10 products with **102 units sold**.
- **📈 Positive Quantity–Revenue Relationship:** Correlation is **`+0.4581`** ($R^2 \approx 21.0\%$), showing that while higher order quantity raises revenue, **unit price and product mix** also play a major role.
- **🎯 Clear Pricing Target:** Reaching **`$250,000`** in total revenue from the current **`$229,192`** requires approximately a **`+9.1%`** average price increase (modeled dynamically in `What-If Analysis`).
- **📅 Instant Trend Visibility:** Green **▲ Up** and red **▼ Down** arrows on `Monthly Growth` make strong months and dips immediately obvious at a glance.

---

## 🔧 Error-Free Design & Beginner-Friendly Decisions

1. **Universal Excel Formulas:** Uses classic `STDEV`, `VAR`, `INDEX/MATCH`, `SUMIF`, and `SUMIFS` so older and newer Excel versions open the file cleanly with zero `#NAME?` errors.
2. **Double-Safe Growth Arrows:** Combines custom number formatting (`[Green]"▲ "+0.0%;[Red]"▼ "-0.0%;0.0%`) with a dedicated `Trend Arrow` text column (`▲ Up` / `▼ Down`).
3. **Zero-Overlap Dashboard Grid:** Charts and the **Key Insights & Data Storytelling** box are placed in a clean 2-column grid with breathing room so nothing ever hides behind a graph.

---

## 🚀 How to Open, Explore & Use This Project

1. Download **`PR_Final_Project_Completed.xlsx`**.
2. Open it in **Microsoft Excel** (recommended), **LibreOffice Calc**, or **Google Sheets**.
3. Start on the **`Dashboard`** sheet for the visual executive overview.
4. Go to **`What-If Analysis`** and change the **yellow target revenue cell** to watch the required price change recalculate live.
5. Check **`Products & Matching`** to see the ranked product list and overlapping **Top 10 Customers × Laptop Buyers** matches.
6. Explore **`Raw Data`** and **`Stats & Regression`** to inspect every formula up close.

---

## ✨ Optional 2-Click Upgrade: Adding Slicers

Excel slicers and timelines cannot be created programmatically via Python (`openpyxl`). If you want interactive clickable filter buttons for your presentation:
1. Click anywhere inside a summary table (for example, on `Top Customers` or `Sales by Region & Category`).
2. Go to **Insert → Slicer** in Excel and pick **`Region`**, **`Category`**, or **`Order_Month`**.

---

## 📁 Folder & File Information

```text
PR-Final-Project/
├── PR_Final_Project_Completed.xlsx   # Final polished Excel workbook (9 tabs)
└── README.md                         # Complete project documentation
```

---

## 👨‍💻 Author & Credits

<p align="center">
  Made with ❤️, ☕, and Microsoft Excel
</p>

<!-- Animated Footer for Author Name -->
<p align="center">
  <img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=700&size=30&duration=3000&pause=1000&color=27AE60&center=true&vCenter=true&width=680&lines=Created+by+Nihar+Sheladiya+%F0%9F%91%A8%E2%80%8D%F0%9F%92%BB;Project%3A+Data+Intelligence+Dashboard+%F0%9F%93%8A;Thank+You+for+Visiting!+%F0%9F%8C%9F" alt="Nihar Sheladiya Typing Animation" />
</p>
