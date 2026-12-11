# Stock Market Portfolio Tracker & Return Analyzer
![Microsoft Excel](https://img.shields.io/badge/Microsoft_Excel-365-217346?style=flat&logo=microsoftexcel&logoColor=white)
![VBA](https://img.shields.io/badge/VBA-Macro_Enabled-107C41?style=flat&logo=visualbasic&logoColor=white)
![Power Query](https://img.shields.io/badge/Power_Query-ETL-F2C811?style=flat&logo=powerbi&logoColor=black)
![Gemini AI](https://img.shields.io/badge/Gemini_AI-Chatbot-8E75B2?style=flat&logo=googlegemini&logoColor=white)
![Data Analytics](https://img.shields.io/badge/NSE_Stocks-Portfolio_Tracker-0078D4?style=flat)

An interactive **Advanced Excel** project that transforms cleaned historical NSE stock market data into a dynamic portfolio valuation ledger, analytical calculation engine, and executive presentation dashboard.

> **Workbook File:** `Stock_Market_Portfolio_Tracker_2026.xlsm` *(Macro-Enabled with Gemini AI Chatbot)* / `Stock_Market_Portfolio_Tracker_2026.xlsx`  
> **VBA Module:** `Gemini_Chatbot_Module.bas`  
> **Coverage:** 50 NIFTY Stocks × 10 Trading Days (`01-Jan-2026` to `14-Jan-2026` — 500 market records)  
> **Tracked Portfolio:** 12 Equity Holdings across 9 Sectors

---

## Project Screenshots

### Executive Dashboard (`Dashboard`)
![Stock Market Portfolio Tracker Dashboard](Dashboard.png)

### Gemini AI Portfolio Chatbot (`AI_Chatbot`)
![Gemini AI Portfolio Chatbot](Ai_Chatbot.png)

---

## Project Overview

This workbook separates raw historical market data, formula calculations, portfolio holdings, and visual reporting into a structured 4-sheet architecture:

```text
┌──────────────┐     INDEX / MATCH      ┌──────────────────┐     VLOOKUP / IF      ┌───────────────┐
│   Raw_Data   │ ─────────────────────► │   Calculations   │ ────────────────────► │   Portfolio   │
│  (500 rows)  │                        │ (Engine & Pivots)│                       │ (12 Holdings) │
└──────────────┘                        └──────────────────┘                       └───────────────┘
       │                                          │                                        │
       │                                          ▼                                        │
       │                                ┌──────────────────┐                               │
       └──────────────────────────────► │    Dashboard     │ ◄─────────────────────────────┘
                HLOOKUP / Trend         │ (KPIs & Charts)  │       KPIs & Slicers
                                        └──────────────────┘
```

---

## Workbook Architecture

### 1. `Dashboard` (Presentation Layer)
A clean, single-screen executive view designed for live filtering and classroom presentation:
- **Header & Sheet Navigation:** Burnt-orange banner with clickable navigation buttons (`Dashboard`, `Portfolio`, `Calculations`, `Raw_Data`).
- **Interactive Controls (Row 5):**
  - **Valuation Date (`G5`):** Data-validated dropdown (`01-Jan-2026` – `14-Jan-2026`) that updates portfolio valuation across all sheets.
  - **Stock Spotlight (`L5`):** Data-validated dropdown for any of the 12 portfolio holdings.
  - **Spotlight Close (`R5`):** Uses `HLOOKUP` to pull the selected stock's closing price on the chosen valuation date.
- **5 KPI Cards (`F7:T8`):**
  1. **Total Investment** (`₹5,29,592`)
  2. **Current Portfolio Value** (`₹5,32,407`)
  3. **Total Profit / Loss** (`+₹2,815`)
  4. **Overall Return %** (`+0.53%`)
  5. **Best Performer** (Top-returning holding & `%` return, e.g., `+6.75%`)
- **4 Visual Charts:**
  - **Stock-wise Returns (%)** — Horizontal bar chart comparing return percentage across holdings.
  - **Daily Closing Price Trend (Spotlight Stock)** — Line chart with markers tracking the 10-day closing price trajectory of the spotlight stock.
  - **Portfolio Allocation by Sector** — Doughnut chart showing capital distribution across sectors.
  - **Profit vs Loss by Stock (₹)** — Vertical column chart highlighting profitable (green) vs. loss-making (red) positions.
- **3 Interactive Slicers:**
  - Left Sidebar: **Sector** and **Status** (`Profit` / `Loss`)
  - Right Sidebar: **Symbol**

### 2. `Portfolio` (Holdings Ledger)
Tracks 12 equity positions (`COALINDIA`, `ICICIBANK`, `HINDALCO`, `BEL`, `SBIN`, `TITAN`, `INFY`, `SUNPHARMA`, `NTPC`, `TCS`, `RELIANCE`, `MARUTI`) in `A4:M17`:
- **Inputs:** `Symbol`, `Buy_Date`, `Qty`
- **Automated Lookups:** `Company_Name`, `Sector`, `Buy_Price`, `Current_Price`
- **Calculated Metrics:** `Invested_Value`, `Current_Value`, `Net_PnL`, `Return_%`, `Weight_%`, `Status` (`Profit` / `Loss`)
- **Totals Row (`Row 17`):** `530` total shares, `₹5,29,592.15` invested, `₹5,32,407.25` current value, `+₹2,815.10` net P&L, `+0.53%` overall return (`Net Profit`).

### 3. `Calculations` (Analytical Engine)
Houses all intermediate aggregations and staging tables so `Dashboard` stays clutter-free:
- **NIFTY 50 Market Snapshot (`A6:I56`):** Dynamic `Jan_01_Open`, `Active_Close_Price`, `Day_High`, `Day_Low`, `Period_Return_%`, and `Trend_Signal` (`Gainer` / `Loser`) for all 50 stocks.
- **Valid Trading Dates List (`K5:K15`):** Source range for the `Valuation Date` dropdown.
- **Horizontal Spotlight Daily Matrix (`M5:W11`):** Organizes `Open`, `High`, `Low`, `Close`, and `Daily_Change_%` horizontally by date to power `HLOOKUP`.
- **Sector Allocation & Return Summary (`M13:S24`):** Uses `COUNTIFS` and `SUMIFS` across all 9 portfolio sectors.
- **Profit vs Loss Summary (`M26:R30`):** Aggregates counts and rupee totals for profitable (`5` stocks, `+₹7,901.60`) vs. loss-making (`7` stocks, `-₹5,086.50`) holdings.
- **Spotlight 10-Day Price Trend (`M32:R43`):** Chart-ready vertical staging table powered by `HLOOKUP`.
- **PivotTable Staging (`M46+`):** PivotTables connected to the Dashboard Slicers and PivotCharts.

### 4. `Raw_Data` (Cleaned Data Source)
Preserves all **500 cleaned Power Query rows** (`A4:K504`) without altering original market values:
- `Lookup_Key` *(Formula: `=C5&"_"&TEXT(B5,"dd-mm-yyyy")`)*
- `Trade_Date`, `Symbol`, `Open`, `High`, `Low`, `Close`, `Prev_Close`
- `Daily_Change_%` *(Formula: `=(G5-H5)/H5`)*
- `Volume`, `Turnover`

### 5. `AI_Chatbot` (Gemini Portfolio Assistant)
An in-Excel AI analyst interface styled in the same burnt-orange & white theme:
- **Inputs:** `B3` (`API Key`), `B4` (`Model`, default `gemini-2.5-flash`), `B6` (`Your Question`, with a Data Validation dropdown linked to 8 sample questions in `H10:H17`).
- **Action Buttons (Row 7):** `Ask Gemini` (`AskGemini`), `Summarise Portfolio` (`SummarisePortfolio`), and `Clear` (`ClearChat`).
- **Output (`B9:F20`):** Displays concise plain-text answers grounded strictly in your live `Dashboard`, `Portfolio`, and `Calculations` data.

### 6. `Chat_Log` (Conversation History)
Automatically records every question and Gemini answer with timestamp (`Time`, `Question`, `Answer`) starting at Row 5.

---

## Gemini Chatbot Setup (Windows Excel)

1. Open `Stock_Market_Portfolio_Tracker_2026.xlsm` in **Windows Microsoft Excel** and click **Enable Content** if prompted.
2. Import the VBA module once (required if Excel Trust Center blocks automated VBA import):
   - Press `Alt + F11` to open the VBA Editor.
   - Click **File → Import File...** and select `Gemini_Chatbot_Module.bas`.
   - Press `Ctrl + S` to save the `.xlsm` workbook and close the VBA Editor.
3. Get a free Gemini API key from `https://aistudio.google.com/apikey` and paste it into **`AI_Chatbot!B3`** *(delete the key from `B3` before sharing the workbook)*.
4. Pick a sample question from **`B6`** (or type your own) and click **Ask Gemini** or **Summarise Portfolio**. View saved history in **`Chat_Log`**.

---

## Core Excel Formulas Used

| Formula | Where Used | Purpose |
| :--- | :--- | :--- |
| `=C5&"_"&TEXT(B5,"dd-mm-yyyy")` | `Raw_Data!A5:A504` | Creates a unique `Symbol_Date` composite lookup key. |
| `=(G5-H5)/H5` | `Raw_Data!I5:I504` | Calculates single-day percentage price change from `Prev_Close` to `Close`. |
| `=VLOOKUP(A5,Calculations!$A$7:$I$56,2,FALSE)` | `Portfolio!B5:C16`, `G5:G16` | Retrieves `Company_Name`, `Sector`, and `Current_Price` from the 50-stock snapshot. |
| `=INDEX(Raw_Data!$G$5:$G$504,MATCH(A5&"_"&TEXT(D5,"dd-mm-yyyy"),Raw_Data!$A$5:$A$504,0))` | `Portfolio!F5:F16` | Fetches exact historical `Close` price on each holding's `Buy_Date`. |
| `=HLOOKUP($G$5,Calculations!$N$6:$W$11,5,FALSE)` | `Dashboard!R5`, `Calculations!N34:R43` | Looks up Spotlight stock metrics horizontally across trading dates. |
| `=IF(J5>=0,"Profit","Loss")` | `Portfolio!M5:M16`, `Calculations!I7:I56` | Classifies holdings as `Profit`/`Loss` and market stocks as `Gainer`/`Loser`. |
| `=IFERROR(L7/F7,0)` | `Dashboard!O7`, `Portfolio!K17` | Guards percentage return divisions against `#DIV/0!` or lookup errors. |
| `=SUMIFS(...)` & `=COUNTIFS(...)` | `Calculations!N15:Q23`, `N28:Q29` | Computes Sector-wise and Profit-vs-Loss totals and stock counts dynamically. |
| `=MAX(...)` | `Dashboard!R8` | Identifies the highest portfolio return percentage (`+6.75%`). |

---

## Formatting & Visual Design

- **Color Palette:** Warm terracotta/burnt-orange headers (`#94360C`, `#C65911`) paired with crisp white cards (`#FFFFFF`) on a neutral canvas (`#F4F2F0`).
- **Conditional Formatting:**
  - Profitable P&L, positive returns, `"Profit"`, and `"Gainer"` cells highlight in **Green**.
  - Loss-making P&L, negative returns, `"Loss"`, and `"Loser"` cells highlight in **Red**.
- **Number Formats:** Indian Rupee currency (`₹#,##0.00` / `+₹#,##0;-₹#,##0;₹0`), signed percentages (`+0.00%;-0.00%;0.00%`), and clean date formatting (`dd-mmm-yyyy`).

---

## How to Use

1. Open `Stock_Market_Portfolio_Tracker_2026.xlsx` in **Microsoft Excel** (2016 or later / Microsoft 365).
2. On the **`Dashboard`** sheet:
   - Use the **Stock Spotlight** dropdown (`L5`) to inspect any holding's 10-day closing price trend and `HLOOKUP` close price.
   - Use the **Valuation Date** dropdown (`G5`) to re-value the entire portfolio as of any trading day from `01-Jan-2026` to `14-Jan-2026` (click **Data → Refresh All** afterward so PivotTables and Slicers reflect the updated date).
   - Click any item in the **Sector**, **Status**, or **Symbol** slicers to filter the PivotCharts; click the clear-filter icon on a slicer to reset.
3. To add or update holdings, edit `Symbol`, `Buy_Date`, or `Qty` on the **`Portfolio`** sheet—all lookup, P&L, and summary formulas update automatically.
4. To refresh market data from Power Query, update **`Raw_Data`** without removing the `Lookup_Key` (`Col A`) and `Daily_Change_%` (`Col I`) formula columns.

---

## Requirements

- **Software:** Microsoft Excel 2016 / 2019 / 2021 or Microsoft 365 (for full Slicer, PivotChart, and Power Query support)
- **Data Cleaning:** Pre-cleaned in Power Query (blank rows and duplicate records removed)
###
