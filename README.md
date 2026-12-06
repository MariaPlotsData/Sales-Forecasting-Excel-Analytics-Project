# 📊 Week 1: Sales Pipeline & Excel Functions Practice (HLP Manufacturing Inc.)

**Program:** Job Ready Data Analyst Bootcamp — Brave Analytics (Week 1: Excel & Prompt Engineering)  
**Skills Practiced:** Data Cleaning & Text Parsing (`LEFT`, `FIND`, `CONCAT`), Lookup & Conditional Logic (`IFS`, `IF`, `INDEX/MATCH`), Conditional Aggregation (`SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTA`)  
**Dataset:** HLP Manufacturing Inc. — 2025 Sales Forecast Worksheet (23 Enterprise Accounts, $3,659,150 Pipeline)

---

## 👋 About This Project (My Learning Context)

As an engineering professional transitioning into Data Analytics, this repository documents my **Week 1 hands-on exercise** from the Brave Analytics Bootcamp. 

The goal of this module was straightforward: take a raw sales forecast table for **HLP Manufacturing Inc.** and use foundational Excel functions to clean text fields, map category codes, evaluate deal targets, and answer 8 business summary questions.

---

## 📈 Summary of Findings (From the Completed Worksheet)

<img width="4722" height="2230" alt="Excel Sales Analysis_Preview" src="https://github.com/user-attachments/assets/abac3b86-d5c1-4c41-af5d-d2a84ce52e28" />

📥 **Download Native Excel Workbook:** [HLP_Manufacturing_2025_Sales_Forecast.xlsx](./HLP_Manufacturing_2025_Sales_Forecast.xlsx)

After populating the missing columns and summary tables, the 2025 pipeline breaks down as follows:

| Metric | Result | Notes from the Data |
| :--- | :--- | :--- |
| **Total Target Customers** | **23 Accounts** | Managed evenly across 5 sales agents (4–5 accounts each) |
| **Total 2025 Sales Forecast** | **$3,659,150** | Ranges from **$140,000** (lowest) to **$180,000** (highest) |
| **Baseline Target Attainment** | **86.96% (20 / 23)** | 20 accounts met or exceeded the **$146,000** baseline target |
| **Top Region by Volume** | **US ($1,246,950)** | 34.1% of total forecast across 8 accounts |
| **Peak Forecast Quarter** | **Q3 ($955,500)** | Steady climb from Q1 ($932.7K) to Q2 ($947.0K) to Q3 ($955.5K), tapering in Q4 ($824.0K) |

### Regional & Quarterly Breakdown
* **By Region:** US (`$1,246,950`), EMEA (`$1,001,500`), APSA (`$962,700`), Canada (`$448,000`)
* **By Quarter:** Q1 (`$932,700`), Q2 (`$946,950`), Q3 (`$955,500`), Q4 (`$824,000`)

---

## 🔍 Beyond the Formulas: An Operations & Supply Chain Perspective

Even though this exercise focused purely on Excel mechanics rather than company strategy, my background in engineering operations made me curious about **what happens behind a manufacturing sales forecast once deals close**:

1. **Separating Physical Goods from Services (`Category Code`):**  
   While the table tracks 7 categories (*Consulting, Mixture, Products, Prof. services, Services, Support, Training*), **9 of the 23 accounts ($1,429,200 or 39.1%)** involve **Products** (`PR`) or **Mixture** (`M`) deals. Unlike pure consulting or training, those deals require physical inventory, production scheduling, and freight capacity.
2. **Spotting Q4 Fulfilment Timing:**  
   Even though Q4 has the lowest total dollar forecast (`$824,000`), **3 of the 4 pure `Products` deals** (*Contoso Pharmaceuticals* in October, *Consolidated Messenger* in November, and *Tailspin Toys* in November) are scheduled to close back-to-back in Q4 across EMEA and APSA—a useful early signal for procurement and logistics teams to check lead times ahead of year-end.
3. **Why Clean Master Data Matters:**  
   Splitting compound fields like `"US - Northeast"` into clean regional codes (`US`) and standardizing `Category Code` lookups may seem like basic Excel steps, but in real operations, clean regional and product groupings are what allow downstream teams to roll up demand accurately.

---

## 🛠️ Excel Formulas & Techniques Applied

1. **Text Parsing & Standardization:**
   * Extracted macro-regions (`US`, `EMEA`, `APSA`, `Canada`) from territory strings: `=LEFT(E7,FIND(" ",E7)-1)`
   * Combined split first and last names into a single agent field: `=CONCAT(C7," ",D7)`
2. **Conditional Logic & Target Validation:**
   * Categorized deal share of total pipeline (`Low` < 4.0%, `Medium` 4.0%–4.5%, `High` > 4.5%): `=IFS(I7<0.04,"Low",I7<=0.045,"Medium",I7>0.045,"High")`
   * Checked whether each forecast met the `$146,000` baseline target: `=IF(G7>=$K$3,"YES","NO")`
3. **Conditional Aggregation (`SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTA`):**
   * Counted total accounts (`COUNTA`), deals per agent (`COUNTIF`), regional totals (`SUMIF`), agent-by-category combinations (`SUMIFS`), and quarterly rollups (`Q1`–`Q4`).

---

## 🎯 Key Takeaways from Week 1

* **Accuracy before visualization:** Small details—like locking cell references (`$G$7:$G$29`) and keeping threshold numbers consistent (`$146,000`)—prevent silent errors in summary tables.
* **Every dataset has an operational story:** Even a beginner formula worksheet can reveal useful questions about product mix, regional concentration, and timing when viewed through a supply chain and operations lens.
