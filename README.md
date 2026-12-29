# Shopify Dual-Store P&L Analysis & Financial Reconciliation Excel Template (Bundle COGS, Multi-Currency OPEX & Bank/Wise Matching)

<img width="1920" height="790" alt="image" src="https://github.com/user-attachments/assets/838d93dd-8e60-48e3-ba3b-24747fcb717f" />

A **Shopify Dual-Store P&L Analysis and Financial Reconciliation Excel Template (`.xlsx`)** built for multi-store Shopify operators, e-commerce bookkeepers, and Fractional CFOs. It transforms fragmented **Shopify product-level sales CSV exports**, **SKU and Bundle Bill of Materials (BOM) landed costs**, **multi-currency operating expenses (`USD`, `EUR`, `AED`)**, and **bank or Wise statement CSVs** into a traceable, side-by-side monthly management P&L and exception audit—without macros or enterprise ERP overhead.

**Try the workflow:** [Open the Interactive Browser Trial Experience](https://hyvoid.github.io/shopify-Financial-Reconciliation/). Explore a representative dual-store P&L and reconciliation workflow in your browser with pre-loaded sample data. This browser trial demonstrates the problem-solving logic; it does not include the full seven-worksheet Excel architecture, permanent SKU and Bundle BOM master maintenance, full Wise/bank CSV matching, or offline month-end archiving.

**Use the Excel workbench:** [Get the Shopify Dual-Store P&L & Financial Reconciliation Excel Workbook (`.xlsx`)](https://theseusworkshop.com/l/wtrch?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=shopify-Financial-Reconciliation). Run repeatable month-end close reconciliations locally on your own Shopify exports and bank statements, customize store FX rates and shared OPEX splits, and retain permanent offline financial records.

---

## Browser Demo vs. Excel Workbook at a Glance

The **Browser Demo** (hosted via GitHub Pages) is a lightweight trial experience designed to show how dual-store margin calculations, Bundle COGS rollups, and reconciliation checks work before you adopt the spreadsheet. The **Excel Workbook (`.xlsx`)** is the complete offline operational tool structured across seven modular worksheets (`01_Control_Settings` through `07_Monthly_Review`).

| Capability / Component | Browser Demo (Trial Experience) | Excel Workbook (`.xlsx`) |
| :--- | :---: | :---: |
| **Best For** | Exploring the dual-store P&L and reconciliation logic on sample data | Running recurring monthly bookkeeping closes, Bundle costing, and bank/Wise audits on real store data |
| **Access & Format** | Free browser walkthrough (no installation or signup required) | Local Microsoft Excel `.xlsx` workbook (available via [Theseus Workshop](https://theseusworkshop.com/l/wtrch?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=shopify-Financial-Reconciliation)) |
| **Privacy & Offline Use** | Runs in a web browser; use synthetic test figures only | Runs fully offline on your local computer; sales exports, unit costs, and bank statements stay in your own files |
| **Save & Month-End Archiving** | Session-based trial only | Save dated local monthly snapshots and roll baseline P&L comparisons forward every cycle |
| **Sales-to-Platform Reconciliation** | Representative preview | Dedicated `02_Shopify_Sales_Import` cross-checking raw SKU CSV totals against official Shopify monthly summaries |
| **SKU & Bundle BOM Cost Rollup** | Simplified illustration | Dedicated `03_Product_Cost_Master` dynamically summing child component costs per Bundle with missing-cost flags |
| **Multi-Currency OPEX & Shared Splits** | Representative calculation | Dedicated `04_Expense_FX_Input` converting `USD`/`EUR`/`AED` expenses at locked rates and splitting shared overhead (e.g., 60%/40%) |
| **Bank & Wise Statement Matching** | — or limited preview | Dedicated `05_Bank_Wise_Recon` matching statement CSVs against expense IDs to surface unmatched withdrawals, duplicates, and variances |
| **Dual-Store P&L & MoM Variance** | Basic summary view | Full `06_PL_Calculation` and `07_Monthly_Review` with MoM profit/margin shifts and dynamic unresolved-exception lists |
| **Formula Transparency & Macro-Free Design** | Fixed web interface | Inspectable native Excel dynamic-array formulas (`XLOOKUP`, `XMATCH`, `SUMIFS`, `COUNTIFS`, `FILTER`); zero VBA macros |

*Note: Current pricing, licensing, and delivery details for the Excel workbook are listed on the [official product page](https://theseusworkshop.com/l/wtrch?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=shopify-Financial-Reconciliation).*

---

## What It Helps You Track

Two Shopify storefronts can look healthy inside Shopify Analytics while unmapped bundle costs, unallocated shared overhead, and unrecorded Wise/bank charges silently erode real net profit. This workbook resolves six recurring multi-store e-commerce bookkeeping challenges:

| User Question / E-Commerce Pain Point | What the Workbook Handles | Result or Decision Supported |
| :--- | :--- | :--- |
| **Can I trust that our product CSV exports match Shopify's monthly totals?** | Cross-checks imported SKU-level sales totals against official Shopify monthly summaries in `02_Shopify_Sales_Import` against your configured tolerance threshold. | Flags truncated exports, omitted rows, or cutoff mismatches before revenue enters the P&L. |
| **What is the real landed COGS of our promotional bundles and multipacks?** | Maps every Bundle SKU to its underlying child SKUs and quantities in `03_Product_Cost_Master`, dynamically summing component landed costs. | Prevents unmapped `$0` bundle costs from inflating gross margins and distorting ROAS/CPA ad targets. |
| **Which storefront is genuinely profitable after shared overhead and FX?** | Normalizes `USD`, `EUR`, and `AED` expenses at centralized reporting rates in `04_Expense_FX_Input` and splits shared OPEX by configurable ratios (e.g., 60% / 40%). | Delivers apples-to-apples store unit economics (revenue, COGS, gross profit, allocated OPEX, net margin, profit per order) in `06_PL_Calculation`. |
| **Are forgotten SaaS renewals, ad bills, or Wise fees missing from our ledger?** | Reconciles declared expenses against corporate bank and Wise CSV transaction logs in `05_Bank_Wise_Recon` using transaction reference IDs. | Exposes unmatched cash outflows, amount variances beyond tolerance, and duplicate transaction IDs for documented disposition. |
| **Is margin compression or fulfillment cost creep building month over month?** | Compares the current reporting month against the prior baseline month in `06_PL_Calculation` with configurable margin warning triggers. | Surfaces MoM profit shifts, expense spikes, and net margin drops early inside `07_Monthly_Review`. |
| **How do we confirm all data checks passed before sharing monthly numbers?** | Feeds period, sales, SKU/BOM cost, FX, OPEX split, and bank reconciliation status into the **Global Validation Status Panel** in `01_Control_Settings`. | Gives founders and finance managers a single pre-review gate before relying on executive P&L figures. |

---

## Quick Start Workflow

The workbook is built as a repeatable **month-end close workflow** across four stages:

### Step 1: Configure Reporting Period, FX Rates & Thresholds (`01_Control_Settings`)
Set your **reporting month**, **comparison baseline month**, **store base currencies** (e.g., `USD` and `EUR`), **monthly reporting FX conversion rates**, **shared OPEX allocation split** (illustrative default: 60% / 40%), **reconciliation tolerance threshold** (illustrative default: `5.00`), and **net profit margin warning triggers**.

### Step 2: Import Shopify Sales, Cost Master, Expenses & Bank/Wise CSVs (`02` through `05`)
Populate the four standardized operational input sheets:
1. **`02_Shopify_Sales_Import`:** Enter official Shopify monthly summary totals and paste product-level sales CSV exports for both storefronts.
2. **`03_Product_Cost_Master`:** Maintain individual SKU landed unit costs and Bundle Bill of Materials (BOM) component mappings.
3. **`04_Expense_FX_Input`:** Record operating expenses (marketing, SaaS, 3PL, payroll) in original billing currencies (`USD`, `EUR`, `AED`), tagged as store-specific or shared.
4. **`05_Bank_Wise_Recon`:** Import monthly corporate bank and Wise multi-currency statement CSVs while preserving transaction reference IDs.

### Step 3: Clear Validation Alerts & Unmatched Bank Items (`01_Control_Settings` & `05_Bank_Wise_Recon`)
Inspect the **Global Validation Status Panel** in `01_Control_Settings` before reviewing profit totals. Resolve any flagged items—such as sales-export variances, newly launched unmapped SKUs, missing Bundle component costs, invalid OPEX categories, or unmatched bank/Wise withdrawals (recording audit dispositions for valid non-expense items like internal transfers).

### Step 4: Review Dual-Store P&L, MoM Variance & Archive Monthly (`06_PL_Calculation` & `07_Monthly_Review`)
Inspect side-by-side store P&L statements and MoM variance tables in `06_PL_Calculation`, then review executive KPIs and any remaining open reconciliation items in `07_Monthly_Review`. Save a dated local archive of the workbook alongside your raw CSV exports to preserve a clean audit trail.

> **Browser Demo vs. Full Excel Scope:** You can preview the dual-store P&L layout and core logic with sample inputs in the [Interactive Browser Trial Experience](https://hyvoid.github.io/shopify-Financial-Reconciliation/). Importing your own Shopify and Wise/bank CSVs, maintaining permanent SKU and Bundle BOM tables, documenting reconciliation dispositions, and archiving monthly closes require the [Excel Workbook (`.xlsx`)](https://theseusworkshop.com/l/wtrch?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=shopify-Financial-Reconciliation).

---

## The Business Logic & Methodology

### The Industry Logic Behind Multi-Store Shopify Profitability (and 4 Costly Blind Spots)

> **Core Principle:** Storefront dashboards measure gross order flow, and bank balances measure cash timing—neither shows true store profitability. Reliable e-commerce P&L decisions require **reconciled sales totals**, **component-level Bundle COGS**, **FX-normalized shared OPEX splits**, and **bank-verified expense completeness** inside one controlled monthly close.

Multi-store Shopify operators routinely run into four financial illusions when relying on native platform reports or manual expense trackers:

#### 1. The "Fake High Margin" Blind Spot (Unmapped Bundle & Multipack COGS)
* **What happens in practice:** A brand sells a promotional 3-pack bundle on Shopify for USD 60.00. Shopify records the full revenue, but the bundle SKU carries no mapped unit cost—showing `$0.00` COGS and an apparent $100\%$ gross margin instead of the actual component cost of USD 30.00 (USD 18.00 + USD 12.00 = $50\%$ gross margin).
* **Why the common approach fails:** Static SKU tables treat bundles as standalone items rather than assemblies of physical warehouse SKUs.
* **The consequence:** Marketing teams set acquisition targets (CPA/ROAS) assuming USD 60.00 in gross margin—for example, spending USD 40.00 to acquire a customer on an order that only generates USD 30.00 in gross profit, losing USD 10.00 in cash on every sale.
* **How this workbook addresses it:** `03_Product_Cost_Master` applies a **Bundle Bill of Materials (BOM)** rollup that sums component quantities times unit landed costs automatically and raises a validation flag in `01_Control_Settings` if any active SKU or bundle component lacks a valid cost.

#### 2. The "Star Store vs. Subsidized Store" Blind Spot (Shared Overhead & Currency Distortion)
* **What happens in practice:** A brand runs an International store in `USD` and a European store in `EUR`, paying USD 2,000/month for Klaviyo, Shopify apps, and creative retainers on a US corporate card. All shared overhead is booked against the International store, while mixed-currency expenses are copied without locked monthly exchange rates.
* **Why the common approach fails:** One storefront absorbs $100\%$ of shared infrastructure while the secondary storefront appears artificially profitable, and inconsistent FX rates introduce noise into margin comparisons.
* **The consequence:** Leadership allocates inventory and ad budgets toward the subsidized storefront while starving the store that is actually carrying shared overhead.
* **How this workbook addresses it:** `04_Expense_FX_Input` converts all `USD`, `EUR`, and `AED` expenses using centralized monthly reporting FX rates from `01_Control_Settings` and allocates tagged shared expenses across stores using explicit split percentages (validated to total $100\%$).

#### 3. The "Clean Ledger, Missing Cash" Blind Spot (Unreconciled Bank & Wise Outflows)
* **What happens in practice:** An operator types vendor invoices into an expense tab, checks that every row has a category, and distributes the monthly P&L—missing an auto-renewed annual SaaS charge, an ad-platform threshold bill, and Wise international transfer fees that cleared the bank account.
* **Why the common approach fails:** Internal spreadsheet checks can only validate rows that were entered; they cannot detect real cash outflows that were forgotten.
* **The consequence:** Reported net profit looks healthy while cash quietly drains out of the operating account.
* **How this workbook addresses it:** `05_Bank_Wise_Recon` forces a transaction-level cross-check between declared expenses and raw Bank/Wise statement CSVs, dynamically filtering unmatched withdrawals, amount variances above tolerance, and duplicate IDs onto `07_Monthly_Review` until each item receives a documented disposition.

#### 4. The "Truncated Export" Blind Spot (CSV Totals Drifting From Platform Summaries)
* **What happens in practice:** An analyst exports a product-level Shopify CSV and builds the monthly P&L without confirming it equals Shopify's official monthly sales summary.
* **Why the common approach fails:** Timezone cutoffs, omitted order rows, partial refunds, or incomplete store exports silently drop revenue from SKU-level CSVs while formulas still compute cleanly without Excel errors.
* **The consequence:** Inventory, gross margin, and MoM variance reviews rely on an incomplete revenue base.
* **How this workbook addresses it:** `02_Shopify_Sales_Import` compares aggregated SKU-level CSV revenue directly against entered official Shopify monthly summary totals and triggers an alert whenever the discrepancy exceeds the configured tolerance threshold.

### Why Understanding Dual-Store P&L Reconciliation Is Easy — But Applying It Yourself Breaks Down

The individual accounting concepts—gross margin, shared-cost splitting, and bank matching—are easy to explain. Executing all of them consistently every month-end in a homemade spreadsheet breaks down because six operational variables interact simultaneously:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Bundle BOM Component Rollups** | Updating a single component's landed cost forces manual recalculation of every multipack or seasonal kit that includes it, leaving stale bundle margins behind. | Links component unit costs in `03_Product_Cost_Master` dynamically to Bundle rows via `SUMIFS` and dynamic spill ranges (`#`). |
| **Cross-Period Cutoff Contamination** | Pasting a CSV containing carryover dates from the prior or following month silently inflates monthly revenue or expense sums. | Locks active reporting and baseline periods centrally in `01_Control_Settings` and validates imported transaction dates against the selected period. |
| **Multi-Currency Expense Normalization** | Summing `USD`, `EUR`, and `AED` rows with scattered cell-level FX multipliers creates silent formula inconsistencies across tabs. | Centralizes ISO currency validation and locked monthly reporting FX rates in `01_Control_Settings`, applied uniformly across `04_Expense_FX_Input` and `05_Bank_Wise_Recon`. |
| **Shared OPEX Ratio Governance** | Ad-hoc store splits occasionally total $90\%$ or $110\%$, silently omitting or double-counting corporate overhead. | Enforces configurable shared allocation ratios in `01_Control_Settings` and validates that store split percentages sum to $100\%$. |
| **Bank/Wise ID Matching & Duplicate Detection** | Re-pasting overlapping bank export date ranges duplicates expenses, while manual tick-marking misses subtle FX settlement differences. | Uses `XLOOKUP`, `XMATCH`, `COUNTIFS`, and `ABS` tolerance checks in `05_Bank_Wise_Recon` to flag unmatched lines, duplicate IDs, and variances automatically. |
| **Formula Maintenance Across Monthly Closes** | Rebuilding `VLOOKUP` ranges and manually filtering exception tabs every month introduces `#REF!` errors and slows down close reviews. | Uses dynamic-array `FILTER` outputs and structured seven-sheet separation so monthly refreshes require pasting new CSVs rather than rebuilding logic. |

### Everyday DIY Spreadsheets vs. This Workbook

Experienced bookkeepers can build custom e-commerce close sheets from scratch given enough time. The practical difference is repeatability, audit traceability, and pre-review error control across every month-end cycle:

| Real-World Challenge | Common DIY / Standard Shopify Report Approach | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Shopify CSV Completeness** | Accepts product-level CSV sums at face value without checking against Shopify monthly summaries. | Reconciles imported SKU sales directly against official platform summaries inside `02_Shopify_Sales_Import` against a set tolerance. |
| **Bundle & Multipack COGS** | Leaves bundles at `$0` or updates costs manually whenever component prices change. | Rolls up Bundle COGS dynamically from component BOM mappings in `03_Product_Cost_Master` and flags missing costs centrally. |
| **Dual-Store FX & Shared Overhead** | Books shared SaaS and agency bills to whichever store paid the card, mixing currencies across tabs. | Normalizes `USD`/`EUR`/`AED` expenses at locked monthly rates and allocates shared OPEX cleanly across both stores. |
| **Bank & Wise Audit Trail** | Relies on manually typed expense lists that miss auto-renewed SaaS charges and transfer fees. | Matches raw bank and Wise statement lines against expense IDs in `05_Bank_Wise_Recon` and surfaces open exceptions on `07_Monthly_Review`—while leaving final accounting dispositions and CPA tax sign-offs under user control. |

---

## Who Uses It & Supported Scenarios

### Intended Users
* **Multi-Store Shopify & Shopify Plus Brand Owners:** Manage two regional storefronts (e.g., International in `USD` and Europe in `EUR`) with consolidated unit economics and fair shared-overhead allocation.
* **E-Commerce Fractional CFOs & Finance Managers:** Deliver a standardized monthly management P&L, MoM variance summary, and exception review package for founders or investors.
* **Cross-Border E-Commerce Bookkeepers & Accountants:** Reconcile Shopify CSV exports, multi-currency expenses, and Wise/bank payouts before closing the general ledger in Xero or QuickBooks.
* **DTC Operations & Merchandising Managers:** Audit true SKU and Bundle BOM landed margins before setting paid acquisition ROAS/CPA targets.
* **Hands-On Solo Founders & Analysts:** Run a transparent, macro-free Excel dynamic-array financial model locally without recurring accounting-connector subscriptions.

### Supported Scenarios
* **Monthly Dual-Store Close & Executive Review:** Turning raw monthly Shopify product CSVs, expense logs, and bank/Wise statements into side-by-side store P&Ls and MoM variance reports.
* **Promotional Bundle & Kit Margin Audits:** Verifying true gross margin on multipacks and seasonal kits whenever supplier landed costs change.
* **Wise & Corporate Card Leak Detection:** Identifying forgotten SaaS renewals, FX transfer fees, or duplicate transaction postings before closing the month.
* **Cross-Border Regional Capital Allocation:** Comparing International (`USD`) vs. European (`EUR`) store net profitability on a consistent FX and shared-OPEX basis.

### Scope Boundaries & Limitations
This workbook is an **offline monthly management P&L and financial reconciliation tool** for dual-store Shopify operations. Out of the box, it is **not** intended as:
* A statutory general ledger (GL), tax filing system (VAT/GST/sales tax), certified public accounting (CPA) audit substitute, or formal GAAP/IFRS inventory valuation sub-ledger.
* A live Shopify API, Wise API, or bank-feed automated ETL sync platform (monthly CSVs are imported manually into the designated tabs).
* A real-time cash-flow forecasting tool covering future 12-week liquidity commitments *(for forward 12-week cash forecasting, see [shopify-cash-flow-forecast-excel-toolkit](https://github.com/HyVoid/shopify-cash-flow-forecast-excel-toolkit) under Companion Tools below)*.
* **Excel Compatibility:** Requires **Microsoft 365** or **Excel 2021+ / Excel 2024** (desktop or web) supporting dynamic-array formulas (`XLOOKUP`, `XMATCH`, `FILTER`, `#` spill operator). Legacy Excel 2016 and Excel 2019 are not compatible.

---

## Technical Details

<details>
<summary><strong>For technical reviewers, financial modelers, Excel practitioners, and collaborators</strong></summary>

### Workbook Architecture (7-Sheet Modular Design)

The Excel workbook organizes seven worksheets across four operational layers (Control, Input, Reconciliation/Calculation, and Executive Output):

| Operational Layer | Worksheet Tab Name | Core Accounting & Data Responsibility |
| :--- | :--- | :--- |
| **1. Control & Validation** | `01_Control_Settings` | Reporting periods, base currencies, locked FX rates, shared OPEX allocation ratios, variance tolerances, margin alert triggers, and global validation status panel. |
| **2. Sales Data Input** | `02_Shopify_Sales_Import` | Official Shopify monthly summary inputs, raw SKU-level CSV imports, SKU normalization, and top-down platform sales reconciliation. |
| **3. Product Cost Master** | `03_Product_Cost_Master` | Individual SKU landed unit costs, Bundle Bills of Materials (BOM), dynamic Bundle COGS rollups, and missing-cost validation. |
| **4. Multi-Currency OPEX** | `04_Expense_FX_Input` | Operating expense categorization, multi-currency FX conversion (`USD`/`EUR`/`AED`), store-specific vs. shared cost rules, and input validation. |
| **5. Bank & Wise Audit** | `05_Bank_Wise_Recon` | Corporate bank and Wise CSV statement imports, automated expense ID matching, discrepancy/duplicate flagging, and manual audit disposition logs. |
| **6. P&L Engine** | `06_PL_Calculation` | Automated dual-store Profit & Loss statements, gross/net margin metrics, average profit per order, MoM variance calculations, and margin alerts. |
| **7. Executive Output** | `07_Monthly_Review` | Management summaries, core KPI scorecards, and dynamically filtered lists of unresolved reconciliation exceptions. |

### Data Flow Architecture

```text
01_Control_Settings
    │
    ├── Reporting periods, currencies, FX rates, OPEX splits, tolerances
    │
    ▼
02_Shopify_Sales_Import ───────┐
    │                          │
03_Product_Cost_Master         │
    │                          ▼
    └──────────────────► 06_PL_Calculation
                               ▲
04_Expense_FX_Input ───────────┤
    │                          │
    ▼                          ▼
05_Bank_Wise_Recon ──────► 07_Monthly_Review
    │                          ▲
    └── Reconciliation status ─┘

Validation checks feed into the Global Validation Status Panel in 01_Control_Settings.
```

### Browser Trial Architecture vs. Excel Workbook

The GitHub Pages trial (`https://hyvoid.github.io/shopify-Financial-Reconciliation/`) provides a client-side browser preview demonstrating the dual-store P&L structure and reconciliation concepts on pre-loaded sample data. It does not replicate the seven-worksheet Excel architecture, persistent `03_Product_Cost_Master` BOM maintenance, full `05_Bank_Wise_Recon` CSV statement matching and disposition logs, or local `.xlsx` monthly archiving.

### Illustrative Multi-Store Case Study Parameters

*The following parameters illustrate a dual-store setup managing an International Shopify store (`USD`) alongside a European Shopify store (`EUR`):*

| Model Parameter / Business Assumption | Illustrative Configuration |
| :--- | :--- |
| **International Store Monthly Orders** | `1,400` orders |
| **European Store Monthly Orders** | `800` orders |
| **International Store Base Currency** | `USD` |
| **European Store Base Currency** | `EUR` |
| **USD-to-EUR Reporting Exchange Rate** | `0.9091` |
| **Shared OPEX Allocation Ratio (Intl / EU)** | `60%` / `40%` |
| **Reconciliation Variance Tolerance** | `5.00` (in base reporting currency) |
| **Target Net Profit Margin Benchmark** | `15.0%` |

### Formula Reference & Macro-Free Dynamic-Array Stack

The workbook contains **zero VBA macros** and relies exclusively on native modern Excel functions:

* `XLOOKUP` and `XMATCH` — SKU cost lookups, currency rate pairing, expense category mapping, and bank transaction ID matching.
* `SUMIFS` and `COUNTIFS` — Period-specific revenue aggregation, multi-component Bundle BOM cost rollups, and duplicate transaction ID detection.
* `FILTER` — Dynamically extracting unresolved bank/Wise reconciliation exceptions onto `07_Monthly_Review`.
* `IF` and `ABS` — Automated tolerance checks and exception classification.
* `#` spill operator — Referencing expandable dynamic-array ranges cleanly without manual row dragging.

#### Reference Formula Pattern: Dynamic Bundle BOM Cost Rollup (`03_Product_Cost_Master`)

```excel
=IF(A18:A200="",0,
   IF(C18:C200="组合Bundle",
      SUMIFS(F4#,A4:A50,A18:A200),
      0))
```

*(Note: Ensure the Bundle classification string literal matches the exact SKU-type label configured in `03_Product_Cost_Master` in your delivered workbook, with verified child SKU mappings, component quantities, and unit landed costs.)*

### Automated Control & Validation Framework

| Validation Domain | Automated Check Performed | Financial Risk Mitigated |
| :--- | :--- | :--- |
| **Reporting Period Lock** | Verifies selected month against imported CSV transaction dates | Prevents cross-period cutoff contamination in monthly P&Ls |
| **Shopify Sales Integrity** | Compares summed CSV SKU revenue against entered official Shopify monthly summaries | Detects truncated CSV exports or missing store attribution |
| **SKU & Bundle Costing** | Checks that all active SKUs and Bundle BOM components have valid non-zero unit costs | Eliminates overstated gross margins caused by unmapped COGS |
| **Multi-Currency FX** | Validates currency ISO codes (`USD`, `EUR`, `AED`) and positive conversion rates | Prevents broken currency math across international stores |
| **Shared OPEX Splits** | Confirms store allocation percentages total $100\%$ where applicable | Prevents double-counting or omitting shared overhead |
| **Bank & Wise Matching** | Flags unmatched statement lines, duplicate transaction IDs, and amount variances above tolerance | Ensures complete capture of real cash outflows and fees |

### Operational Safeguards & Software Compatibility

* **Excel Version:** Requires **Microsoft 365** or **Excel 2021+ / Excel 2024** (desktop or web) supporting dynamic-array spill behavior (`XLOOKUP`, `XMATCH`, `FILTER`, `#`). Excel 2016, Excel 2019, and earlier versions are not compatible.
* **Preserve Raw Exports:** Archive untouched monthly Shopify, Wise, and corporate bank CSVs alongside each dated `.xlsx` workbook copy.
* **Protect Dynamic Spill Areas:** Never type static values over `#` dynamic-array output ranges; enter adjustments only in designated input columns and document manual dispositions (such as internal transfers or prior-period accruals) in `05_Bank_Wise_Recon`.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use the tool, you can ask questions, suggest improvements, report issues, or follow product updates through the links below:

- **Questions & workflow fit:** [Ask a question](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest an improvement](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or issue:** [Open the Report a bug issue form](https://github.com/HyVoid/shopify-Financial-Reconciliation/issues/new?template=bug-report.yml) under this repository's **Issues** tab *(include your workbook version, Excel version, affected worksheet or workflow step, expected vs. actual result, and reproducible steps)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

*Privacy & data handling reminder: Share synthetic or adequately de-identified examples only. Do not publish raw workbooks, raw Shopify exports, customer or order details, bank or Wise statements, account numbers, payout references, payment credentials, supplier invoices, or confidential margins in public GitHub issues or discussions. Use synthetic transactions and fictitious IDs. For browser-based tools, do not infer data storage, transmission, or retention behavior from the user interface alone—check the current implementation before testing and use synthetic data whenever uncertain.*

---

## About Theseus Workshop

**Practical Tools for Clearer Business Decisions.**

Theseus Workshop turns recurring operational and industry logic into editable, unlocked Excel workbooks and operational guides. We build focused spreadsheet systems for teams and independent operators who need traceable calculations in familiar tools.

- **Get this workbook:** [View Shopify Dual-Store P&L & Financial Reconciliation Engine in the Workshop](https://theseusworkshop.com/l/wtrch?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=shopify-Financial-Reconciliation)
- **Explore all nine domains on GitHub:** [Business Decision Toolbox](https://github.com/HyVoid/business-decision-toolbox)
- **Publisher standards and background:** [About Theseus Workshop](https://github.com/HyVoid/HyVoid)

### Companion Tools

If your multi-store Shopify close connects to short-term liquidity forecasting, multi-channel order margins, or cross-entity overhead allocation, these adjacent tools cover related workflows:

- **[shopify-cash-flow-forecast-excel-toolkit](https://github.com/HyVoid/shopify-cash-flow-forecast-excel-toolkit)** — Connects Shopify sales, bank transactions, advertising spend, and inventory purchasing to spot cash crunches over the next 12 weeks.
- **[E-commerce-Profit-Margin](https://github.com/HyVoid/E-commerce-Profit-Margin)** — Reconciles sales payouts, shipping costs, payment fees, and marketplace commissions across channels and currencies for order-level profitability.
- **[multi-entity-expense-allocation](https://github.com/HyVoid/multi-entity-expense-allocation)** — Distributes shared supplier invoices across multiple legal entities and operating units using configurable, auditable allocation methodologies.
- **[Multi-Currency-Trade-Financial-Analyzer](https://github.com/HyVoid/Multi-Currency-Trade-Financial-Analyzer)** — Measures cross-border trade profitability end to end after foreign exchange effects.
- **[rolling-cashflow-forecast](https://github.com/HyVoid/rolling-cashflow-forecast)** — Forecasts upcoming cash liquidity under changing operational and financial assumptions.

---

## License

The files in this repository are licensed under the **Apache License 2.0**.

See the [LICENSE](./LICENSE) file for the complete license terms. You are free to use, modify, and distribute repository materials covered by this license in accordance with its terms. If packaged Excel deliverables downloaded via external store listings specify additional or separate terms, refer to the license documentation included with that package.

---

## Keep Thinking with Theseus Workshop

Every repository in Theseus Workshop documents the logic behind a recurring operational decision. Pick up where it helps most:

1. **Put this method to work:** [View Shopify Dual-Store P&L & Financial Reconciliation Engine in the Workshop](https://theseusworkshop.com/l/wtrch?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=shopify-Financial-Reconciliation) to inspect workbook previews and download the editable Excel workbook.
2. **Read the logic behind the numbers:** [Explore the Journal](https://blog.theseusworkshop.com/) for operational guides on calculation rules, assumptions, and decision trade-offs.
3. **Look through other operational domains:** [Browse the Workshop](https://theseusworkshop.com/) to inspect editable workbooks and free starter sheets across nine domains. Buying is optional.
4. **Follow for the long term:** [Subscribe by email](https://theseusworkshop.com/subscribe) or follow the [RSS feed](https://blog.theseusworkshop.com/feed.xml) for quiet notes on new operational guides, free starter sheets, and domain workbooks.

---

**Theseus Workshop**  
*Stay Curious. Choose Thoughtfully. Deliver Reliably.*

Build the judgment everyday work rarely teaches.  
**Keep thinking with Theseus Workshop.**
