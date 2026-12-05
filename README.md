# Construction Job Costing Excel Template & Contractor Estimating Spreadsheet (Lead-to-Profit System)

<img width="2880" height="1228" alt="image" src="https://github.com/user-attachments/assets/9ddabd3f-ffc4-4a6c-937f-fbbc3c2c2e8a" />

![License](https://img.shields.io/badge/License-Apache%202.0-blue.svg)
![Platform](https://img.shields.io/badge/Platform-Free%20Web%20App%20%2B%20Excel%20%2F%20Google%20Sheets-green.svg)
![Tool Type](https://img.shields.io/badge/Tool%20Type-Construction%20Job%20Costing%20%26%20Estimating-orange.svg)

A clean, structured **Construction Job Costing & Contractor Estimating System** designed for general contractors, remodelers, specialty trade businesses, and solo operators who want reliable job-level financial clarity without maintaining a complex enterprise ERP.

Built around a single **Unified `Job_ID`**, the core workbook connects the everyday project lifecycle in one place: **Sales Leads -> Standardized Quotes -> Approved Budget Baseline -> Field Labor & Materials -> Actual vs. Estimated Variance -> Net Profit -> Customer History (LTV)**.

---

## How to Access This Tool (Free Core Access & Store Options)

This project is shared to make practical, industry-standard job costing logic accessible to everyday business owners in a straightforward format.

1. **Free Online Web Calculator (No Signup):**  
   Test the core estimating, overhead, and margin math directly in your browser:  
   [Open the Interactive Contractor Estimating & Job Costing Web App](https://hyvoid.github.io/construction-job-costing-excel-template/)
2. **Offline Microsoft Excel Workbook & Optional Modules (Store):**  
   If you prefer an immediate download of the unlocked offline Excel file (`.xlsx`)—or would like to include the optional workflow modules listed below—you are welcome to pick it up directly from our store:  
   [Visit Theseus Workshop Store (Instant Download · Actively Maintained · 30-Day Refund Policy)](https://www.theseusworkshop.com/l/njmty?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=contractor-operations-profitability)
3. **Free Downloadable Google Sheets Version (If Purchasing Is Inconvenient):**  
   If purchasing from the store is not convenient for you, this core tool is still freely available for your everyday use. Simply leave your **email address** and the **repository name** (`construction-job-costing-excel-template`) in [GitHub Discussions](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions), and we will send you a **free downloadable Google Sheets link within 24 hours**.  
   *(Compatibility note: The native `.xlsx` file uses modern Excel dynamic-array functions such as `MAP`, `LAMBDA`, and `XLOOKUP` for Microsoft 365 / Excel 2021+. Google Sheets handles a few dynamic formulas differently, so we share an adapted link upon request rather than a raw preview.)*

---

<a id="the-business-logic--methodology"></a>
## The Industry Logic Behind This Tool: 4 Common Blind Spots in Job Costing

In small and mid-sized contracting businesses, cash tightness rarely comes from a lack of skill on site. More often, it comes from quotes, timesheets, material receipts, and client records sitting in separate files. When those numbers are not connected, four structural blind spots tend to appear:

### 1. Confusing Markup With Gross Margin
* **The Math:** Adding a **20% markup** to your cost produces a **16.67% profit margin**, not a 20% margin. If your business overhead is 15%, a 20% markup leaves only **1.67% net margin** before any unexpected delay occurs.
* **How the Workbook Handles It:** `Quote_Builder` uses **Gross Margin Reverse Calculation** (`Total Estimated Cost / (1 - Target Margin %)`), so your intended margin is calculated accurately before sales tax is added.

### 2. Leaving Overhead Out of Individual Jobs
* **The Math:** Pricing jobs solely on direct materials and field wages leaves fixed business costs—vehicle fuel, insurance, tools, software, and admin time—unrecovered.
* **How the Workbook Handles It:** Both `Quote_Builder` (estimating) and `Job_Cost_Engine` (actual costing) reference the same global **Overhead Allocation Rate** in `Settings`, ensuring every job carries its proportional share of overhead.

### 3. Checking Costs Only After the Job Closes
* **The Math:** When estimates stay in one document and field labor or supply receipts are tallied weeks later, cost drift is only discovered after the work is finished and the chance to adjust is gone.
* **How the Workbook Handles It:** Each approved project is assigned a permanent `Job_ID` that preserves the original cost baseline. As field hours (`Labor_Log`) and materials (`Material_Usage`) are entered, `Job_Cost_Engine` compares actual spending against the original estimate and flags variances that exceed your chosen threshold.

### 4. Judging Repeat Clients by Revenue Instead of Net Profit
* **The Math:** A repeat client generating **$100,000** in revenue at a **4% net margin** (`$4,000` profit) requires far more crew capacity and working capital than a **$25,000** client at a **25% margin** (`$6,250` profit).
* **How the Workbook Handles It:** `Customer_History` groups completed jobs by client to summarize total revenue, cumulative net profit, and average margin.

### Why Putting These Factors Together Manually Is Tricky
The underlying formulas are straightforward, but keeping them consistent across active projects requires several moving parts to stay aligned at once:
1. Separating **tax-inclusive contract totals** from **tax-exclusive revenue** before computing margin.
2. Maintaining one shared price book (`Material_DB` and `Labor_Rates`) so quotes and actual cost logs use consistent rates.
3. Keeping the **approved estimate baseline locked** once work starts rather than overwriting it mid-project.
4. Applying the exact same **overhead rate** to both estimates and actuals.
5. Allowing new rows of leads, hours, and material entries to calculate automatically without manual formula dragging.

> **Worked Example (Included in the Workbook):**  
> A contractor signs a **$113,000** tax-inclusive contract (`$100,000` pre-tax revenue) with an estimated total cost of `$84,700` (**15.30% projected margin / `$15,300` profit**). During execution, materials rise by `$5,000`, labor increases by `$5,000`, and allocated overhead rises by `$1,000`. The job still finishes positive on paper (`$4,300`), yet actual margin dropped to **4.30%**—a **12.99% cost overrun (`$11,000` variance)**. Keeping the original baseline beside live actuals makes this shift visible while corrective action is still possible.

---

## Complete Product Architecture: Core System + Optional Paid Modules

The system is intentionally kept lightweight and modular. You can use the **12-sheet Core System** on its own for full Lead-to-Profit tracking, and optionally add any of the **5 Paid Extension Modules** if your contracting workflow requires client-ready PDF quotes, change orders, subcontractor tracking, milestone billing, or discount sensitivity checks.

### Part 1: Core Lead-to-Profit System (12 Connected Sheets)

Enter source records once; downstream calculations, cost rollups, and summaries update automatically through `Job_ID`:

```text
MASTER DATA (Maintain Once -> Reused Everywhere)
Settings (Tax / Overhead / Target Margin / Overrun Threshold) + Material_DB + Labor_Rates
                                       |
                                       v
[1] Lead_Tracker          -> Client inquiries, pipeline aging & projected profit
         |
         v
[2] Quote_Builder         -> Standard rates + overhead + target margin -> Tax-inclusive quote
         |
         v
[3] Approved_Jobs         -> Locks contract value & original cost baseline under one Job_ID
         |
         +---> [4a] Schedule        -> Milestones, completion % & overdue day count
         +---> [4b] Labor_Log       -> Field hours multiplied by standard trade rates
         +---> [4c] Material_Usage  -> Material quantities multiplied by standard unit costs
         |
         v
[5] Job_Cost_Engine       -> Estimate vs. Actual variance + Overrun status flags
         |
         +---> [6] Profit_Dashboard -> Summary of revenue, actual cost, net profit & overruns
         +---> [7] Customer_History -> Cumulative profit, average margin & client tiers (LTV)
```

| Everyday Operational Need | Core Sheet(s) | What It Handles Automatically |
| :--- | :--- | :--- |
| **Avoiding duplicate entry across stages** | Unified `Job_ID` Flow | Connects leads, quotes, approved baselines, schedules, logs, and profit summaries under one project key. |
| **Building consistent quotes quickly** | `Quote_Builder` + `Material_DB` + `Labor_Rates` | Pulls standard unit costs and hourly rates from one master table and calculates tax-inclusive quotes at your target margin. |
| **Preserving the original bid baseline** | `Approved_Jobs` + `Schedule` | Records the winning estimate separately from actual spending and flags overdue project milestones. |
| **Turning field logs into job costs** | `Labor_Log` + `Material_Usage` | Matches recorded crew hours and material quantities to each `Job_ID` and calculates dollar costs via lookups. |
| **Monitoring budget vs. actuals** | `Job_Cost_Engine` + `Profit_Dashboard` | Aggregates actual labor, materials, and allocated overhead against the locked baseline and highlights overruns. |
| **Reviewing repeat client profitability** | `Customer_History` | Summarizes project count, total revenue, net profit, and average margin per customer. |

### Part 2: Optional Paid Modules (Available in the Store Edition)

For contractors whose workflow extends beyond core labor-and-material tracking, five lightweight, formula-driven modules plug directly into the same `Job_ID` and `Quote_ID` structure (no VBA or macros):

1. **Client-Ready Quote Sheet (`Client_Quote_PDF`):**  
   Select any `Quote_ID` from a dropdown to populate a clean, print-ready proposal formatted for PDF export—displaying client details, line items, taxes, and payment terms while keeping your internal unit costs, overhead rate, and target margin hidden.
2. **Change Order Tracker (`Change_Order_Log`):**  
   Logs mid-job client additions or scope adjustments under the same `Job_ID` (`Pending / Approved / Rejected`). Preserves your original bid baseline untouched while calculating **Revised Contract Value** and **Revised Budget** side by side in `Job_Cost_Engine`.
3. **Subcontractor, Equipment & Site Fee Log (`Sub_Equip_Log`):**  
   Records third-party subcontractor invoices, equipment rentals, permits, and disposal fees per `Job_ID`. Rolls directly into actual project cost with a central setting in `Settings` to control how overhead applies to subcontracted items.
4. **Progress Billing & Payment Tracker (`Progress_Billing`):**  
   Tracks deposits, milestone draws, retainage, due dates, and received payments per `Job_ID`—surfacing collected percentage, remaining balance, and overdue invoice flags alongside project profit.
5. **Pricing & Cost Sensitivity Check (`Pricing_Stress_Test`):**  
   Imports any `Quote_ID` into a simple what-if check so you can test how a client discount request (e.g., `-10%`), a material price increase, or extra labor hours affect remaining net profit and your break-even price before signing.

---

## Scope & Boundaries: What This System Covers (And What It Does Not)

This workbook is deliberately built as a **lightweight operational and decision-support tool** for solo operators and small-to-medium teams, rather than a full enterprise ERP.

| Operational Area | Covered by This Workbook? | Practical Note |
| :--- | :---: | :--- |
| **Unified Lead-to-Profit data flow & eliminating re-entry** | ✅ **Yes** | Linked automatically via `Job_ID`. |
| **Standardized quoting with shared material & labor tables** | ✅ **Yes** | Maintained centrally in `Material_DB`, `Labor_Rates`, and `Settings`. |
| **Actual labor/material costing & budget-vs.-actual variance** | ✅ **Yes** | Calculated automatically in `Job_Cost_Engine` and `Profit_Dashboard`. |
| **Customer profitability & historical bidding reference** | ✅ **Yes** | Summarized automatically in `Customer_History`. |
| **Optional quotes PDF, change orders, subs, billing & stress test** | ✅ **Yes (Optional Paid Modules)** | Built on the same `Job_ID` / `Quote_ID` structure with zero macros. |
| **Daily crew coordination & on-site scheduling conflicts** | ⚠️ **Partial (Management Process)** | `Schedule` tracks dates and overdue tasks, while live crew coordination still relies on team communication. |
| **Real-time multi-user cloud editing (20+ concurrent users)** | ❌ **Out of Scope** | Better served by a dedicated cloud database or SaaS platform. |
| **Automated payroll, tax filing & enterprise procurement ERP** | ❌ **Out of Scope** | Intended to work alongside your standard bookkeeping/payroll software, not replace it. |

---

## Simple 4-Step Setup & Daily Workflow

1. **Configure 6 Parameters Once (`Settings`):** Set Currency Symbol, Tax Rate, Overhead Rate, Target Margin, Overrun Alert Threshold, and Exchange Rate.
2. **Enter Your Price Book (`Material_DB` & `Labor_Rates`):** List your standard materials and crew hourly rates once. Updating a unit price here keeps future quotes and cost logs aligned.
3. **Record Work as It Happens:** Log inquiries in `Lead_Tracker`, generate quotes in `Quote_Builder`, assign a `Job_ID` in `Approved_Jobs`, and record hours and materials as jobs progress.
4. **Review Signals Regularly:** Check `Job_Cost_Engine`, `Profit_Dashboard`, and `Customer_History` to review active variances, overall margin, and client performance.

### Trade & Business Scenarios Supported

* **General Contractors (GC) & Home Builders** (`General Contractor Estimating & Budget vs. Actual Template`): Multi-phase residential or light-commercial cost tracking.
* **Home Remodelers & Renovation Contractors** (`Remodeling Cost Estimator & Project Profit Tracker`): Kitchen, bath, and renovation quoting linked to unit price books.
* **HVAC, Plumbing & Electrical Subcontractors** (`MEP Trade Service & Project Costing Spreadsheet`): Service calls and installation labor/parts margin tracking.
* **Roofing, Siding, Painting & Drywall Contractors** (`Material Takeoff & Labor Hour Costing Calculator`): Material consumption and crew hour tracking per `Job_ID`.
* **Landscaping, Hardscaping & Concrete Contractors** (`Outdoor Construction Quote Builder & Crew Time Tracker`): Fast overhead-allocated quoting during seasonal peaks.
* **Handyman Businesses & Solo Owner-Operators** (`Simple Contractor CRM, Quote Generator & Job Profit Tracker`): Straightforward quoting and job-by-job profit visibility.
* **Construction Estimators & Field Project Managers** (`Work-in-Progress [WIP] Cost Variance & Margin Dashboard`): Shared budget baseline between estimating and field execution.

### Practical Comparison: Scattered Spreadsheets vs. This System vs. Enterprise ERP

| Factor | Scattered DIY Spreadsheets | **This Connected Workbook** | Enterprise Construction ERP |
| :--- | :--- | :--- | :--- |
| **Cost Structure** | Free, but time-consuming to maintain | **Free Core Access (Google Sheets via Discussions) / One-Time Store Purchase for Offline Excel & Optional Modules** | $200–$500/month recurring subscription |
| **Setup Effort** | Build and debug formulas yourself | **Pre-built structure; paste your own rates and start** | Weeks or months of onboarding |
| **Data Continuity** | Separate files; manual copy-pasting | **Connected end-to-end via `Job_ID`** | Connected, with higher interface complexity |
| **Estimate vs. Actual Tracking** | Often reconciled late or manually | **Live variance & threshold alerts** | Live, typically requiring dedicated admin staff |
| **Data Ownership** | Local files | **Local offline Excel file (or your own Google Sheet copy)** | Cloud-hosted vendor platform |

---

## About Theseus Workshop

**Theseus Workshop** builds clean, practical Excel decision-support tools across **construction, cash flow management, supply chain, lean production, and cost allocation / compliance**.

Our aim is straightforward: take proven operational frameworks that normally require specialized training or expensive enterprise software, and turn them into concise, restrained tools that everyday operators can actually use in their daily work.

* 🌐 **Try the Free Web Calculator:** [Launch Interactive Construction Job Costing Web App](https://hyvoid.github.io/construction-job-costing-excel-template/)
* 📥 **Offline Excel & Optional Modules:** [Visit the Theseus Workshop Product Page](https://www.theseusworkshop.com/l/njmty?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=contractor-operations-profitability)
* 💬 **Request Free Google Sheets Link (24h):** Leave your email and repository name (`construction-job-costing-excel-template`) in [GitHub Discussions](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
* 🏛️ **Browse All Tools:** [TheseusWorkshop.com](https://www.theseusworkshop.com)

---

## Technical Details & Formula Reference

Expand the section below to inspect the full 12-sheet architecture, central control cells, worked example, formula logic, validation rules, and operating cadence.

<details>
<summary>Click to expand full technical architecture, formula logic & operating manual</summary>

### Workbook Architecture

The core workbook consists of **12 sheets** organized into three functional layers, maintaining a clear directional flow from input -> calculation -> output.

| Layer | Sheet | Primary Role |
|---|---|---|
| **Master Data & Control** | `Settings` | Central business parameters |
| | `Material_DB` | Standard material catalog and costs |
| | `Labor_Rates` | Standard labor categories and hourly rates |
| **Operations & Execution** | `Lead_Tracker` | Opportunity pipeline |
| | `Quote_Builder` | Estimate and quote calculation |
| | `Approved_Jobs` | Contracted project master |
| | `Schedule` | Milestones and execution alerts |
| | `Labor_Log` | Actual labor records |
| | `Material_Usage` | Actual material consumption |
| **Engine & Analytics** | `Job_Cost_Engine` | Actual project costing and profitability |
| | `Profit_Dashboard` | Management-level profitability analysis |
| | `Customer_History` | Customer-level commercial history |

*(When optional paid modules are included, `Client_Quote_PDF` and `Pricing_Stress_Test` read from `Quote_Builder` via `Quote_ID`, while `Change_Order_Log`, `Sub_Equip_Log`, and `Progress_Billing` connect to `Approved_Jobs` and `Job_Cost_Engine` via `Job_ID`.)*

The principal data flow is:

```text
                    MASTER DATA
       +--------------+--------------+
       |              |              |
   Settings      Material_DB    Labor_Rates
       |              |              |
       +--------------+--------------+
                      |
                      v
                 OPERATIONS
                      |
                      v
                Lead_Tracker
                      |
                      v
                 Quote_Builder
                      |
                      v
                 Approved_Jobs
                  /    |     \
                 /     |      \
                v      v       v
          Schedule  Labor_Log  Material_Usage
                         \       /
                          \     /
                           v   v
                       Job_Cost_Engine
                          /       \
                         v         v
                Profit_Dashboard  Customer_History
```

### Central Control Layer

`Settings` is the workbook's single point of maintenance:

| Cell | Parameter | Default | Used For |
|---|---|---:|---|
| `B2` | Default Currency Symbol | `$` | Monetary presentation |
| `B3` | Tax Rate | `13.00%` | Tax-inclusive / tax-exclusive conversion |
| `B4` | Overhead Rate | `10.00%` | Indirect cost allocation |
| `B5` | Target Margin | `25.00%` | Quote and opportunity profitability |
| `B6` | Overrun Threshold | `5.00%` | Project cost warning |
| `B7` | USD/CAD Exchange Rate | `1.0000` | Reserved currency conversion |

Downstream formulas reference `Settings` directly rather than hardcoding values such as `0.13`, `0.10`, or `0.25`.

### Three Common Costing Traps & Corrected Reasoning

#### Trap 1 — Treating the Original Quote Margin as the Current Project Margin
* **Hidden assumption:** The estimate remains representative after execution starts.
* **Corrected reasoning:** Preserve estimated cost as a baseline in `Approved_Jobs` and compute actual cost independently from `Labor_Log` and `Material_Usage`.
* **Formula logic:**
  ```excel
  Contract_Revenue = Contract_Amount / (1 + Settings!$B$3)
  Actual_Profit    = Contract_Revenue - Actual_Total_Cost
  Actual_Margin    = Actual_Profit / Contract_Revenue
  ```

#### Trap 2 — Judging Profitability From Direct Costs Alone
* **Hidden assumption:** Direct labor and materials represent total project cost.
* **Corrected reasoning:** Apply the centralized overhead rate consistently to both estimated direct cost and actual direct cost.
* **Formula logic:**
  ```excel
  Overhead_Allocation = (Actual_Material_Cost + Actual_Labor_Cost) * Settings!$B$4
  Actual_Total_Cost   = Actual_Material_Cost + Actual_Labor_Cost + Overhead_Allocation
  ```

#### Trap 3 — Waiting Until Project Closeout to Check Variance
* **Hidden assumption:** Cost variance is a post-project reporting metric rather than an active control signal.
* **Corrected reasoning:** Compare actual accumulated cost against the original estimated total cost continuously and evaluate variance against `Settings!B6`.
* **Formula logic:**
  ```excel
  Cost_Variance = Actual_Total_Cost - Estimated_Total_Cost
  ```

### Full Worked Example Scenario

A contractor accepts a project with a tax-inclusive contract amount of **$113,000** at a **13%** tax rate (`$100,000` tax-exclusive revenue).

| Cost Component | Estimated | Actual |
|---|---:|---:|
| Materials | $42,000 | $47,000 |
| Labor | $35,000 | $40,000 |
| Overhead allocation (10%) | $7,700 | $8,700 |
| **Total Cost** | **$84,700** | **$95,700** |
| **Profit** | **$15,300** | **$4,300** |
| **Margin** | **15.30%** | **4.30%** |

* **Cost variance:** `$95,700 - $84,700 = $11,000`
* **Cost-overrun percentage:** `$11,000 / $84,700 = 12.99%` (exceeds the default `5.00%` threshold)

While absolute profit remains positive, the project's cost structure has deteriorated significantly and warrants review of labor hours and material usage before remaining work is completed.

### Formula Reference

<details>
<summary>Lead and Pipeline Calculations</summary>

**Pipeline duration**

```excel
=MAP(
    G3:INDEX(G:G,COUNTA(G:G)),
    H3:INDEX(H:H,COUNTA(H:H)),
    LAMBDA(
        inquiry_date,status,
        IF(
            inquiry_date="",
            "",
            IF(
                OR(status="Won",status="Lost"),
                "Closed",
                TODAY()-inquiry_date
            )
        )
    )
)
```

**Potential profit**

```excel
=MAP(
    F3:INDEX(F:F,COUNTA(F:F)),
    LAMBDA(
        budget,
        IF(
            budget="",
            "",
            budget*Settings!$B$5
        )
    )
)
```

</details>

<details>
<summary>Quote and Estimate Calculations</summary>

**Suggested quote logic**

```excel
=(Estimated_Total_Cost/(1-Settings!$B$5))
*(1+Settings!$B$3)
```

**Projected margin logic**

```excel
=((Quote_Amount/(1+Settings!$B$3))
-Estimated_Total_Cost)
/
(Quote_Amount/(1+Settings!$B$3))
```

`Quote_Builder` uses `XLOOKUP` to retrieve standard material and labor rates, while `MAP` and `LAMBDA` spill calculations dynamically as rows expand.

</details>

<details>
<summary>Approved Job Baseline</summary>

```excel
=MAP(
    Quote_ID_Range,
    LAMBDA(
        quote_id,
        IF(
            quote_id="",
            0,
            XLOOKUP(
                quote_id,
                Quote_Builder!A:A,
                Quote_Builder!M:M,
                0
            )
        )
    )
)
```

</details>

<details>
<summary>Schedule and Execution Alerts</summary>

**Days overdue**

```excel
=MAP(
    E3:INDEX(E:E,COUNTA(A:A)),
    F3:INDEX(F:F,COUNTA(A:A)),
    LAMBDA(
        planned_end,
        completion_pct,
        IF(
            planned_end="",
            "",
            IF(
                completion_pct>=1,
                0,
                MAX(0,TODAY()-planned_end)
            )
        )
    )
)
```

**Task status**

```excel
=MAP(
    F3:INDEX(F:F,COUNTA(A:A)),
    G3:INDEX(G:G,COUNTA(A:A)),
    LAMBDA(
        completion_pct,
        overdue_days,
        IF(
            completion_pct="",
            "",
            IF(
                completion_pct>=1,
                "Completed",
                IF(
                    overdue_days>0,
                    "Overdue "&overdue_days&" days",
                    "On Schedule"
                )
            )
        )
    )
)
```

</details>

<details>
<summary>Customer History and Value Analysis</summary>

```excel
=UNIQUE(
    FILTER(
        Lead_Tracker!B3:INDEX(
            Lead_Tracker!B:B,
            COUNTA(Lead_Tracker!A:A)
        ),
        Lead_Tracker!B3:INDEX(
            Lead_Tracker!B:B,
            COUNTA(Lead_Tracker!A:A)
        )<>""
    )
)
```

```excel
=MAP(
    Total_Profit_Contrib,
    Avg_Profit_Margin,
    LAMBDA(
        profit,
        margin,
        IF(
            AND(profit>=50000,margin>=0.25),
            "Strategic Core Customer",
            IF(
                AND(profit>=20000,margin>=0.15),
                "High-Value Customer",
                "Standard Business Customer"
            )
        )
    )
)
```

</details>

### Validation Rules & Technical Notes

| Field / Area | Rule | Error Behavior |
|---|---|---|
| `Settings!B3:B6` | Maintain tax, overhead, target margin, and overrun threshold centrally. | Hardcoding overrides breaks consistency across sheets. |
| `Material_Code` / `Labor_Code` | Must match an entry in `Material_DB` / `Labor_Rates`. | Missing codes return `#N/A` or zero. |
| `Job_ID` | Must match an approved project in `Approved_Jobs`. | Detached transactions will not roll into `Job_Cost_Engine`. |
| Dynamic-array spill ranges | Keep calculated output columns clear. | Occupied cells trigger `#SPILL!`. |
| Excel version & calculation mode | Requires **Microsoft 365 / Excel 2021+** with **Automatic Calculation** enabled. | Older versions may not support `MAP`/`LAMBDA`; manual mode delays updates. |

### Recommended Review Cadence

| Frequency | Primary Review | Focus |
|---|---|---|
| **Daily** | `Schedule` + execution logs | Overdue tasks, missing labor or material entries |
| **Weekly** | `Lead_Tracker` + `Profit_Dashboard` | Pipeline aging, active projects, emerging variances |
| **Per Project** | `Job_Cost_Engine` | Estimated vs. actual cost and margin |
| **Monthly** | `Profit_Dashboard` + `Customer_History` | Overall profitability and client contribution |
| **Quarterly** | `Settings` + master data | Refresh labor rates, material costs, overhead, and thresholds |

</details>

---

## Other Decision Toolkits in the Theseus Workshop Series

A collection of lightweight, structured Excel tools for everyday operational and financial decisions:

### Construction, Real Estate & Project Feasibility
* **[uk-residential-costing-software](https://github.com/HyVoid/uk-residential-costing-software)** — Separate physical building quantities from volatile trade rates and site preliminaries across tender budgets and client quotations.
* **[real-estate-development-feasibility-excel](https://github.com/HyVoid/real-estate-development-feasibility-excel)** — Screen land comparables, estimate construction costs, and calculate profit-on-cost thresholds.
* **[Multifamily-Value-Add-Acquisition-Model](https://github.com/HyVoid/Multifamily-Value-Add-Acquisition-Model)** — Evaluate multifamily acquisition returns under renovation financing and operating scenarios.
* **[Real-Estate-Valuation-all-in-one-calculator](https://github.com/HyVoid/Real-Estate-Valuation-all-in-one-calculator)** — Calculate property value across multiple valuation methodologies with tax and CapEx modeling.
* **[RTL_Loan_Sizer_Pricer](https://github.com/HyVoid/RTL_Loan_Sizer_Pricer)** — Compare lending scenarios using risk-adjusted borrower and collateral assumptions.

### Cash Flow, Financial Planning & Compliance Allocation
* **[rolling-cashflow-forecast](https://github.com/HyVoid/rolling-cashflow-forecast)** — Forecast future liquidity under changing operational and financial assumptions.
* **[Personal-Business-Dual-Track-Budget-Manager](https://github.com/HyVoid/Personal-Business-Dual-Track-Budget-Manager)** — Separate personal and business cash flows into independently tracked budget tracks.
* **[3-statement-financial-model-excel](https://github.com/HyVoid/3-statement-financial-model-excel)** — Forecast integrated financial statements linking revenue, expenses, working capital, and debt.
* **[saas-finance-mrr-burn-rate-excel](https://github.com/HyVoid/saas-finance-mrr-burn-rate-excel)** — Track weekly cash burn pacing, MRR/ARR waterfalls, retention, and payroll variance.
* **[startup-financial-model-excel](https://github.com/HyVoid/startup-financial-model-excel)** — Forecast multi-year cash burn, runway, unit economics, and fundraising dilution.
* **[multi-entity-expense-allocation](https://github.com/HyVoid/multi-entity-expense-allocation)** — Distribute supplier invoices across multiple legal entities and operating assets using configurable allocation rules.
* **[assisted-living-cost-allocation-excel](https://github.com/HyVoid/assisted-living-cost-allocation-excel)** — Allocate shared expenses across operating units while reconciling back to company totals.
* **[investment-pool-nav-excel-template](https://github.com/HyVoid/investment-pool-nav-excel-template)** — Track investment pool ownership continuously using NAV-based unit accounting.
* **[family-loan-tracker-excel](https://github.com/HyVoid/family-loan-tracker-excel)** — Reconcile long-term fund transfers and interest accruals into a current outstanding balance.

### Supply Chain, Freight, Landed Cost & Cross-Border Trade
* **[b2b-pricing-landed-cost-excel-model](https://github.com/HyVoid/b2b-pricing-landed-cost-excel-model)** — Calculate SKU-level landed costs, cost-to-serve, and pocket-margin price waterfalls.
* **[landed-cost-calculator-retail-deduction-excel](https://github.com/HyVoid/landed-cost-calculator-retail-deduction-excel)** — Reconcile PO estimates against actual freight, duty, FX, drayage, and retailer remittance deductions.
* **[Multi-Currency-Trade-Financial-Analyzer](https://github.com/HyVoid/Multi-Currency-Trade-Financial-Analyzer)** — Measure multi-currency trade profitability across cross-border operations.
* **[freight-forwarder-job-costing-excel](https://github.com/HyVoid/freight-forwarder-job-costing-excel)** — Reconcile booking-level revenue, COGS, bank fees, and container costs across mixed currencies.
* **[cross-entity-logistics-console](https://github.com/HyVoid/cross-entity-logistics-console)** — Consolidate customs clearance and fleet execution into a single container-level profitability view.

### Lean Manufacturing, Pricing & Service Operations
* **[food-manufacturing-cost-calculator-excel](https://github.com/HyVoid/food-manufacturing-cost-calculator-excel)** — Allocate factory labor, utilities, overhead, and material costs to every SKU for unit economics.
* **[custom-label-pricing-calculator](https://github.com/HyVoid/custom-label-pricing-calculator)** — Model substrate square-inch costs, setup charges, and quantity-tier breaks against competitor benchmarks.
* **[Revenue-Management-Decision-Engine](https://github.com/HyVoid/Revenue-Management-Decision-Engine)** — Govern pricing recommendations through configurable guardrails that prevent unnecessary volatility.
* **[Flora-Pastry-Coffee-Shop-Operating-Control-System](https://github.com/HyVoid/Flora-Pastry-Coffee-Shop-Operating-Control-System)** — Connect recipe costing, sales, inventory consumption, and OPEX into a unified profitability framework.
* **[travel-agency-accounting-excel-template](https://github.com/HyVoid/travel-agency-accounting-excel-template)** — Calculate per-booking tour job costs, gross margins, AR/AP settlement, and multi-currency cash flow.

### E-Commerce & Multi-Channel Profitability
* **[ecommerce-profit-calculator-excel](https://github.com/HyVoid/ecommerce-profit-calculator-excel)** — Reconstruct order-level profitability across multi-channel e-commerce operations.
* **[shopify-cash-flow-forecast-excel-toolkit](https://github.com/HyVoid/shopify-cash-flow-forecast-excel-toolkit)** — Connect Shopify sales, bank transactions, ad spend, and inventory purchasing into one cash flow framework.
* **[shopify-pnl-reconciliation-excel](https://github.com/HyVoid/shopify-pnl-reconciliation-excel)** — Reconcile multi-store sales exports against COGS, allocated OPEX, and bank statements.
* **[amazon-wbr-sqp-analytics-template](https://github.com/HyVoid/amazon-wbr-sqp-analytics-template)** — Transform Amazon Seller Central SQP and Sellerboard exports into standardized executive reviews.

---

## Questions, Free Google Sheets Requests & Ongoing Updates

This workbook is actively maintained as part of the **Theseus Workshop** collection.

* **Request a free Google Sheets link (24h) or ask a usage question:** [Open a discussion](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions) *(include your email address and repository name `construction-job-costing-excel-template` for Google Sheets delivery)*
* **Workflow ideas & suggestions:** [Share an idea](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
* **Product updates & fixes:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)
* **Report a bug:** Use the **Report a bug** issue form in this repository with the workbook version, affected sheet, expected vs. actual result, and reproducible steps.

## Privacy & Data Handling Notice

When reporting bugs or asking calculation questions in public GitHub issues or discussions, please use synthetic or de-identified numbers only. Do not post client contact details, addresses, contract documents, live bids, employee timesheets, subcontractor rates, supplier invoices, or confidential project records.

If you are requesting a free Google Sheets link in GitHub Discussions, please only share an email address you are comfortable posting publicly (or a secondary inbox).

For browser-based tools, do not infer data storage, transmission, or retention behavior from the user interface alone. When uncertain, test with synthetic data only.

## License

This project is released under the **Apache License 2.0**.

You are free to use, modify, reproduce, and distribute the work in accordance with the license. See the repository's `LICENSE` file for the complete license terms.
