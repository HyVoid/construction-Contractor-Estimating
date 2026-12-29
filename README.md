# Construction Job Costing, Contractor Estimating & Progress Billing Excel Template

<img width="2880" height="1228" alt="Construction job costing Excel template: lead-to-profit workflow" src="https://github.com/user-attachments/assets/9ddabd3f-ffc4-4a6c-937f-fbbc3c2c2e8a" />

![License](https://img.shields.io/badge/License-Apache%202.0%20(Free%20Core%20%26%20Docs)-blue.svg)
![Platform](https://img.shields.io/badge/Platform-Excel%20(Microsoft%20365%20%2F%202021%2B)-green.svg)
![Tool Type](https://img.shields.io/badge/Tool%20Type-Job%20Costing%2C%20Estimating%20%26%20Billing-orange.svg)
![Format](https://img.shields.io/badge/Format-Offline%20.xlsx%20%C2%B7%20No%20Macros-lightgrey.svg)

An **offline Excel construction job costing, contractor estimating, and project profitability workbook** for general contractors, remodelers, specialty trade businesses, and solo operators who want job-level margin and cash clarity without running an enterprise ERP.

Everything connects through one **`Job_ID`** (and one `Quote_ID` on the sales side) with **no VBA or macros**. The shared core system links the everyday project lifecycle in a single file: **sales leads -> standardized quotes -> approved budget baseline -> field labor and materials -> estimate-vs-actual variance and cost forecast -> profit to date -> customer history**.

This repository is the canonical hub for both editions of the same estimating-to-cash system: a **Free Core Edition (12 sheets)** that stands on its own for estimating and job-level profit tracking, and a **Complete Edition (17 sheets + `Sample_Data_Pack.xlsx`)** that extends the exact same `Job_ID` / `Quote_ID` engine with five commercial and cash-flow modules.

---

## Available Editions & Access Options

### Browser Trial vs. Free Core vs. Complete Edition at a Glance

Both Excel editions share the exact same 12-sheet core price book, overhead allocation model, earned-revenue engine (`Job_Cost_Engine`), and dashboards. The **Complete Edition** adds five integrated commercial and cash-flow modules plus the bundled `Sample_Data_Pack.xlsx` without altering the core logic.

| Capability / Component | Browser Trial Demo | Free Core (`.xlsx`) | Complete Edition (`.xlsx` + `Sample_Data_Pack.xlsx`) |
|---|:---:|:---:|:---:|
| **Best For** | Testing reverse-margin & overhead math in 2 minutes | Standardizing quotes, tracking job costs & spotting overruns on real jobs | Full estimating-to-cash control: client quotes, change orders, sub bills & collections |
| **Offline Bid & Margin Privacy** | Runs in browser (no signup) | **100% Offline** on your PC | **100% Offline** on your PC |
| **Save & Reuse Unlimited Projects** | Session-only sandbox | Unlimited local copies | Unlimited local copies |
| **Core 12 Sheets** (`Settings`, `Material_DB`, `Labor_Rates`, `Lead_Tracker`, `Quote_Builder`, `Approved_Jobs`, `Schedule`, `Labor_Log`, `Material_Usage`, `Job_Cost_Engine`, `Profit_Dashboard`, `Customer_History`) | Simplified web pricing logic | Included | Included |
| **Reverse Gross-Margin Quoting, Overhead Allocation & Override Checks (`BELOW COST` / `BELOW TARGET`)** | Simplified demo | Included | Included |
| **Multi-Row Quotes per `Quote_ID`, Locked Budget Baselines (`Locked_Est_Cost`) & Optional Actual Rates** | — | Included | Included |
| **Progress-Based Earned Revenue, Forecast Cost at Completion (`FORECAST OVERRUN`) & Data/Link Checks** | — | Included | Included *(+ billing checks)* |
| **Executive `Profit_Dashboard`, Estimator Win Rates & Customer Profit Tiers (`Customer_History`)** | — | Included | Included *(+ cash, AR & AP KPIs)* |
| **Print-Ready A4 Client Quotation Hiding Internal Costs & Margin (`Client_Quote_PDF`)** | — | — | **Included** |
| **Change Order Log with Untouched Original vs. Revised Contract & Budget (`Change_Order_Log`)** | — | — | **Included** |
| **Subcontractor, Equipment Rental, Permit & Disposal Costs + Unpaid Vendor Bills (`Sub_Equip_Log`)** | — | — | **Included** |
| **Deposits, Milestone Draws, Overdue Receivables & Uncollected Cash Tracking (`Progress_Billing`)** | — | — | **Included** |
| **Pre-Bid Discount & Cost-Shock Stress Test with Walk-Away Price (`Pricing_Stress_Test`)** | — | — | **Included** |
| **Bundled `Sample_Data_Pack.xlsx`** (paste-ready alert & showcase scenarios) | — | — | **Bundled** |
| **License** | Apache 2.0 | Apache 2.0 | Commercial (Complete Edition & `Sample_Data_Pack.xlsx`) |

### Access Options, Browser Trial & System Requirements

- **Try the workflow (Browser Trial Demo):** [Open the interactive browser trial](https://hyvoid.github.io/construction-Contractor-Estimating/). Explore a representative estimating, overhead allocation, and gross-margin pricing flow in your browser (no signup required). This interactive demo illustrates the pricing logic only; it is a **limited trial experience** and does **not** replace the multi-sheet Excel workbook, reusable price books, field cost logs, forecasting engine, dashboards, or Complete Edition modules.
- **Free Core Edition (12 sheets — Free):** Welcome to download the offline `.xlsx` directly via free checkout in [the Workshop](https://theseusworkshop.com/). Prefer a Google Sheets copy? Leave your **email address** and repository name (`construction-Contractor-Estimating`) in [GitHub Discussions](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions) to receive a free adapted **Google Sheets link** within 24 hours.
- **Complete Edition (17 sheets + `Sample_Data_Pack.xlsx` — One-time purchase):** Available on the [Theseus Workshop Product Page](https://www.theseusworkshop.com/l/njmty?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=contractor-operations-profitability) (instant download of the workbook and `Sample_Data_Pack.xlsx`, actively maintained, 30-day refund policy).
- **Excel Requirements & Scope:** Both `.xlsx` editions use modern dynamic-array functions (`MAP`, `LAMBDA`, `XLOOKUP`, `UNIQUE`, `FILTER`, plus `AGGREGATE` in the Complete Edition) and require **Microsoft 365 or Excel 2021+** with **Automatic Calculation** enabled. Excel for the web and older Excel versions are not supported targets; open the file in desktop Excel rather than a file previewer so formulas recalculate properly. Both editions are lightweight operations and decision-support workbooks, not bookkeeping ledgers, payroll systems, or enterprise ERPs (see *Scope and Boundaries*).

---

## What It Helps You Track

| Question You Are Trying to Answer | What the Workbook Handles | Result or Decision Supported | Edition |
| :--- | :--- | :--- | :--- |
| "What should I quote to actually keep my target margin?" | Pulls standard material and labor rates, adds overhead, and applies **gross margin reverse calculation** before sales tax; supports multiple rows per `Quote_ID` | Suggested tax-inclusive quote and projected gross margin | Shared Core |
| "I priced differently from the suggestion. Is it still profitable?" | Optional `Price_Override_InclTax` with `Final_Margin` and `Quote_Check` | Flags `BELOW COST` or `BELOW TARGET` before the bid goes out | Shared Core |
| "What was the original approved budget?" | `Approved_Jobs` ties contract value and estimate to one `Job_ID`; optional `Locked_Est_Cost` freezes the baseline | A budget baseline that does not drift when master rates are edited later | Shared Core |
| "What have we actually spent on labor and materials?" | `Labor_Log` and `Material_Usage` convert hours and quantities into dollars; optional actual rates/unit costs record real spend | Actual material, labor, and overhead allocation per job | Shared Core |
| "Are we over budget—or will we be by completion?" | Compares actual spend against budget and computes progress-based **forecast cost at completion** from `Schedule` milestones | `COST OVERRUN`, `FORECAST OVERRUN`, `On Track`, or `Too Early` before the budget runs dry | Shared Core |
| "Is this job genuinely profitable so far?" | Recognizes revenue proportionally by progress (**earned revenue**) instead of all at once | Profit to date and margin to date per job and company-wide | Shared Core |
| "Is any job missing required data or contradicting itself?" | `Data_Check` and cross-sheet link checks (`Link_Check`, `Quote_Check`) | Flags issues such as `QUOTE NOT FOUND`, `NO SCHEDULE ROWS`, `NOT STARTED BUT COSTS RECORDED`, or `CLOSED BUT BALANCE STILL UNCOLLECTED` *(Complete)* | Shared Core *(+ billing checks in Complete)* |
| "Which leads are going stale, and who wins bids?" | `Lead_Tracker` ages open leads; `Profit_Dashboard` reports win rate by count and by value | Follow-up priorities and estimator performance comparison | Shared Core |
| "Which repeat customers are actually worth keeping?" | `Customer_History` aggregates jobs, revenue, profit to date, and margin against configurable thresholds | Strategic Core / High-Value / Standard customer tiers | Shared Core |
| "How do I send a professional quote without exposing internal costs?" | `Client_Quote_PDF` prints client details, line items, tax, totals, payment terms, and signature lines from the final quote price only | Client-ready A4 PDF quotation in one print step | Complete Edition |
| "The client wants 10% off. Can I say yes?" | `Pricing_Stress_Test` combines a price cut with material price inflation and labor-hour overrun risk | Profit wiped out %, break-even price, concession ladder, and `SAFE TO ACCEPT` / `DANGER ZONE` / `WALK AWAY` verdict | Complete Edition |
| "The client added work mid-job. Is it priced, approved, and profitable?" | `Change_Order_Log` records estimated cost, client price, margin, and `Pending / Approved / Rejected` status | Revised contract value and revised budget displayed beside the untouched original baseline | Complete Edition |
| "What did we really spend on subcontractors, rentals, permits, and disposal?" | `Sub_Equip_Log` captures vendor invoices per `Job_ID`, rolls ex-tax costs into actual job cost, and tracks `Paid / Unpaid` status | Full job actual cost (with configurable overhead treatment) and **Unpaid Vendor Bills** total | Complete Edition |
| "Who owes me money, and how late are they?" | `Progress_Billing` tracks deposits, milestone draws, final invoices, due dates, and receipts against revised contract value | Collected %, remaining balance, `OVERDUE n days`, **Total Uncollected Cash**, and **Overdue Receivables** | Complete Edition |

---

## Quick Start Workflow

1. **Configure business parameters once (`Settings`).** Enter currency symbol, sales tax rate, overhead allocation rate, target gross margin, overrun threshold, customer-tier thresholds, and minimum progress for forecasting. *(Complete Edition: also set quote validity days, whether subcontractor/equipment costs carry overhead, and stress-test margin floors.)*
2. **Build your price book (`Material_DB`, `Labor_Rates`).** Enter standard materials, unit costs, and trade hourly rates once so quotes and cost logs stay consistent.
3. **Track leads and build quotes (`Lead_Tracker`, `Quote_Builder`).** Log incoming leads, create multi-line quotes under a shared `Quote_ID`, optionally enter a custom override price, and check `Quote_Check` for margin warnings.
   - *(Complete Edition — Optional pre-bid check & export):* Test discount and cost-overrun exposure in `Pricing_Stress_Test`, then fill your company details once on `Client_Quote_PDF`, select the `Quote_ID`, and print/export to PDF (`Ctrl+P`).
4. **Award the job and freeze the baseline (`Approved_Jobs`).** Create a unique `Job_ID` linked to its `Quote_ID` and contract amount. After signing, optionally paste the estimate as values into `Locked_Est_Cost` so future rate edits do not alter the original budget.
5. **Log field execution as work happens (`Schedule`, `Labor_Log`, `Material_Usage`).** Update milestone completion percentages in `Schedule`, record crew hours in `Labor_Log`, and enter material quantities in `Material_Usage` (optionally recording actual rates or unit prices paid).
   - *(Complete Edition — Third-party costs & scope changes):* Log subcontractor invoices, rentals, permits, and disposal fees in `Sub_Equip_Log`, and record every extra-work request in `Change_Order_Log` before work begins.
6. **Bill and track collections *(Complete Edition — `Progress_Billing`)*.** Record deposits, progress draws, and final invoices with due dates, then enter payments received to surface remaining balances and overdue receivables.
7. **Review job health and profitability (`Job_Cost_Engine`, `Profit_Dashboard`, `Customer_History`).** Audit per-job variance, forecasts, and `Data_Check` alerts in `Job_Cost_Engine`; review company-wide profit, forecast overruns, *(and uncollected cash / overdue receivables / unpaid vendor bills in Complete Edition)* weekly in `Profit_Dashboard`; review client contribution monthly in `Customer_History`.

> **What you can try before opening Excel:** The [interactive browser trial](https://hyvoid.github.io/construction-Contractor-Estimating/) lets you walk through a representative subset of **Step 3** (testing direct costs, overhead allocation, and target-margin pricing math) right in your browser. Multi-job tracking, reusable master tables, baseline locking, field logs, progress-based forecasting, dashboards, and all Complete Edition modules require the Excel workbook.

---

## The Industry Law Behind Contractor Profitability (And the Blind Spots That Erode It)

If you have ever stayed booked solid for months, finished jobs that looked profitable on paper — and still wondered why cash felt tight when payroll and supplier bills hit — you have already run into the first law of construction job costing:

> **Contracting profit is won or lost in the gap between your estimate, field progress, scope changes, and collected cash — never on top-line contract revenue alone.**

Whether you are a solo trade contractor pricing residential remodels, a general contractor coordinating crews and subcontractors, or a project manager stepping up to larger multi-phase jobs, hand-built spreadsheets routinely leak margin because of **five core estimating-and-costing blind spots** — plus **three commercial and cash-flow traps** that appear as jobs grow:

### 5 Core Blind Spots (Solved in All Editions)

#### 1. The "Markup vs. Margin" Blind Spot (Why a 20% Markup Leaves Almost Nothing)
Adding a **20% markup** to your cost does not deliver a 20% profit margin — it delivers **16.67%**. Once **15% overhead** is accounted for, only **1.67%** remains before a single material spike or rain delay hits. `Quote_Builder` eliminates this trap by pricing through reverse gross-margin math — `Total Estimated Cost / (1 - Target Margin)` — and adding sales tax only afterward.

#### 2. The "Unallocated Overhead" Blind Spot (Pricing Direct Costs While Bleeding Indirects)
Estimating solely on direct materials and field hours leaves fuel, insurance, tools, estimating software, and office admin unrecovered. Both estimates (`Quote_Builder`) and actuals (`Job_Cost_Engine`) apply the same overhead allocation rate from `Settings` so every job carries its fair share of running the business (while `Contribution_Profit` remains visible to inspect profit before overhead).

#### 3. The "Blind Spend vs. Budget" Blind Spot (Why 70% Spent Looks Safe Until It's Too Late)
Comparing raw spend against total budget hides trouble until the money is already gone. A job that has used **70% of its budget** when work is only **50% complete** still looks "under budget" on a naive variance sheet. By pulling milestone progress from `Schedule`, the workbook calculates **earned revenue** and a **forecast cost at completion** (`Actual Total Cost / Progress %`), flagging `FORECAST OVERRUN` while there is still time to intervene.

#### 4. The "Drifting Baseline" Blind Spot (When Updating Prices Rewrites History)
If historical job budgets stay tied to today's live price book, updating lumber costs or crew wages silently alters last season's "original estimate" — destroying your ability to audit estimating accuracy. `Approved_Jobs` lets you freeze each signed job with `Locked_Est_Cost` and flags whenever a live quote drifts from the approved baseline.

#### 5. The "Revenue-Rich, Profit-Poor Client" Blind Spot
Not all repeat business deserves your crew's calendar. A **$100,000** client at a **4% margin** (`$4,000` profit) consumes far more field capacity and risk than a **$25,000** client at a **25% margin** (`$6,250` profit). `Customer_History` ranks clients by actual profit to date and margin using thresholds you configure.

### 3 Commercial & Cash-Flow Blind Spots *(Solved in Complete Edition)*

#### 6. The "Verbal Extra" Scope-Creep Blind Spot (`Change_Order_Log`)
Clients ask for *"one quick addition while you're here"*. Contractors either absorb the cost silently — or overwrite the original contract figure and lose track of whether the original bid was priced right. `Change_Order_Log` preserves the untouched original baseline and calculates **Revised Contract Revenue** and **Revised Budget** beside it, rolling up **Approved** change orders only.

#### 7. The "Paper Profit vs. Payroll Cash" Blind Spot (`Progress_Billing` & `Sub_Equip_Log`)
A job can show healthy earned profit on paper and still starve your bank account if milestone draws are invoiced late or sit overdue while subcontractor and rental invoices come due. The Complete Edition tracks every deposit and progress draw against revised contract totals and surfaces **Total Uncollected Cash**, **Overdue Receivables**, and **Unpaid Vendor Bills** directly on `Profit_Dashboard`.

#### 8. The "Hidden Cost of a 10% Discount" Blind Spot (`Pricing_Stress_Test`)
A discount comes straight out of profit because direct costs do not shrink when you cut your price. At a **25% margin** (`$75` cost on a `$100` price), granting **10% off** drops the price to `$90` and slashes profit from `$25` to `$15` — a **40% profit wipeout** before a single hour of labor overruns. `Pricing_Stress_Test` combines discount requests with material inflation and labor-overrun risk to show your exact break-even and walk-away price.

### Worked Examples: Seeing the Numbers in Action

#### Example 1: Closeout Variance (All Editions)

A contractor signs a **$113,000** tax-inclusive contract (13% tax -> **$100,000** revenue) with **10%** overhead allocation.

| Cost Component | Estimated | Actual |
| :--- | ---: | ---: |
| Materials | $42,000 | $47,000 |
| Labor | $35,000 | $40,000 |
| Overhead allocation (10%) | $7,700 | $8,700 |
| **Total cost** | **$84,700** | **$95,700** |
| **Profit** | **$15,300** | **$4,300** |
| **Margin** | **15.30%** | **4.30%** |

Cost variance is `$11,000` (**+12.99%** overrun, exceeding the default 5% threshold). The job remains profitable on paper, but cost control slipped sharply.

#### Example 2: Mid-Job Early Warning at 50% Progress (All Editions)

Halfway through the same job (**50% complete**), spend to date is **$59,290** (70% of the `$84,700` budget).

| Measure | Value | Signal |
| :--- | ---: | :--- |
| Cost variance (`Actual - Budget`) | -$25,410 | Looks fine on a naive budget check |
| Forecast cost at completion (`$59,290 / 50%`) | $118,580 | Projected final cost |
| Forecast overrun (`$118,580 / $84,700 - 1`) | +40.0% | **`FORECAST OVERRUN`** |
| Earned revenue (`$100,000 x 50%`) | $50,000 | Progress-recognized revenue |
| Profit to date (`$50,000 - $59,290`) | -$9,290 (-18.6%) | Loss-making to date |

#### Example 3: Change Order & Progress Billing *(Complete Edition)*

The client approves an extra scope item priced at **$11,300** incl. tax (`$10,000` ex-tax) with **$6,000** estimated direct cost.

| Measure | Value |
| :--- | ---: |
| Change-order estimated total cost (`$6,000 x 1.10`) | $6,600 |
| Revised contract revenue (`$100,000 + $10,000`) | $110,000 |
| Revised budget (`$84,700 + $6,600`) | $91,300 |
| Revised contract incl. tax (`$113,000 + $11,300`) | $124,300 |

Suppose the 30% deposit (`$33,900`) is paid, the 40% milestone (`$45,200`) was invoiced 35 days ago and remains unpaid, and the final draw is not yet invoiced: **Total Uncollected Cash** = `$45,200`, **Overdue Receivables** = `$45,200` (`OVERDUE 35 days`), and the job's **Remaining Balance** = `$124,300 - $33,900 = $90,400` (including unbilled work).

#### Example 4: Pre-Bid Discount & Risk Stress Test *(Complete Edition)*

On the same baseline quote (`$100,000` ex-tax revenue, `$42,000` materials, `$35,000` labor, 10% overhead -> `$84,700` cost, **15.3%** margin), the client asks for **10% off**, while materials risk rising **8%** and labor hours **10%**.

| Line | Baseline | Stressed |
| :--- | ---: | ---: |
| Revenue (ex-tax) | $100,000 | $90,000 |
| Materials | $42,000 | $45,360 |
| Labor | $35,000 | $38,500 |
| Overhead (10%) | $7,700 | $8,386 |
| **Total cost** | **$84,700** | **$92,246** |
| **Net profit / margin** | **$15,300 / 15.3%** | **-$2,246 / -2.5%** |

Profit wiped out: **114.7%**. Break-even price: `$92,246` ex-tax (`$104,238` incl. 13% tax). Against the default floors (15% safe / 5% walk-away), the verdict is **`WALK AWAY`**.

---

## Why "Understanding the Theory" Is Easy — But Building It Yourself Breaks

Once you see those blind spots, the principle sounds deceptively simple: *"Just put my price book, quotes, timesheets, material receipts, and client invoices into one spreadsheet and subtract costs from revenue."*

So why do so many contractors, estimators, and office managers spend weekends trying to build a connected job-costing sheet in Excel — only to end up with a fragile workbook they stop trusting mid-season?

**Because reliable estimating-to-cash job costing requires 7 interacting factors to stay synchronized at the same time:**

| Cross-Interacting Factor | What Goes Wrong in a DIY Spreadsheet | How This Workbook Handles It |
| :--- | :--- | :--- |
| **1. Multi-Line Quoting & Margin Math** | Hardcoding single-line bids or mixing up markup and gross margin breaks as soon as a quote spans multiple trades, materials, or negotiated price discounts. | `Quote_Builder` rolls multiple rows under one `Quote_ID`, calculates reverse gross-margin pricing before tax, and checks any custom `Price_Override_InclTax` against `BELOW COST` / `BELOW TARGET` rules. |
| **2. Live Price Book vs. Frozen Baselines** | Linking budgets to a central rate table silently rewrites historical job estimates whenever lumber or labor prices change; duplicating files breaks cross-job reporting. | Keeps one central `Material_DB` and `Labor_Rates` for new bids while allowing per-job baseline freezing via `Locked_Est_Cost` in `Approved_Jobs` with automatic drift alerts. |
| **3. Standard Estimates vs. Real Field Rates** | Forcing logs to use catalog prices hides supplier spikes and overtime rates; overwriting master prices corrupts every other active job. | `Labor_Log` and `Material_Usage` default to master rates automatically while providing optional `Actual_Hourly_Rate` and `Actual_Unit_Cost` columns per entry. |
| **4. Progress-Adjusted Forecasts** | Simple `Actual - Budget` formulas only turn red *after* the budget is gone, hiding runaway burn rates on half-finished jobs. | `Job_Cost_Engine` pulls milestone `Completion_Pct` from `Schedule` to compute earned revenue, profit to date, and `Actual / Progress` forecast cost at completion (firing `FORECAST OVERRUN` once past `Min_Progress`). |
| **5. Original Scope vs. Change Orders *(Complete)*** | Overwriting contract value with extras destroys original bid feedback; tracking extras in a separate file disconnects them from job margins and billing. | `Change_Order_Log` tracks `Pending / Approved / Rejected` extras separately, keeping the original baseline untouched while computing `Revised_Contract_Revenue` and `Revised_Budget` beside it. |
| **6. Paper Profit vs. Sub Bills & Collections *(Complete)*** | Profit tabs rarely distinguish earned revenue from billed draws, collected cash, and unpaid subcontractor/rental bills — masking cash crunches on profitable jobs. | `Sub_Equip_Log` folds ex-tax vendor bills into job costs (with configurable overhead) and tracks **Unpaid Vendor Bills**, while `Progress_Billing` reconciles payments against revised contracts to flag `OVERDUE n days` and **Total Uncollected Cash**. |
| **7. Broken IDs, Dirty Rows & Formula Drift** | One mistyped `Job_ID`, `Quote_ID`, or material code — or forgetting to drag formulas down on row 48 — quietly drops thousands of dollars from summary dashboards. | Dynamic-array formulas (`MAP`, `LAMBDA`, `XLOOKUP`, `FILTER`) auto-calculate new rows without dragging down, while `Link_Check`, `Quote_Check`, and `Data_Check` catch missing codes, missing schedules, costs on unstarted jobs, and uncollected closed jobs. |

---

## Everyday DIY Spreadsheets vs. This Workbook

| Real-World Challenge | Hand-Built Spreadsheets | This Connected Workbook |
| :--- | :--- | :--- |
| **Protecting Bid Margin** | Markup mistaken for margin; discounts agreed to on gut feel without checking break-even. | **Reverse-Margin Quoting + Stress Testing:** Calculates target-margin bids automatically (`Quote_Builder`) and models discount + cost shocks before signing (`Pricing_Stress_Test` in Complete). |
| **Catching Overruns Early** | Spend vs. budget looks "fine" until the job is 80% spent at 50% complete. | **Progress-Driven Early Warning:** Computes earned revenue and forecast cost at completion from `Schedule` milestones (`Job_Cost_Engine`). |
| **Keeping Baselines Intact** | Editing material rates rewrites past budgets; change orders overwrite original contract values. | **Locked Baselines + Revised Tracking:** Freezes signed budgets (`Locked_Est_Cost`) and tracks approved extras beside the original baseline (`Change_Order_Log` in Complete). |
| **Capturing True Job Costs** | Subcontractor bills, equipment rentals, permits, and actual material spikes get lost in separate folders. | **Unified `Job_ID` Cost Roll-Up:** Rolls actual labor, materials, overhead allocation *(plus subs, rentals, permits & disposal in Complete)* into one job P&L. |
| **Turning Profit into Cash** | Profitable jobs stall cash flow because milestone draws go out late or sit overdue unnoticed. | **Integrated Billing & Payables *(Complete)*:** Tracks deposits, draws, overdue aging, **Total Uncollected Cash**, and **Unpaid Vendor Bills** on `Profit_Dashboard`. |
| **Sending Clean Client Quotes** | Deleting hidden cost columns manually before printing risks leaking internal margins. | **One-Click Client Quotation *(Complete)*:** Prints a clean A4 PDF from the final quote price without exposing costs, overhead, or margin (`Client_Quote_PDF`). |
| **Cost, Setup & Data Ownership** | Free, but takes weeks to build/debug — while enterprise construction ERPs cost **$200–$500/month** in vendor-hosted cloud lock-in. | **Offline & Transparent:** Free Core access (or one-time purchase for Complete Edition), pre-built with zero macros and 100% local `.xlsx` data ownership. |

---

## Who Uses It and Where It Applies

**Intended users:** General contractors and home builders, residential remodelers, HVAC / plumbing / electrical (MEP) trade contractors, roofing / siding / painting / drywall crews, landscaping and concrete businesses, handyman and solo owner-operators, plus estimators, field project managers, and office administrators handling bids and billing.

**Supported scenarios**

- **Multi-phase residential and light-commercial job costing:** Estimate-vs-actual tracking, WIP progress forecasting, and margin control *(All Editions)*.
- **Kitchen, bath, and renovation quoting:** Unit-rate estimating from shared material and trade tables *(All Editions)*, plus formal change-order tracking and client-ready PDF quotes *(Complete Edition)*.
- **MEP service and installation tracking:** Crew hours, parts usage, and overhead recovery per job *(All Editions)*.
- **Subcontractor- and rental-heavy contracting:** Rolling third-party vendor bills, equipment rentals, permits, and disposal costs into job margins while tracking unpaid payables *(Complete Edition)*.
- **Milestone-billed projects and pre-bid negotiations:** Monitoring deposits, progress draws, overdue receivables, and client discount requests before signing *(Complete Edition)*.

### Scope and Boundaries

| Capability Area | Support Status | Notes |
| :--- | :---: | :--- |
| Lead-to-profit flow keyed by one `Job_ID` | Supported (All Editions) | Eliminates re-keying across sales, estimating, and field logs |
| Client-ready PDF quotation (`Client_Quote_PDF`) | Complete Edition | A4 format; prints up to 6 `Quote_Builder` rows (12 printed lines) per quote |
| Change orders, sub/equipment costs, progress billing, stress test | Complete Edition | Integrated into `Job_Cost_Engine` and `Profit_Dashboard` |
| Daily crew scheduling & coordination | Partial | `Schedule` tracks milestone dates, completion %, and overdue days; daily dispatch remains a team process |
| Retainage / holdback accounting | Partial (Complete Edition) | Can be recorded as a manual billing line; no automated retainage release rules |
| Bookkeeping ledger, bank reconciliation, payroll, tax filing | Not supported | Designed to work alongside your accounting and payroll software |
| Real-time cloud collaboration for 20+ concurrent users | Not supported | Better served by a database or SaaS construction ERP |
| Multi-currency or multi-tax-rate jobs within one file | Not supported | Single tax rate per workbook; the exchange-rate cell is reserved and unused |

---

## Technical Details

<details>
<summary>Click to expand: workbook architecture, central controls, module data dictionary, formula logic, validation rules, limitations, and sample pack</summary>

### Workbook Architecture (12 Shared Core Sheets + 5 Complete Edition Modules)

| Layer | Sheet | Edition | Role |
| :--- | :--- | :--- | :--- |
| **Master data & control** | `Settings` | Shared Core | Central rates, thresholds, and module switches *(rows `B8:B11` used in Complete)* |
| | `Material_DB` | Shared Core | Standard material catalog and unit costs (flags invalid prices) |
| | `Labor_Rates` | Shared Core | Tiered trade hourly rates (Senior / Expert, Standard Technical, Basic Labor) |
| **Sales & bidding** | `Lead_Tracker` | Shared Core | Sales pipeline, lead aging, and potential profit |
| | `Quote_Builder` | Shared Core | Multi-row estimating and margin pricing per `Quote_ID` |
| | `Pricing_Stress_Test` | Complete | Discount, material-inflation, and labor-overrun sandbox |
| | `Client_Quote_PDF` | Complete | Print-ready A4 client quotation hiding internal cost/margin |
| **Contract & execution** | `Approved_Jobs` | Shared Core | Contracted jobs, optional locked baseline, quote link check |
| | `Schedule` | Shared Core | Project milestones, completion %, overdue days |
| | `Labor_Log` | Shared Core | Actual crew hours and optional actual hourly rates |
| | `Material_Usage` | Shared Core | Actual material quantities and optional actual unit costs |
| | `Sub_Equip_Log` | Complete | Subcontractor, equipment rental, permit, and disposal invoices |
| | `Change_Order_Log` | Complete | Scope changes (`Pending / Approved / Rejected`), revised budget & revenue |
| | `Progress_Billing` | Complete | Deposits, milestone draws, final invoices, receipts, overdue aging |
| **Engine & analytics** | `Job_Cost_Engine` | Shared Core *(extended in Complete)* | Actual costs, variance, progress, forecast, data checks *(+ revised figures & billing in Complete)* |
| | `Profit_Dashboard` | Shared Core *(extended in Complete)* | Company profit, win rates, overruns *(+ uncollected cash, overdue AR, unpaid vendor bills in Complete)* |
| | `Customer_History` | Shared Core | Lifetime customer revenue, profit to date, margin, and tiers |

```text
Settings + Material_DB + Labor_Rates
              |
        Lead_Tracker -> Quote_Builder -> [Pricing_Stress_Test*] [Client_Quote_PDF*]
                              |
                         Approved_Jobs
        /       |        |          |              |                \
 Schedule  Labor_Log  Material_Usage  [Sub_Equip_Log*] [Change_Order_Log*] [Progress_Billing*]
        \       |        |          |              |                /
                      Job_Cost_Engine
                       /           \
              Profit_Dashboard   Customer_History

(* = Complete Edition module sheets)
```

### Central Controls (`Settings`)

| Cell | Parameter | Default | Edition | Used For |
| :--- | :--- | ---: | :--- | :--- |
| `B2` | Currency symbol | `$` | Shared Core | Display formatting |
| `B3` | Tax rate | 13.00% | Shared Core | Tax-inclusive / tax-exclusive conversion, quotes, change orders |
| `B4` | Overhead rate | 10.00% | Shared Core | Overhead allocation in estimates, actuals, and change-order costs |
| `B5` | Target margin | 25.00% | Shared Core | Suggested quote pricing and `Quote_Check` |
| `B6` | Overrun threshold | 5.00% | Shared Core | Cost overrun and forecast overrun alerts |
| `B7` | Exchange rate | 1.0000 | Shared Core | Reserved; **not used by any formula today** |
| `B8` | Quote validity (days) | 30 | Complete | "Valid Until" date on `Client_Quote_PDF` |
| `B9` | Sub & equipment costs in overhead base | Yes | Complete | Controls whether `Sub_Equip_Log` costs carry overhead allocation |
| `B10` / `B11` | Stress test safe / walk-away margin floor | 15% / 5% | Complete | Traffic-light verdict on `Pricing_Stress_Test` |
| `B12:B13` | Strategic / High-Value client min profit | $50,000 / $20,000 | Shared Core | `Customer_History` tier classification |
| `B14:B15` | Strategic / High-Value client min margin | 25% / 15% | Shared Core | `Customer_History` tier classification |
| `B16` | Early-warning minimum progress | 10% | Shared Core | Below this threshold, forecast displays `Too Early` |

### Optional Override Columns in Shared Core Sheets

Leaving these columns blank preserves default master-table and live-quote behavior:

- `Quote_Builder!P` (`Price_Override_InclTax`): enter an actual negotiated quote price to override the suggested price.
- `Approved_Jobs!M` (`Locked_Est_Cost`): paste the approved estimate as values to freeze the original budget baseline.
- `Material_Usage!H` (`Actual_Unit_Cost`): record the actual supplier unit cost instead of the standard catalog price.
- `Labor_Log!I` (`Actual_Hourly_Rate`): record the actual crew rate paid instead of the standard labor rate.

### Complete Edition Module Data Dictionary

- **`Change_Order_Log`** *(inputs `A:H`; calculated `I:M`)*: `CO_ID`, `Job_ID`, `CO_Date`, `Description`, `CO_Est_Direct_Cost`, `CO_Price_InclTax`, `Approval_Status` (`Pending / Approved / Rejected`), `Approval_Date`; calculated `CO_Price_ExTax`, `CO_Est_Total_Cost`, `CO_Est_Margin`, `Customer_Name`, `Link_Check`.
- **`Sub_Equip_Log`** *(inputs `A:H` and `J`; calculated `I`, `K`)*: `Entry_ID`, `Job_ID`, `Invoice_Date`, `Cost_Category` (`Subcontractor / Equipment Rental / Permit & Fee / Disposal`), `Vendor_Name`, `Invoice_No`, `Invoice_Amount`, `Paid_Status` (`Paid / Unpaid`), `Amount_Includes_Tax` (`Yes / No`); calculated `Link_Check`, `Cost_ExTax`.
- **`Progress_Billing`** *(inputs `A:H`; calculated `I:L`)*: `Bill_ID`, `Job_ID`, `Milestone_Type` (`Deposit / Milestone / Final`), `Invoice_Date`, `Due_Date`, `Amount_Due_InclTax`, `Amount_Received`, `Received_Date`; calculated `Balance`, `Days_Overdue`, `Payment_Status` (`PAID / NOT INVOICED / OVERDUE n days / Open`), `Link_Check`.
- **`Pricing_Stress_Test`**: select any `Quote_ID` and enter three shocks (price reduction %, material price increase %, labor-hours overrun %). Outputs baseline vs. stressed revenue, materials, labor, overhead, total cost, net profit, margin, profit wiped out %, break-even price (ex- and incl. tax), lowest price preserving the safe margin, maximum discount before break-even, verdict, and a 0%–25% concession ladder.
- **`Client_Quote_PDF`**: yellow editable cells for company name, contact line, payment terms, scope notes, and quote date (default `=TODAY()`); lookups reside in hidden columns `H:U`; print area is formatted to A4. Unit prices allocate the **final quote price** across lines in proportion to direct cost so internal costs, overhead, and margin are never printed (note: the ratio between material and labor lines still reflects your direct cost mix).

### Core & Extended Formula Logic

Formulas in the Excel workbooks use dynamic-array expressions (`MAP`/`LAMBDA` over row-bounded ranges) so new entries calculate automatically without manual fill-down.

```excel
# --- Shared Core Formulas ---
Total_Estimated_Cost   = (Material_Cost + Labor_Cost) * (1 + Overhead_Rate)
Suggested_Quote_Amount = Total_Estimated_Cost / (1 - Target_Margin) * (1 + Tax_Rate)
Final_Quote_Amount     = IF(override entered, override, Suggested_Quote_Amount)
Final_Margin           = (Final_Quote_Amount/(1+Tax_Rate) - Total_Estimated_Cost) / (Final_Quote_Amount/(1+Tax_Rate))

Contract_Revenue       = Contract_Amount / (1 + Tax_Rate)
Budget_Used            = IF(Locked_Est_Cost entered, Locked_Est_Cost, sum of quote Est_Total_Cost rows)

# Free Core Actuals & Baseline:
Overhead_Allocation    = (Actual_Material + Actual_Labor) * Overhead_Rate
Actual_Total_Cost      = Actual_Material + Actual_Labor + Overhead_Allocation
Cost_Variance          = Actual_Total_Cost - Budget_Used
Cost_Overrun_Alert     = IF(Budget_Used <= 0, "No Budget",
                            IF(Cost_Variance / Budget_Used > Overrun_Threshold, "COST OVERRUN", "On Budget"))

Progress_Pct           = Completed or Settled -> 100%; Not Started -> 0%;
                         else average Schedule Completion_Pct for the job (0 if none)
Earned_Revenue (Core)  = Contract_Revenue * Progress_Pct
Earned_Profit          = Earned_Revenue - Actual_Total_Cost
Contribution_Profit    = Earned_Revenue - (Actual_Total_Cost - Overhead_Allocation)
Forecast_Cost_at_Completion = IF(Progress_Pct >= Min_Progress, Actual_Total_Cost / Progress_Pct, Budget_Used)
Forecast_Overrun_Pct (Core) = Forecast_Cost_at_Completion / Budget_Used - 1
Early_Warning          = Closed | Not Started | No Budget | Too Early | FORECAST OVERRUN | On Track

# --- Complete Edition Extensions ---
Sub_Equip_Cost         = sum of Cost_ExTax for the job
Overhead_Allocation    = (Actual_Material + Actual_Labor + IF(Settings!B9="Yes", Sub_Equip_Cost, 0)) * Overhead_Rate
Actual_Total_Cost      = Actual_Material + Actual_Labor + Sub_Equip_Cost + Overhead_Allocation

CO_Est_Total_Cost      = CO_Est_Direct_Cost * (1 + Overhead_Rate)               # Approved COs only below
Revised_Contract_Revenue = Contract_Revenue + sum(approved CO_Price_ExTax)
Revised_Budget         = Budget_Used + sum(approved CO_Est_Total_Cost)
Revised_Overrun_Alert  = No Budget | COST OVERRUN (Actual - Revised_Budget > threshold) | On Budget

Earned_Revenue (Complete)   = Revised_Contract_Revenue * Progress_Pct
Forecast_Cost_at_Completion = IF(Progress_Pct >= Min_Progress, Actual_Total_Cost / Progress_Pct, Revised_Budget)
Forecast_Overrun_Pct (Comp) = Forecast_Cost_at_Completion / Revised_Budget - 1

Revised_Contract_InclTax = Contract_Amount + sum(approved CO_Price_InclTax)
Collected_Pct          = Amount_Received_for_job / Revised_Contract_InclTax
Remaining_Balance      = Revised_Contract_InclTax - Amount_Received_for_job
Total Uncollected Cash = sum of Balance on invoiced lines where Balance > 0
Overdue Receivables    = sum of Balance on invoiced lines past Due_Date
Unpaid Vendor Bills    = sum of Invoice_Amount where Paid_Status = "Unpaid"

# Pricing Stress Test:
Revenue1 = Final_Quote/(1+Tax) * (1 - Price_Cut)
Cost1    = (Material*(1+Mat_Rise) + Labor*(1+Hours_Overrun)) * (1 + Overhead_Rate)
Margin1  = (Revenue1 - Cost1) / Revenue1;   Break-even price (ex-tax) = Cost1
```

In the Complete Edition's `Profit_Dashboard`, **Projects Over Budget** reads `Revised_Overrun_Alert` so approved change orders update the budget before an overrun is counted; the original-baseline `Cost_Overrun_Alert` remains visible per job in `Job_Cost_Engine`.

### Input and Validation Rules

| Field / Area | Rule | Impact If Broken |
| :--- | :--- | :--- |
| `Job_Status` | Must be `Not Started`, `In Progress`, `Completed`, or `Settled` (dropdown) | Progress and alerts treat unrecognized text as "In Progress" |
| `Lead_Status` | Must be `Following Up`, `Quoted`, `Won`, or `Lost` (dropdown) | Win rate and pipeline aging miscalculate |
| `Completion_Pct` (`Schedule`) | Decimal between `0` and `1` (`100% = 1`) | Progress, earned revenue, and forecast miscalculate |
| `Approval_Status` *(Complete)* | Only `Approved` counts toward revised contract and budget (`Pending` / `Rejected` excluded) | Revised contract and budget will be understated |
| `Amount_Due_InclTax` / `Amount_Received` *(Complete)* | Enter tax-inclusive amounts to match `Contract_Amount` | Collected % and remaining balance will be distorted |
| `Invoice_Amount` + `Amount_Includes_Tax` *(Complete)* | Set `Yes` when vendor invoices include sales tax | Ex-tax job cost will be overstated |
| Master Codes & IDs | `Material_Code`, `Labor_Code`, `Job_ID`, and `Quote_ID` must exist in their master sheets | `Link_Check`, `Data_Check`, or `Quote_Check` flags the row; costs do not roll up |
| Calculated Columns | Do not paste over formulas; keep dynamic-array spill ranges clear | `#SPILL!` errors or broken calculations |
| Excel Version & Calculation Mode | Microsoft 365 / Excel 2021+ with Automatic Calculation on | `MAP`/`LAMBDA` unsupported in older versions; manual mode delays updates |

### Known Limitations to Be Aware Of

- **Progress relies on unweighted milestone estimates:** `Progress_Pct` is a simple average of a job's `Schedule` rows. Jobs without schedule rows show `0%` progress and trigger a `Data_Check` flag.
- **Overhead is an allocation, not actual overhead accounting:** Overhead scales as a percentage of direct cost (including in `Pricing_Stress_Test`). Use `Contribution_Profit` to inspect profit before overhead.
- **Optional actual prices default to the live price book:** Leaving `Actual_Unit_Cost` or `Actual_Hourly_Rate` blank uses the current master rate, so later edits to `Material_DB` or `Labor_Rates` restate those historical rows.
- **Baseline locking is manual:** Copy and paste values into `Locked_Est_Cost` after signing; until then the status reads `LIVE - not locked`.
- **Change-order cost recognition *(Complete)*:** Approved change orders enter earned revenue immediately via progress, whereas actual costs appear only when corresponding labor, material, or subcontractor rows are logged.
- **Billing totals vs. remaining balance *(Complete)*:** **Total Uncollected Cash** counts *invoiced* lines only, while a job's **Remaining Balance** includes work not yet invoiced (including approved change orders without a billing row).
- **Quotation PDF capacity *(Complete)*:** `Client_Quote_PDF` prints up to 6 `Quote_Builder` rows per quote and displays a warning if additional rows exist.
- **Single tax rate:** One sales tax rate applies workbook-wide; recoverable-tax accounting is out of scope.

### Sample Data & Alert Test Cases *(Bundled with Complete Edition)*

The Complete Edition package includes **`Sample_Data_Pack.xlsx`** (matching the exact sheet names and cell addresses of the Complete Edition workbook). It covers all key alert combinations: stale leads, below-cost quotes, locked vs. drifting baselines, overruns explained and unexplained by change orders, forecast overruns, overdue invoices, unpaid vendor bills, and `Data_Check` flags. Paste the sample tables into a working copy of the Complete Edition to preview every alert rule in action.

### Browser Trial Experience Implementation Note

The [GitHub Pages trial experience](https://hyvoid.github.io/construction-Contractor-Estimating/) is a lightweight, client-side interactive demo intended solely to illustrate the estimating, overhead allocation, and gross-margin pricing workflow in a browser. It does not persist multi-job databases, run the 12-sheet or 17-sheet Excel calculation engine, or replicate the workbook's export, billing, or auditing modules.

### Recommended Review Cadence

| Frequency | Sheets to Review | Focus |
| :--- | :--- | :--- |
| **Daily** | `Schedule`, `Labor_Log`, `Material_Usage` *(+ `Sub_Equip_Log` in Complete)* | Overdue milestones, missing hours, materials, or vendor entries |
| **Weekly** | `Lead_Tracker`, `Profit_Dashboard` *(+ `Progress_Billing` in Complete)* | Pipeline aging, forecast overruns, margin to date *(+ uncollected cash, overdue receivables, unpaid vendor bills)* |
| **Per change request** *(Complete)* | `Change_Order_Log` | Price and obtain approval before executing extra scope |
| **Per project** | `Job_Cost_Engine` | Original vs. revised variance, forecast at completion, `Data_Check` flags |
| **Monthly** | `Profit_Dashboard`, `Customer_History` | Company profitability and customer tier contribution |
| **Quarterly** | `Settings`, `Material_DB`, `Labor_Rates` | Standard costs, trade rates, overhead allocation, thresholds |

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. Whether you use the Free Core Edition or the Complete Edition, you can ask questions, suggest improvements, report issues, or follow product updates through the links below.

- **Questions & workflow fit:** [Ask a question](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions) *(free users are welcome to claim the workbook directly in [the Workshop](https://theseusworkshop.com/). Prefer a Google Sheets copy? Leave your email address and repository name `construction-Contractor-Estimating` here to receive a free Google Sheets link within 24 hours)*
- **Ideas & improvements:** [Suggest an improvement](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or issue:** [Open the product issue form](https://github.com/HyVoid/construction-Contractor-Estimating/issues/new?template=bug-report.yml) *(please note your edition—Free Core or Complete—plus workbook version, affected sheet, expected vs. actual result, and reproducible steps)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

_Privacy reminder: Share anonymized or sample numbers only. Do not post client names or contact details, job-site addresses, signed contracts, live bids, invoices or payment records, bank details, employee timesheets, subcontractor rates, or supplier invoices. If you request a Google Sheets link in public Discussions, use an email address you are comfortable posting publicly or a secondary inbox._

---

## About Theseus Workshop

**Practical Tools for Clearer Business Decisions.**

Theseus Workshop turns recurring operational and industry logic into editable, unlocked Excel workbooks and operational guides. We build focused spreadsheet systems for teams and independent operators who need traceable calculations in familiar tools.

- **Get this workbook (Free Core & Complete Edition):** [View Construction Contractor Estimating & Job Costing in the Workshop](https://www.theseusworkshop.com/l/njmty?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=contractor-operations-profitability)
- **Explore all nine domains on GitHub:** [Business Decision Toolbox](https://github.com/HyVoid/business-decision-toolbox)
- **Publisher standards and background:** [About Theseus Workshop](https://github.com/HyVoid/HyVoid)

### Companion Tools

- **[UK-residential-construction-estimating](https://github.com/HyVoid/UK-residential-construction-estimating):** Separates physical building quantities from volatile trade rates and site preliminaries for tender budgets and client quotations.
- **[rolling-cashflow-forecast](https://github.com/HyVoid/rolling-cashflow-forecast):** Forecasts forward-looking business liquidity, pairing naturally with job profit and collections tracking when planning weeks ahead.
- **[real-estate-development-feasibility-excel](https://github.com/HyVoid/real-estate-development-feasibility-excel):** Screens land comparables and construction costs against profit-on-cost thresholds before a project starts.
- **[Personal-Business-Dual-Track-Budget-Manager](https://github.com/HyVoid/Personal-Business-Dual-Track-Budget-Manager):** Keeps personal and business cash flows in separate budget tracks, well suited to solo contractors and owner-operators.
- **[freight-forwarder-job-costing-excel](https://github.com/HyVoid/freight-forwarder-job-costing-excel):** Applies the same job-level revenue, cost, and margin reconciliation model to freight bookings for firms that also run logistics operations.

---

## License

- **Free Core Edition workbook, interactive browser trial code, and repository documentation:** Released under the **Apache License 2.0** (see the repository's `LICENSE` file). You may use, modify, reproduce, and distribute these covered materials in accordance with the license.
- **Complete Edition workbook (17 sheets) and bundled `Sample_Data_Pack.xlsx`:** Distributed as a commercial product through the [Theseus Workshop Product Page](https://www.theseusworkshop.com/l/njmty?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=contractor-operations-profitability) under the commercial end-user license terms shown at purchase. These commercial files are not covered by the Apache License 2.0.

---

## Keep Thinking with Theseus Workshop

Every repository in Theseus Workshop documents the logic behind a recurring operational decision. Pick up where it helps most:

1. **Put this method to work:** [View Construction Contractor Estimating & Job Costing in the Workshop](https://www.theseusworkshop.com/l/njmty?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=contractor-operations-profitability) to compare Free Core and Complete editions, inspect workbook previews, and download the editable Excel workbook.
2. **Read the logic behind the numbers:** [Explore Construction & Project Controls in the Journal](https://blog.theseusworkshop.com/solutions/construction-project-controls) for operational guides on scheduling rules, progress measurement, and construction cash curves.
3. **Look through other operational domains:** [Browse the Workshop](https://theseusworkshop.com/) to inspect editable workbooks and free starter sheets across nine domains. Buying is optional.
4. **Follow for the long term:** [Subscribe by email](https://theseusworkshop.com/subscribe) or follow the [RSS feed](https://blog.theseusworkshop.com/feed.xml) for quiet notes on new operational guides, free starter sheets, and domain workbooks.

---

**Theseus Workshop**  
*Stay Curious. Choose Thoughtfully. Deliver Reliably.*

Build the judgment everyday work rarely teaches.  
**Keep thinking with Theseus Workshop.**
