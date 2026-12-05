# Construction Job Costing Excel Template & Contractor Estimating Spreadsheet (Lead-to-Profit CRM System)

<img width="2880" height="1228" alt="image" src="https://github.com/user-attachments/assets/9ddabd3f-ffc4-4a6c-937f-fbbc3c2c2e8a" />

![License](https://img.shields.io/badge/License-Apache%202.0-blue.svg)
![Platform](https://img.shields.io/badge/Platform-Free%20Web%20App%20%2B%20Excel%20Download-green.svg)
![Tool Type](https://img.shields.io/badge/Tool%20Type-Construction%20Job%20Costing%20%26%20Quote%20Builder-orange.svg)

**You don't need a $500/month construction ERP—or an accounting degree—to know whether your jobs actually make money.**

Most small contractors are stuck between two frustrating choices: duct-taping five disconnected spreadsheets together (and finding out too late that a job lost money), or paying thousands a year for bloated enterprise software built for 100-person companies.

This all-in-one **Construction Job Costing Excel Template**, **Contractor Estimating Spreadsheet**, and **Lead-to-Profit CRM System** sits cleanly in the middle. Built around a single **Unified `Job_ID`**, it turns expert operational logic into a plug-and-play Excel workbook you can run in 60 seconds—connecting **Sales Leads -> Standardized Quotes -> Approved Budget Baseline -> Field Labor & Materials -> Live Job Cost Variance -> True Net Profit -> Customer Lifetime Value (LTV).**

> 🌐 **Try the Core Math Free (Browser Calculator, No Signup):** [Launch Interactive Contractor Estimating & Job Costing Web App](https://hyvoid.github.io/construction-job-costing-excel-template/)  
> 👀 **Inspect the Full Structure First:** [Preview the Spreadsheet Layout on Google Sheets](https://docs.google.com/spreadsheets/d/11SgOzJ9AbEpm-k-HwzQkvadHOMhK77PG/edit?usp=sharing&ouid=108770714531989318327&rtpof=true&sd=true)  
> 📥 **Get the Ready-to-Run Offline Excel System:** [Download the Full Unlocked Excel Template (One-Time Purchase · Actively Maintained · 30-Day Money-Back Guarantee)](https://www.theseusworkshop.com/l/njmty?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=contractor-operations-profitability)  
> 📖 **New to Job Costing Math?** [Read the 4 Hidden Profit Leaks & Why Scattered Spreadsheets Fail](#the-business-logic--methodology)

---

<a id="the-business-logic--methodology"></a>
## Why Busy Contractors Still Lose Money (The Business Logic Most Beginners Miss)

Many skilled tradespeople work 60+ hours a week, stay booked out for months, and still wonder at year-end why the bank account barely grew.

When a busy contracting business struggles to keep cash, **it is rarely a craftsmanship problem—it is a disconnected-workflow problem.** Because quotes, field timesheets, supply receipts, and customer history live in separate places, four predictable blind spots quietly drain **10% to 25% of your net profit**:

### Blind Spot 1: The "Markup vs. Margin" Pricing Trap
* **The Real-World Math:** Adding a **20% markup** to your costs does **not** give you a **20% profit margin**—it only gives you a **16.67% margin**. If your overhead is 15%, a 20% markup leaves you with just **1.67% net profit** before a single unexpected delay or extra trip to the supply house.
* **How the System Protects You:** Instead of rough markups, `Quote_Builder` uses true **Gross Margin Reverse Calculation** (`Total Estimated Cost / (1 - Target Margin %)`), mathematically protecting your target profit before taxes are added.

### Blind Spot 2: The Invisible Overhead Leak
* **The Real-World Math:** If you only quote direct materials and crew wages, you are paying for truck fuel, liability insurance, tool wear, phone plans, and office admin out of your own pocket.
* **How the System Protects You:** Both `Quote_Builder` (during estimating) and `Job_Cost_Engine` (during execution) automatically apply your global **Overhead Allocation Rate** from `Settings`, so every job pays its fair share of running the business.

### Blind Spot 3: The "Rearview Mirror" Delay (No Estimate-to-Actual Feedback Loop)
* **The Real-World Math:** If quotes sit in one file, crew hours sit on paper timesheets, and material receipts live in a glovebox until tax season, **100% of your chance to fix a cost overrun is already gone.** Worse, your actual costs never feed back to improve your next estimate.
* **How the System Protects You:** Every approved contract receives a permanent `Job_ID` that locks in the original bid baseline. As field hours (`Labor_Log`) and materials (`Material_Usage`) are recorded, `Job_Cost_Engine` compares live spending against your estimate and triggers **automatic Cost Overrun Alerts** while you can still intervene.

### Blind Spot 4: The "Busy Repeat Client" Illusion
* **The Real-World Math:** A repeat client giving you **$100,000** in work at a **4% net margin** (`$4,000` profit) ties up your crew and cash flow while putting less money in your pocket than a **$25,000** client at a **25% margin** (`$6,250` profit).
* **How the System Protects You:** `Customer_History` replaces gut feelings with hard numbers—showing total jobs, real net profit, and average margin per client so you know exactly who deserves priority next season.

---

### Why Knowing the Formula Isn't Enough: The Multi-Factor Execution Trap

Here is the honest truth most free templates gloss over: **understanding job costing theory takes 5 minutes; keeping all the moving parts accurate across live projects is where DIY spreadsheets break down.**

The hard part of running a contracting business isn't writing an Excel formula—**it is connecting the business logic across the entire project lifecycle without letting one missed variable corrupt your profit:**

1. **Tax-inclusive quotes** must convert cleanly to **tax-exclusive revenue** before calculating margin (otherwise sales tax creates fake "profit").
2. **Shared price books (`Material_DB` & `Labor_Rates`)** must sit in one place—so when lumber or crew rates change, every new quote and cost record updates consistently instead of relying on memory or different estimators guessing different numbers.
3. **Approved bid baselines** must stay locked once work begins—if you overwrite your estimate sheet mid-job, you erase your budget-vs.-actual benchmark.
4. **Overhead percentages** must stay identical across both upfront quotes and actual field costs—otherwise you are comparing apples to oranges.
5. **Every new row** of leads, timesheets, or material draws must auto-calculate without forcing you to drag formulas or debug broken `#REF!` errors at 10 PM.

> **Real-World Reality Check (From Our Built-In Example):**  
> A contractor signs a **$113,000** tax-inclusive contract (`$100,000` pre-tax revenue) expecting a healthy **15.3% margin (`$15,300` profit)**. During execution, materials creep up by `$5,000`, labor slips by `$5,000`, and allocated overhead rises by `$1,000`. On paper, the job still looks "profitable"—**until `Job_Cost_Engine` reveals your actual margin collapsed from 15.3% to 4.3% (`$4,300` profit) with a 12.99% cost overrun.** Without a connected baseline, you wouldn't notice that `$11,000` leak until weeks after the final check cleared.

**You shouldn't have to become an Excel programmer—or spend thousands a year on enterprise ERP—just to run your jobs with pro-level clarity.**

---

## Built Around One Job Lifecycle (Enter Data Once, Reuse Everywhere)

You don't need *more* spreadsheets—you need **one connected workflow** where every job gets its own "ID card" (`Job_ID`). Enter your numbers once at the source, and let the workbook handle the cross-sheet math, cost rollups, and management reporting automatically:

```text
MASTER PRICE BOOK (Update Once -> Powers Everything)
Settings (Tax / Overhead / Target Margin / Overrun Alert) + Material_DB + Labor_Rates
                                       |
                                       v
[1] Lead_Tracker          -> Log inquiries, pipeline aging & projected profit
         |
         v
[2] Quote_Builder         -> Pull standard rates + overhead + target margin -> Exact tax-inclusive quote
         |
         v
[3] Approved_Jobs         -> Lock winning contract value & original budget baseline under one Job_ID
         |
         +---> [4a] Schedule        -> Track milestones & automatic overdue alerts
         +---> [4b] Labor_Log       -> Turn field hours into dollar costs automatically
         +---> [4c] Material_Usage  -> Turn material draws into dollar costs automatically
         |
         v
[5] Job_Cost_Engine       -> Live Estimate vs. Actual Variance + Automatic Cost Overrun Alerts
         |
         +---> [6] Profit_Dashboard -> Owner cockpit: real profit, margin & overrun count
         +---> [7] Customer_History -> Repeat client profit contribution & LTV value tiers
```

### Beyond Data Entry: 4 Owner Decisions Answered Automatically

This workbook isn't just a digital logbook—it is your operational co-pilot designed to answer the four questions every growing contractor actually needs to know:

1. **Which jobs are truly making money—and which ones are quietly bleeding?** (`Job_Cost_Engine` + `Profit_Dashboard`)
2. **Are our estimates consistently accurate, or are we underpricing certain work?** (`Approved_Jobs` Baseline vs. Actual Variance)
3. **Which repeat clients drive real net profit vs. just keeping us busy?** (`Customer_History` LTV Tiers)
4. **Which active leads and overdue milestones need attention today?** (`Lead_Tracker` + `Schedule`)

### Stop Being a Data Mule: Everyday Pain Points -> Automated Fixes

| Everyday Contractor Headache | Automated Module | How the System Solves It Automatically |
| :--- | :--- | :--- |
| **"I type the same job and client info into 5 different files."** | Unified `Job_ID` Flow | Enter source records once; downstream quotes, schedules, cost sheets, and customer history pull the data automatically. |
| **"Every quote takes forever because I look up material and labor rates from scratch."** | `Quote_Builder` + `Material_DB` + `Labor_Rates` | Build your own 1-page Master Price Book once so anyone on your team produces consistent, margin-protected quotes in under 60 seconds. |
| **"Once a job starts, nobody remembers our original cost baseline."** | `Approved_Jobs` + `Schedule` | Locks the winning quote's exact estimated cost under a permanent `Job_ID` alongside milestone dates and overdue flags. |
| **"Paper timesheets and supply receipts take hours to tally—and still get lost."** | `Labor_Log` + `Material_Usage` | Matches every logged crew hour and material unit to its `Job_ID` and calculates live dollar costs via pre-built lookups. |
| **"I only find out a job lost money weeks after we finish and get paid."** | `Job_Cost_Engine` + `Profit_Dashboard` | Aggregates actual labor, materials, and overhead in real time against your locked baseline and flashes **Overrun Alerts** early. |
| **"We have years of past jobs, but zero organized client history for future bidding."** | `Customer_History` | Automatically accumulates each customer's project count, total revenue, real net profit, and average margin for smarter future quotes. |

---

## Honest Scope Check: What This Excel System Solves (And What It Doesn't)

We believe great tools are honest about their boundaries. This workbook is deliberately engineered as a **lightweight, single-owner or small-team operational decision system**—not a bloated enterprise ERP.

| Business Challenge | Can This Excel System Solve It? | Straightforward Explanation |
| :--- | :---: | :--- |
| **Eliminating duplicate data entry across leads, quotes, jobs & profit** | ✅ **Yes (Built-In)** | Unified `Job_ID` connects the entire project chain automatically. |
| **Standardizing quotes using shared material & labor rate tables** | ✅ **Yes (Built-In)** | `Material_DB` and `Labor_Rates` keep pricing fast and consistent. |
| **Tracking actual labor/material costs & live budget-vs.-actual variance** | ✅ **Yes (Built-In)** | `Labor_Log`, `Material_Usage`, and `Job_Cost_Engine` roll up costs automatically. |
| **Building automatic profit dashboards & repeat-customer history** | ✅ **Yes (Built-In)** | `Profit_Dashboard` and `Customer_History` update dynamically with zero manual summarizing. |
| **Crew communication & resolving on-site scheduling conflicts** | ⚠️ **Partially (Management Habit)** | `Schedule` tracks dates and flags overdue milestones, but day-to-day crew coordination still relies on your team communication. |
| **Real-time 50-person multi-user editing & role permissions** | ❌ **Out of Scope** | Best handled by a dedicated cloud database or SaaS platform. |
| **Enterprise ERP procurement, automated payroll & tax filing** | ❌ **Out of Scope** | Keep your dedicated payroll/bookkeeping software for tax compliance; use this workbook to control job profitability. |

*If you need an enterprise ERP for 50 concurrent office users, please skip this template. If you are a solo contractor, remodeler, or small-to-medium crew tired of flying blind on scattered spreadsheets, this is built directly for you.*

---

## Pro-Level Clarity in 60 Seconds (Without Becoming an Excel Expert)

Go from late-night receipt math to clean, executive-level job control in four quick steps:

1. **Set 6 Global Rules Once (`Settings`):** Enter your **Currency Symbol, Tax Rate, Overhead Rate, Target Profit Margin, Overrun Alert Threshold (%), and Exchange Rate**. Every quote, cost engine, and dashboard across all 12 sheets updates automatically.
2. **Paste Your Price Book (`Material_DB` & `Labor_Rates`):** Enter your standard material unit costs and crew hourly rates once. Update a price here anytime and all future quotes and cost logs stay accurate.
3. **Log Daily Activity:** Track inquiries, generate tax-inclusive quotes in 1 minute, assign a `Job_ID` upon approval, and drop in crew hours and material draws as work progresses.
4. **Act on Instant Signals:** Open `Profit_Dashboard` and `Job_Cost_Engine` to spot stalled leads, bleeding budgets, and top-profit clients in under 60 seconds—then get back to real job-site work with total peace of mind.

### Why Everyday Contractors Love This Workflow

* **Quote Like a $5M Company in Under 1 Minute:** Stop guessing quotes on the back of a napkin. Deliver clean, mathematically sound, tax-inclusive bids that protect your margin and boost client confidence.
* **Zero Formula Dragging or `#REF!` Headaches:** Powered by modern Excel dynamic-array logic (`XLOOKUP`, `MAP`, `LAMBDA`, `FILTER`), calculations expand automatically as you add new jobs and rows. Just paste your data and go.
* **Spend a Little, Protect Thousands:** Preventing just *one* missed overhead calculation or quiet cost overrun pays for this workbook 20x over—while saving $2,400–$6,000/year compared to construction SaaS subscriptions.
* **100% Local & Private:** Your crew wage rates, vendor pricing, markups, and client lists stay strictly on your own hard drive—never locked behind a recurring cloud paywall.
* **Actively Maintained Flagship Tool + 30-Day Guarantee:** Continuously refined based on real contractor feedback and backed by a **30-day, no-questions-asked 100% money-back guarantee**.

---

## Who This Is Built For (Trade-Specific Use Cases)

Designed for hands-on builders, specialty trades, and small-to-medium operations teams who want instant financial clarity without enterprise overhead:

* **General Contractors (GC) & Home Builders** (`General Contractor Estimating & Budget vs. Actual Template`): Lock in multi-phase residential or light-commercial baselines and spot subcontractor or material overruns before final billing.
* **Home Remodelers & Renovation Contractors** (`Remodeling Cost Estimator & Project Profit Tracker`): Price kitchen, bath, and whole-home renovations accurately by linking `Material_DB` and `Labor_Rates` directly to quotes.
* **HVAC, Plumbing & Electrical Subcontractors** (`MEP Trade Service & Project Costing Spreadsheet`): Track high-volume service calls and installations, compare quoted vs. actual field hours, and protect margins on parts and equipment.
* **Roofing, Siding, Painting & Drywall Contractors** (`Material Takeoff & Labor Hour Costing Calculator`): Stop material waste and crew labor creep from silently eating your profit by logging daily consumption per `Job_ID`.
* **Landscaping, Hardscaping & Concrete Contractors** (`Outdoor Construction Quote Builder & Crew Time Tracker`): Calculate overhead allocation and target profit margins in seconds during peak busy seasons.
* **Handyman Businesses & Solo Owner-Operators** (`Simple Contractor CRM, Quote Generator & Job Profit Tracker`): Stop pricing from gut feelings. Turn inquiries into professional, margin-protected quotes and know your exact take-home profit on every job.
* **Construction Estimators & Field Project Managers** (`Work-in-Progress [WIP] Cost Variance & Margin Dashboard`): Align the estimating desk and the field crew around one shared, unchangeable budget baseline.

---

## Try Before You Buy: Interactive Demo, Preview & 3-Way Comparison

See exactly how the logic works before spending a dollar:

1. **Test the Quoting & Margin Math Live (Free, No Signup):** [Launch the Interactive Contractor Estimating & Job Costing Web App](https://hyvoid.github.io/construction-job-costing-excel-template/)  
   *Experience how fast accurate estimating feels in your browser—then bring the full 12-sheet connected lifecycle home to Excel for live job tracking, overrun alerts, and customer LTV history.*
2. **Inspect the Workbook Layout First:** [View the Read-Only Spreadsheet Preview on Google Sheets](https://docs.google.com/spreadsheets/d/11SgOzJ9AbEpm-k-HwzQkvadHOMhK77PG/edit?usp=sharing&ouid=108770714531989318327&rtpof=true&sd=true)  
   > *Compatibility Note:* Because this workbook uses modern Microsoft Excel dynamic-array functions (`MAP`, `LAMBDA`, `XLOOKUP`), Google Sheets preview may occasionally display `#NAME?` warnings. These are preview-only platform differences—opening the downloaded `.xlsx` file in Microsoft Excel (365 / 2021+) runs all formulas smoothly out of the box.
3. **Download the Complete Offline Excel System:** [Get Instant Access on Theseus Workshop (One-Time Purchase · 30-Day Money-Back Guarantee)](https://www.theseusworkshop.com/l/njmty?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=contractor-operations-profitability)

### How It Compares: DIY Spreadsheets vs. This Connected System vs. Enterprise ERP

| Comparison Factor | Typical DIY Spreadsheets | **This Connected Excel System** | Enterprise Construction ERP |
| :--- | :--- | :--- | :--- |
| **Total Cost** | Free (but costly in hidden profit leaks & late-night hours) | **One-Time Purchase (Own Forever)** | $200–$500/month ($2,400–$6,000/yr) |
| **Setup & Learning Curve** | Weeks of trial-and-error & debugging formulas | **Ready in 60 Seconds (Paste & Go)** | Weeks/months of onboarding & training |
| **Lead-to-Profit Connection** | Disconnected files; constant copy-pasting | **100% Connected via Unified `Job_ID`** | Connected, but buried in complex menus |
| **Estimate-to-Actual Feedback** | Usually calculated weeks late (or never) | **Live Variance + Automatic Overrun Alerts** | Live, but requires full admin staff |
| **Pricing Consistency** | Hardcoded numbers that break when costs rise | **Central `Settings`, `Material_DB` & `Labor_Rates`** | Centralized, often locked behind tiers |
| **Data Privacy & Ownership** | Local, but fragile | **100% Local Offline Excel (Full Control)** | Cloud-locked; lose access if you cancel |

---

## About Theseus Workshop

**Theseus Workshop** was built on a simple belief: **you shouldn't need an MBA, a consulting firm, or a $500/month enterprise software stack to make expert-level business decisions.**

Whether you are managing jobs in **construction**, forecasting **cash flow**, coordinating **supply chains**, optimizing **lean production**, or handling **cost allocation and compliance**, we take proven operational frameworks used by top professionals and pack them into **simple, grab-and-go Excel systems** that everyday business owners can actually use.

Every tool in our catalog answers one practical question:

> *"What exact numbers need to be connected in one place so you can make your next business decision confidently in under 60 seconds?"*

### Ready to Take Control of Your Job Profits?
* 🧪 **Test Drive Free in Browser:** [Launch Interactive Construction Job Costing Calculator](https://hyvoid.github.io/construction-job-costing-excel-template/)
* 📥 **Get the Full Offline Excel System:** [Download the Construction Job Costing & Quote Builder Workbook (30-Day Money-Back Guarantee)](https://www.theseusworkshop.com/l/njmty?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=contractor-operations-profitability)
* 🏛️ **Explore the Full Toolkit Store:** [Browse All Ready-to-Use Business & Operations Excel Systems at TheseusWorkshop.com](https://www.theseusworkshop.com)

---

## Technical Details & Architecture Deep-Dive

Want to audit every sheet, formula, validation rule, and accounting assumption before downloading? Expand the full technical documentation below.

<details>
<summary>Click to expand full technical architecture, formula logic & operating manual</summary>

### Workbook Architecture

The workbook consists of **12 core sheets** organized into three functional layers. The architecture separates controlled master data from operational records and downstream calculations, maintaining a clean directional flow from input -> calculation -> output.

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

The central design principle is **Unified Master Key**: `Job_ID` links the approved job to schedule records, labor records, material usage, and the job-cost engine. This eliminates the data-island problem between commercial planning and project execution.

### Central Control Layer

`Settings` is the workbook's single point of maintenance.

The defined parameters are:

| Cell | Parameter | Default | Used For |
|---|---|---:|---|
| `B2` | Default Currency Symbol | `$` | Monetary presentation |
| `B3` | Tax Rate | `13.00%` | Tax-inclusive / tax-exclusive conversion |
| `B4` | Overhead Rate | `10.00%` | Indirect cost allocation |
| `B5` | Target Margin | `25.00%` | Quote and opportunity profitability |
| `B6` | Overrun Threshold | `5.00%` | Project cost warning |
| `B7` | USD/CAD Exchange Rate | `1.0000` | Reserved currency conversion |

These values are deliberately centralized. Downstream formulas reference `Settings` rather than hardcoding values such as `0.13`, `0.10`, or `0.25`. The implementation cross-check confirms that the tax, overhead, target margin, and overrun parameters propagate across all relevant calculation modules.

### Three Traps That Catch Even Experienced Contractors

#### Trap 1 — Treating the Original Quote Margin as the Current Project Margin

1. **Decision made:** A project was accepted because the estimate showed an acceptable target margin.
2. **Hidden assumption:** The original estimate is treated as if it remains representative after execution begins.
3. **What changes the decision:** Actual labor hours and material consumption can exceed the original assumptions.

```text
Original Estimate -> Target Margin -> Project Approved
Actual Execution  -> Higher Labor + Material Cost -> Lower Actual Margin
```

4. **Why the reasoning fails:** The original quote represents a planned cost structure—not evidence of actual consumption.
5. **Corrected reasoning:** Keep the estimated cost as a baseline and calculate actual cost independently from `Labor_Log` and `Material_Usage`.
6. **Corrected decision:** Monitor the project for margin deterioration while corrective action is still possible.

<details>
<summary>Formula logic</summary>

The actual profitability chain is:

```text
Contract Revenue - Actual Total Cost = Actual Profit
Actual Profit / Contract Revenue     = Actual Margin
```

The implementation defines contract revenue on a tax-exclusive basis:

```excel
=Contract_Amount/(1+Settings!$B$3)
```

Actual profit is then calculated as tax-exclusive contract revenue less actual total cost.

</details>

#### Trap 2 — Judging Project Profitability From Direct Costs Alone

1. **Decision made:** Material and labor costs appear to remain below contract revenue, so the project is considered healthy.
2. **Hidden assumption:** Direct labor and material are treated as the complete economic cost of the project.
3. **What changes the decision:** Indirect management costs are not visible in direct project expenditure but still need to be allocated.
4. **Why the reasoning fails:** The workbook's commercial model defines project cost as direct material + direct labor + allocated overhead.
5. **Corrected reasoning:** Apply the centralized overhead rate consistently to the direct-cost base.
6. **Corrected decision:** Project margin is evaluated using the same cost structure used during estimating.

```text
Actual Material Cost + Actual Labor Cost
        |
        v
Direct Actual Cost + Overhead Allocation
        |
        v
Actual Total Cost
```

<details>
<summary>Formula logic</summary>

```excel
Overhead_Allocation =
    (Actual_Material_Cost + Actual_Labor_Cost)
    * Settings!$B$4

Actual_Total_Cost =
    Actual_Material_Cost
    + Actual_Labor_Cost
    + Overhead_Allocation
```

The implementation applies the exact same overhead allocation concept to both quotation-stage costing and actual job costing.

</details>

#### Trap 3 — Waiting Until Project Closeout to Detect Cost Overrun

1. **Decision made:** Management waits until project completion to determine whether the project stayed within budget.
2. **Hidden assumption:** Cost variance is treated as a reporting metric rather than an operational control signal.
3. **What changes the decision:** A project can exceed its estimated cost before completion, while remaining work could still be controlled.
4. **Why the reasoning fails:** A late warning explains the final result but cannot recover costs already incurred.
5. **Corrected reasoning:** Compare actual total cost with the original estimated total cost and evaluate the variance against the centralized overrun threshold.
6. **Corrected decision:** Any project crossing the configured threshold immediately flags as an exception requiring management attention.

```text
Estimated Total Cost -> Actual Total Cost -> Cost Variance -> Overrun Threshold -> Normal / Warning / Severe Overrun
```

<details>
<summary>Formula logic</summary>

The implementation defines `Cost_Variance` as:

```excel
=Actual_Total_Cost-Estimated_Total_Cost
```

The warning logic evaluates the actual cost-overrun percentage against `Settings!B6`. The dashboard then counts projects classified as severe cost overruns.

</details>

### Full Worked Example Scenario

A contractor accepts a project with a tax-inclusive contract amount of **$113,000**.

The configured tax rate is **13%**, so the tax-exclusive contract revenue is:

```text
$113,000 / 1.13 = $100,000
```

The original quote contains:

| Cost Component | Estimated |
|---|---:|
| Materials | $42,000 |
| Labor | $35,000 |
| Overhead allocation (10%) | $7,700 |
| **Estimated Total Cost** | **$84,700** |
| **Initial Profit** | **$15,300** |
| **Initial Margin** | **15.30%** |

During execution, actual records accumulate:

| Cost Component | Actual |
|---|---:|
| Materials | $47,000 |
| Labor | $40,000 |
| Overhead allocation (10%) | $8,700 |
| **Actual Total Cost** | **$95,700** |
| **Actual Profit** | **$4,300** |
| **Actual Margin** | **4.30%** |

The project has moved from a **15.30% projected margin to a 4.30% actual margin**.

* **Cost variance:** `$95,700 - $84,700 = $11,000`
* **Cost-overrun percentage:** `$11,000 / $84,700 = 12.99%`

With the default `5.00%` overrun threshold, this project is clearly outside normal cost control.

The correct management conclusion is **not simply "the project is still profitable."** The actionable conclusion is:

> **The project remains positive in absolute profit, but its cost structure has materially deteriorated and requires immediate intervention.**

The next review should pinpoint whether the variance originated from labor hours, material consumption, or both—and whether remaining work can be brought back under control. This is why `Job_Cost_Engine` preserves both the original estimate and actual execution costs side by side.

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

**Purpose:** Calculates how long an opportunity remains active in the pipeline while treating won and lost leads as closed.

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

**Purpose:** Converts estimated project budget into potential profit using the centralized target-margin assumption rather than a hardcoded percentage.

</details>

<details>
<summary>Quote and Estimate Calculations</summary>

The quote calculation follows:

```text
(Material Quantity * Standard Material Cost)
+ (Estimated Labor Hours * Standard Labor Rate)
        |
        v
Direct Cost + Overhead Allocation
        |
        v
Estimated Total Cost -> Target Margin -> Tax -> Suggested Quote
```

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

`Quote_Builder` uses `XLOOKUP` to retrieve standard material and labor rates, while `MAP` and `LAMBDA` allow calculation columns to spill dynamically as records expand.

</details>

<details>
<summary>Approved Job Baseline</summary>

**Estimated total cost carried from the quote**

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

**Initial projected profit**

```excel
=(Contract_Amount/(1+Settings!$B$3))
-Estimated_Total_Cost
```

**Initial projected margin**

```excel
=Initial_Projected_Profit
/
(Contract_Amount/(1+Settings!$B$3))
```

Preserves the exact commercial economics at the moment a quote becomes an approved job.

</details>

<details>
<summary>Actual Labor and Material Cost</summary>

**Actual labor cost**

```excel
=Actual_Hours*Hourly_Rate
```

The hourly rate is retrieved from `Labor_Rates` based on `Labor_Code`.

**Actual material cost**

```excel
=Actual_Quantity*Standard_Material_Cost
```

The material cost is retrieved from `Material_DB` using the material code. Both actual-cost streams are grouped by `Job_ID` before entering `Job_Cost_Engine`.

</details>

<details>
<summary>Job Cost and Profitability</summary>

**Tax-exclusive contract revenue**

```excel
=Contract_Amount/(1+Settings!$B$3)
```

**Actual overhead allocation**

```excel
=(Actual_Material_Cost+Actual_Labor_Cost)
*Settings!$B$4
```

**Actual total cost**

```excel
=Actual_Material_Cost
+Actual_Labor_Cost
+Overhead_Allocation
```

**Actual profit**

```excel
=Contract_Revenue-Actual_Total_Cost
```

**Actual margin**

```excel
=Actual_Profit/Contract_Revenue
```

**Cost variance**

```excel
=Actual_Total_Cost-Estimated_Total_Cost
```

The overrun condition compares actual cost variance with the configured `Settings!B6` threshold rather than embedding a fixed percentage inside the formula.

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

Distinguishes completed work from incomplete work that has exceeded its planned end date.

</details>

<details>
<summary>Customer History and Value Analysis</summary>

**Customer list**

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

**Total profit contribution**

```excel
=MAP(
    Customer_List,
    LAMBDA(
        customer,
        SUMIF(
            Job_Cost_Engine!B:B,
            customer,
            Job_Cost_Engine!K:K
        )
    )
)
```

**Customer value classification**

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

Classifies customers by cumulative profit contribution and average margin rather than raw revenue alone.

</details>

### Validation Rules

| Field / Area | Rule | Error Behavior |
|---|---|---|
| `Settings!B3` Tax Rate | Valid percentage used consistently across quote and revenue calculations. | Incorrect configuration produces inconsistent tax-inclusive and tax-exclusive amounts. |
| `Settings!B4` Overhead Rate | Maintained centrally rather than embedded in formulas. | Project costing becomes inconsistent if manually overridden elsewhere. |
| `Settings!B5` Target Margin | Valid percentage used by lead potential and quote calculations. | Incorrect value changes projected commercial economics. |
| `Settings!B6` Overrun Threshold | Valid percentage used by job-cost warnings. | Incorrect value changes the sensitivity of cost alerts. |
| `Material_Code` | Must correspond to a valid record in `Material_DB`. | Lookup may return `#N/A` or zero when missing or malformed. |
| `Labor_Code` | Must correspond to a valid record in `Labor_Rates`. | Hourly rate cannot be retrieved correctly. |
| `Job_ID` | Must reference the relevant approved project. | Labor/material transactions detach from the correct project. |
| `Actual_Hours` | Numeric value representing actual project labor consumption. | Invalid values distort actual labor cost. |
| `Actual_Quantity` | Numeric value tied to the relevant material code. | Invalid values distort actual material cost. |
| `Completion_Pct` | Expected range is `0%–100%`. | Values at or above 100% are treated as completed; incomplete overdue work triggers an alert. |
| Dynamic-array output range | Spill destination must remain clear. | Occupied cells generate `#SPILL!`. |
| Excel calculation mode | Must remain **Automatic**. | Changes to `Settings` will not propagate immediately if set to Manual. |
| Currency formatting | Monetary cells must use the intended currency format. | Values may display with the wrong symbol even when the underlying number is correct. |

### Implementation Notes & Operating Rhythm

* **Dynamic-Array Design (Microsoft 365 / Excel 2021+):** Built with `XLOOKUP`, `FILTER`, `UNIQUE`, `SUMIFS`, `MAP`, `LET`, and `LAMBDA` to eliminate routine formula dragging as new leads, jobs, labor logs, and material entries are added.
* **Single-Source-of-Truth Entry:** Maintain material costs in `Material_DB`, hourly rates in `Labor_Rates`, and business rules in `Settings`. Always reference the unified `Job_ID` consistently and never overwrite formula-driven output columns.
* **Recommended Review Cadence:**

| Frequency | Primary Review | Recommended Focus |
|---|---|---|
| **Daily** | `Schedule` + execution logs | Overdue tasks, missing labor/material entries |
| **Weekly** | `Lead_Tracker` + `Profit_Dashboard` | Pipeline aging, active projects, emerging cost overruns |
| **Per Project** | `Job_Cost_Engine` | Estimated vs. actual cost and margin variance |
| **Monthly** | `Profit_Dashboard` + `Customer_History` | Overall profitability and true client contribution |
| **Quarterly** | `Settings` + master data | Refresh labor rates, material costs, overhead, target margin, and warning thresholds |

### Known Limitations

* **Excel Version:** Requires **Microsoft 365 / Excel 2021+** for dynamic-array functions (`MAP`, `LAMBDA`, `XLOOKUP`). Older desktop versions may not support all dynamic formulas.
* **Calculation Mode:** Keep Excel set to **Automatic Calculation** so changes in `Settings` and source logs propagate immediately.
* **Dynamic-Array Spill Space:** Keep calculated output columns clear to avoid `#SPILL!` errors.
* **Scope:** Intentionally lightweight—not a replacement for tax accounting software, payroll processing, enterprise procurement, or multi-user field-service ERP platforms.

</details>

---

## Other Decision Toolkits in the Theseus Workshop Series

Need ready-to-use Excel systems for other high-stakes business decisions? Explore our actively maintained collection across construction, cash flow, supply chain, manufacturing, e-commerce, and multi-entity compliance:

### Construction, Real Estate & Project Feasibility
* **[uk-residential-costing-software](https://github.com/HyVoid/uk-residential-costing-software)** — Will this construction project hit its target margin once site logistics, waste factors, and trade rate changes are accounted for? — Separate physical building quantities from volatile trade rates and site preliminaries across tender budgets and client quotations.
* **[real-estate-development-feasibility-excel](https://github.com/HyVoid/real-estate-development-feasibility-excel)** — At what maximum land acquisition price does this development project become bankable? — Screen land comparables, estimate construction costs, and calculate profit-on-cost thresholds.
* **[Multifamily-Value-Add-Acquisition-Model](https://github.com/HyVoid/Multifamily-Value-Add-Acquisition-Model)** — Does this real estate acquisition create equity value after renovation and operating assumptions? — Evaluate multifamily returns under renovation financing and operating scenarios.
* **[Real-Estate-Valuation-all-in-one-calculator](https://github.com/HyVoid/Real-Estate-Valuation-all-in-one-calculator)** — What is a property worth under different valuation methods? — Calculate property value across multiple methodologies with tax and CapEx modeling.
* **[RTL_Loan_Sizer_Pricer](https://github.com/HyVoid/RTL_Loan_Sizer_Pricer)** — What financing structure is supportable under different borrower and collateral scenarios? — Compare lending scenarios using risk-adjusted financing assumptions.

### Cash Flow, Financial Planning & Compliance Allocation
* **[rolling-cashflow-forecast](https://github.com/HyVoid/rolling-cashflow-forecast)** — Why is cash always tight? — Forecast future liquidity under changing operational and financial assumptions.
* **[Personal-Business-Dual-Track-Budget-Manager](https://github.com/HyVoid/Personal-Business-Dual-Track-Budget-Manager)** — Where is personal and business cash being mixed or misallocated? — Separate personal and business cash flows into independently tracked budget tracks.
* **[3-statement-financial-model-excel](https://github.com/HyVoid/3-statement-financial-model-excel)** — What will our financial statements look like under different operating and financing scenarios? — Forecast integrated financial statements linking revenue, expenses, working capital, and debt.
* **[saas-finance-mrr-burn-rate-excel](https://github.com/HyVoid/saas-finance-mrr-burn-rate-excel)** — Can we make this week's hiring, marketing, and vendor commitments without running out of cash? — Track weekly cash burn pacing, MRR/ARR waterfalls, retention, and payroll variance.
* **[startup-financial-model-excel](https://github.com/HyVoid/startup-financial-model-excel)** — Will our growth plan run out of cash before cohort monetization catches up? — Forecast multi-year cash burn, runway, unit economics, and fundraising dilution.
* **[multi-entity-expense-allocation](https://github.com/HyVoid/multi-entity-expense-allocation)** — Are shared costs allocated fairly across entities or are some assets overburdened? — Distribute supplier invoices across multiple legal entities and operating assets using configurable allocation rules.
* **[assisted-living-cost-allocation-excel](https://github.com/HyVoid/assisted-living-cost-allocation-excel)** — How much of each building's margin is real vs. corporate cost allocation? — Allocate shared expenses across operating units while reconciling back to company totals.
* **[investment-pool-nav-excel-template](https://github.com/HyVoid/investment-pool-nav-excel-template)** — What is each participant actually owed based on entry timing and current pool value? — Track investment pool ownership continuously using NAV-based unit accounting.
* **[family-loan-tracker-excel](https://github.com/HyVoid/family-loan-tracker-excel)** — What is actually owed today after years of transfers and accrued interest? — Reconcile long-term fund transfers and interest accruals into a current outstanding balance.

### Supply Chain, Freight, Landed Cost & Cross-Border Trade
* **[b2b-pricing-landed-cost-excel-model](https://github.com/HyVoid/b2b-pricing-landed-cost-excel-model)** — Which wholesale prices preserve margin once freight, duties, payment terms, and FX are fully costed? — Calculate SKU-level landed costs, cost-to-serve, and pocket-margin waterfalls.
* **[landed-cost-calculator-retail-deduction-excel](https://github.com/HyVoid/landed-cost-calculator-retail-deduction-excel)** — What is the true net margin on each SKU after actual landed costs and retailer deductions? — Reconcile PO estimates against actual freight, duty, FX, drayage, and retailer remittance deductions.
* **[Multi-Currency-Trade-Financial-Analyzer](https://github.com/HyVoid/Multi-Currency-Trade-Financial-Analyzer)** — Which trade flows are actually profitable after currency effects? — Measure multi-currency trade profitability across cross-border operations.
* **[freight-forwarder-job-costing-excel](https://github.com/HyVoid/freight-forwarder-job-costing-excel)** — Which freight bookings are profitable after all costs, fees, and FX conversion? — Reconcile booking-level revenue, COGS, bank fees, and container costs across mixed currencies.
* **[cross-entity-logistics-console](https://github.com/HyVoid/cross-entity-logistics-console)** — Which containers and customers are profitable across customs and fleet operations? — Consolidate customs clearance and fleet execution into one container-level profitability view.

### Lean Manufacturing, Pricing & Service Operations
* **[food-manufacturing-cost-calculator-excel](https://github.com/HyVoid/food-manufacturing-cost-calculator-excel)** — Which products are truly profitable after all factory costs are allocated? — Allocate factory labor, utilities, overhead, and material costs to every SKU for true unit economics.
* **[custom-label-pricing-calculator](https://github.com/HyVoid/custom-label-pricing-calculator)** — What should we charge for a custom label order at each quantity tier? — Model substrate square-inch costs, setup charges, and quantity-tier breaks against competitor benchmarks.
* **[Revenue-Management-Decision-Engine](https://github.com/HyVoid/Revenue-Management-Decision-Engine)** — Has enough meaningful information changed to justify a pricing adjustment? — Govern pricing recommendations through configurable guardrails that prevent revenue volatility.
* **[Flora-Pastry-Coffee-Shop-Operating-Control-System](https://github.com/HyVoid/Flora-Pastry-Coffee-Shop-Operating-Control-System)** — Is the shop genuinely profitable after ingredient, labor, and operating costs? — Connect recipe costing, sales, inventory consumption, and OPEX into one profitability framework.
* **[travel-agency-accounting-excel-template](https://github.com/HyVoid/travel-agency-accounting-excel-template)** — Which tour bookings generate net profit and positive cash flow after supplier costs and B2B collections? — Calculate per-booking tour job costs, gross margins, AR/AP settlement, and multi-currency cash flow.

### E-Commerce & Multi-Channel Profitability
* **[ecommerce-profit-calculator-excel](https://github.com/HyVoid/ecommerce-profit-calculator-excel)** — Which orders are truly profitable after hidden fees, shipping, and commissions? — Reconstruct order-level profitability across multi-channel e-commerce operations.
* **[shopify-cash-flow-forecast-excel-toolkit](https://github.com/HyVoid/shopify-cash-flow-forecast-excel-toolkit)** — Which operational commitments will create a cash crunch in the next 12 weeks? — Connect Shopify sales, bank transactions, ad spend, and inventory purchasing into one cash flow framework.
* **[shopify-pnl-reconciliation-excel](https://github.com/HyVoid/shopify-pnl-reconciliation-excel)** — Is each Shopify storefront profitable after true SKU costs, shared OPEX, and bank charges? — Reconcile multi-store sales exports against COGS, allocated OPEX, and bank statements.
* **[amazon-wbr-sqp-analytics-template](https://github.com/HyVoid/amazon-wbr-sqp-analytics-template)** — What actually changed this period and which products or keywords drove it? — Transform Amazon Seller Central SQP and Sellerboard exports into standardized executive reviews.

---

## Questions, Ongoing Updates & Support

This workbook is an actively maintained flagship tool in the **Theseus Workshop** series. We continuously iterate on user feedback, workflow edge cases, and formula refinements so you always have a dependable tool for real-world decisions:

* **Questions and usage help:** [Open a discussion](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
* **Ideas and workflow suggestions:** [Share an idea](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
* **Product updates & fixes:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)
* **Report a bug:** Use the **Report a bug** issue form in this repository. Include the workbook version, affected workflow area, expected vs. actual result, and reproducible steps.

## Privacy & Data Handling Notice

Please use synthetic or adequately de-identified examples when reporting issues. Do not publish raw workbooks, source exports, credentials, personal information, or confidential commercial records in public GitHub issues or discussions.

Do not post customer contact details, addresses, contract documents, live bids, employee timesheets, subcontractor rates, supplier invoices, or commercially sensitive project records. Use synthetic job IDs and fictitious costs.

For browser-based tools, do not infer data storage, transmission, or retention behavior from the user interface alone. Check the current implementation and applicable data-handling notes before testing with real business data. When uncertain, use synthetic data only.

## License

This project is released under the **Apache License 2.0**.

You are free to use, modify, reproduce, and distribute the work in accordance with the terms of the license.

See the repository's `LICENSE` file for the complete license terms.
