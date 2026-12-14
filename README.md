# Real Estate Investment Calculator Excel Template: Rental, Flip, BRRRR & Commercial Pro Forma

<img width="1920" height="822" alt="Real Estate Investment Calculator Excel Dashboard Preview" src="https://github.com/user-attachments/assets/ef62c861-500c-4813-8ebf-146463e62500" />

[![License](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](LICENSE)
![Format](https://img.shields.io/badge/Format-Browser%20Trial%20%2B%20Excel%20.XLSX-2ea44f.svg)
![Strategies](https://img.shields.io/badge/Strategies-Rental%20%7C%20Flip%20%7C%20BRRRR%20%7C%20Build-orange.svg)
![Automation](https://img.shields.io/badge/Formulas-100%25%20Native%20Excel%20%7C%20No%20VBA-brightgreen.svg)

**Real Estate Investment & Valuation All-in-One Calculator** is a **60-month real estate financial modeling Excel template (`.xlsx`)** designed to evaluate **buy-and-hold rentals, fix-and-flips, BRRRR projects, short-term rentals (Airbnb/STR), ground-up builds, and commercial acquisitions** within one unified workbook.

Built with 100% native Excel formulas and zero VBA macros, the workbook helps investors, operators, and advisors move beyond static back-of-the-napkin estimates to model **month-by-month cash flow, Peak Equity required, Cap Rate valuation, Cash-on-Cash Return, DSCR, Levered and Unlevered XIRR, NPV, and Equity Multiple (`EMx`)** across Base, Optimistic, and Downside scenarios.

- **Try the workflow:** [Open the interactive Browser Trial Experience](https://hyvoid.github.io/Real-Estate-Valuation/) — Explore a representative deal-valuation and cash-flow workflow in your browser. This preview demonstrates how the modeling process works; it does not include the full 60-month calculation engine, debt structuring, or offline reporting capabilities of the Excel workbook.
- **Use the Excel workbook:** [Get the Full All-in-One Excel Workbook (.XLSX)](https://theseusworkshop.com/l/enrvgk?utm_source=github&utm_medium=GitHub%20README) — Run the complete 4-tab offline engine for multi-strategy deal underwriting, 1-click scenario stress testing, debt and VAT timing schedules, and executive dashboards.

> *Evaluating a land subdivision or small townhouse site at the early Go/No-Go screening stage? You can start with the companion [Real Estate Development Feasibility Excel](https://github.com/HyVoid/real-estate-development-feasibility-excel) tool first, then bring qualified deals into this workbook for full 60-month cash-flow, debt, and tax-timing modeling.*

---

## Browser Demo vs. Full Excel Workbook at a Glance

This repository pairs an interactive **Browser Trial Experience** (hosted on GitHub Pages) with the **Full All-in-One Excel Workbook (`.xlsx`)**. The browser experience lets you walk through a representative underwriting flow before downloading, while the Excel workbook contains the complete 60-month engine, debt modules, validation controls, and reusable deal files.

| Capability / Component | Browser Trial Experience (GitHub Pages) | Full Excel Workbook (`.xlsx`) |
| :--- | :--- | :--- |
| **Best For** | Exploring a representative valuation and cash-flow workflow in a browser | Underwriting real deals across 60 months with full debt, tax, and scenario controls |
| **Privacy & Offline Use** | Runs in the browser; review current demo privacy notes before entering non-sample figures | Runs locally in Microsoft Excel; deal files stay offline on your device |
| **Save & Reuse Deal Files** | Session-only preview; no reusable multi-deal archive | Unlimited local `.xlsx` deal copies for pipeline tracking and lender sharing |
| **Multi-Strategy Underwriting (Rental, Flip, BRRRR, STR, Build)** | Representative single-deal preview | **Full 4-Tab Unified Engine** (`01_Setup_Scenarios` through `04_Dashboard`) |
| **60-Month Liquidity & Cash-Shortfall Radar** | Summary output view | **Month-by-Month Cash Flow, Running Balance & Peak Equity Required** |
| **Scenario Stress Testing** | Manual re-entry of assumptions | **1-Click Base / Optimistic / Downside Switcher** inside one file |
| **Debt & Revolving Credit Modeling** | Simplified loan check | **Bullet (IO), French (Fixed), and Italian (Constant Principal) Debt + Automated Credit Line Sweeps** |
| **Construction CapEx S-Curve & VAT Timing** | Simplified preview | **Monthly CapEx Draw Schedule, Contractor Retention & Delayed VAT Recovery Bridge** |
| **Executive Reporting & Input Safeguards** | Basic summary outputs | **Executive Dashboard (`04_Dashboard`) + Built-In Input Validation Checks** |

**Access & Commercial Terms:**
- **Browser Trial Experience:** Free to access online with no signup or installation (`https://hyvoid.github.io/Real-Estate-Valuation/`).
- **Full Excel Workbook (`.xlsx`):** Available via [Theseus Workshop](https://theseusworkshop.com/l/enrvgk?utm_source=github&utm_medium=GitHub%20README) as a **one-time purchase** (no recurring SaaS subscription), backed by a **30-day money-back guarantee**.

---

## What It Helps You Track

Whether you are evaluating a rental property, a value-add renovation, or a multi-month development project, the workbook maps core deal questions to structured inputs and verifiable financial outputs:

| User Question / Underwriting Problem | What the Workbook Handles | Result or Decision Supported |
| :--- | :--- | :--- |
| **Will this rental property actually generate positive monthly cash flow?** | Rent roll, occupancy/vacancy assumptions, operating expenses (OpEx), maintenance reserves, property taxes, and debt service | Verifies monthly Net Operating Income (**NOI**), **Cap Rate**, **Cash-on-Cash Return**, and net post-debt cash flow |
| **Could the project run out of cash midway through a flip or build?** | Monthly CapEx draws, holding costs, acquisition closing costs, and cumulative equity outlays across 60 months | Pinpoints the exact month a cash shortfall occurs and sizes **Peak Equity Required** before closing |
| **Which loan structure keeps the deal financially viable?** | LTV limits, interest rates, amortization periods, IO vs. amortizing schedules, and debt coverage ratios | Compares **Bullet (IO)**, **French (Fixed Payment)**, and **Italian (Constant Principal)** schedules alongside **DSCR** |
| **What happens if rehab runs late, costs rise, or rents soften?** | Centralized scenario drivers for vacancy, CapEx overruns, timeline extensions, and exit pricing | Switches the entire workbook between **Base**, **Optimistic**, and **Downside** cases in one click |
| **How do delayed VAT or tax refunds affect liquidity?** | Upfront tax/VAT outflows versus configurable recovery lag months (`0` to `12` months) | Quantifies cash trapped in pending refunds and sizes the **Revolving Credit Facility** needed to bridge the gap |
| **Which competing property delivers better capital efficiency?** | Time-stamped 60-month inflows and outflows across unlevered and levered cash-flow waterfalls | Produces comparable **Levered/Unlevered `XIRR`**, **NPV**, **Equity Multiple (`EMx`)**, **Return on Cost**, and **Break-Even Sale Price** |

---

## Quick Start Workflow

The Excel workbook separates inputs from formulas so you can move from raw deal numbers to an underwriting decision without building or dragging formulas:

1. **Select Strategy & Scenario (`01_Setup_Scenarios`):** Choose your active investment strategy (Buy-and-Hold Rental, STR, Fix-and-Flip, BRRRR, or Ground-Up/Commercial Development) and set the active scenario (`Base`, `Optimistic`, or `Downside`).
2. **Enter Deal Assumptions (`02_Assumptions`):** Input purchase price, transfer taxes and closing costs, rent roll or exit price assumptions, operating expenses, monthly CapEx draw timing, VAT recovery lag, and senior debt or credit-line terms.
3. **Review the Automated 60-Month Engine (`03_Calculation_Engine`):** Inspect the automatically updated monthly timeline, construction draws, debt amortization schedules, revolving credit sweeps, VAT cash timing, and cumulative cash balance.
4. **Evaluate Outputs & Decide (`04_Dashboard`):** Review executive KPI cards, monthly cash-burn charts, Peak Equity exposure, DSCR safety, Levered `XIRR`, and side-by-side scenario comparisons to guide offers, financing requests, or partner discussions.

> **Browser Trial vs. Full Workbook Steps:** In the [Browser Trial Experience](https://hyvoid.github.io/Real-Estate-Valuation/), you can test a representative single-deal input-to-output preview to understand the core valuation flow. Full 4-tab scenario switching, 60-month monthly liquidity tracking, multi-mode debt schedules, VAT recovery lags, and saved offline deal files require the Excel workbook.

---

## The Business Logic & Methodology

### The Industry Logic Behind Real Estate Cash-Flow Timing (and 4 Costly Blind Spots)

> **Real estate is a timed sequence of cash inflows and outflows—not a static profit equation.**

Many buyers still screen properties using a single static calculation: *Expected Exit Value (or Annual Rent) minus Purchase Price, Rehab, and Estimated Interest equals Profit.* While quick, that shortcut hides timing, leverage, and liquidity mechanics that often determine whether a deal succeeds in practice.

This workbook is structured around four recurring underwriting blind spots:

1. **"Profitable on Paper, Illiquid Mid-Project" (Cash-Timing Blind Spot)**
   - **What happens in practice:** A renovation or ground-up project shows a strong projected profit at exit (for example, an illustrative $150,000 net gain at Month 12), yet contractor draws, holding costs, and delayed tax refunds peak simultaneously around Month 6.
   - **Why the common approach fails:** Static totals aggregate all costs and proceeds into one lump sum, hiding intermediate negative cash balances.
   - **The consequence:** Investors underestimate cash reserves, face mid-project funding crunches, or resort to expensive emergency financing.
   - **How this workbook addresses it:** The 60-month timeline tracks cumulative cash flow month by month and highlights **Peak Equity Required** and deficit months automatically.

2. **"Schedule Delays Only Push Back the Exit" (Hidden Cost of Time)**
   - **What happens in practice:** Permitting, contractor availability, or lease-up stretches a planned 6-month renovation into 10 months.
   - **Why the common approach fails:** Simple models treat rehab cost as fixed and ignore extra months of interest carry, property taxes, insurance, and utilities.
   - **The consequence:** Holding burn erodes net profit while tying up equity longer, sharply reducing annualized returns.
   - **How this workbook addresses it:** Adjusting project duration or exit timing updates monthly carry costs and recalculates time-weighted **`XIRR`** automatically.

3. **"Chasing Total Profit Over Capital Efficiency" (Peak-Cash Blind Spot)**
   - **What happens in practice:** An investor compares two illustrative projects—Project A with €2.90M projected profit requiring €5.80M in peak equity (`17.8%` Levered `XIRR`), versus Project B with €2.50M projected profit requiring €3.90M in peak equity (`21.4%` Levered `XIRR`).
   - **Why the common approach fails:** Evaluating headline profit alone ignores how much out-of-pocket cash is tied up at the project's deepest cash trough.
   - **The consequence:** Capital gets locked into lower-efficiency deals with higher downside exposure.
   - **How this workbook addresses it:** Peak capital exposure is computed directly from the cumulative equity trough (`=ABS(MIN(...))`) and displayed alongside `XIRR` and `EMx`.

4. **"Ad-Hoc Formula Drift" (Model Integrity Blind Spot)**
   - **What happens in practice:** Investors modify an old rental spreadsheet to evaluate a flip or BRRRR deal by inserting rows, overwriting debt formulas, or manually dragging totals across columns.
   - **Why the common approach fails:** Mixed assumptions and calculation cells make broken ranges, circular references, or stale scenario overrides difficult to spot.
   - **The consequence:** Underwriting decisions rely on silent calculation errors without triggering an obvious Excel warning.
   - **How this workbook addresses it:** Inputs, scenario switches, calculations, and outputs are strictly separated across four unidirectional worksheets with built-in input validation alerts.

---

### Why Understanding Real Estate Cash Flow Is Easy — But Applying It Yourself Breaks Down

Understanding that timing, debt, and taxes affect returns is straightforward. Keeping all of those moving parts synchronized across 60 months in a homemade spreadsheet is where manual models usually break down:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Dynamic Project Timeline & Exit Timing** | Changing construction length or sale month requires manually shifting columns, adjusting interest end dates, and rewriting exit formulas | Uses `SEQUENCE` and `EDATE` dynamic date alignment in `03_Calculation_Engine` so acquisition, CapEx, operations, and exit shift together |
| **Construction S-Curve & CapEx Draws** | Lump-sum rehab estimates hide uneven monthly draws; manual percentages often fail to sum to 100% | Models monthly CapEx allocation curves with automated validation flagging any allocation that does not equal `100%` |
| **Multiple Debt Amortization Structures** | Switching from an Interest-Only bridge loan to a fixed-payment mortgage or principal-installment facility usually requires rebuilding the loan tab | Built-in debt engine switches cleanly between **Bullet (IO)**, **French (Constant Payment)**, and **Italian (Constant Principal)** schedules |
| **Mid-Project Cash Gaps & Credit Sweeps** | Tracking when negative cash balances trigger short-term credit draws—and avoiding circular interest references—is error-prone manually | Automated **Revolving Credit Facility** logic sizes draws (`=MIN(Funding_Gap, Credit_Facility_Limit)`) whenever running cash drops below zero |
| **Delayed VAT / Tax Refunds** | Upfront VAT paid on construction or acquisition often returns months later, creating temporary trapped cash that static P&Ls ignore | Tracks upfront tax outlays and configurable `0`–`12` month recovery lags inside the monthly liquidity waterfall |
| **Multi-Scenario Stress Testing** | Testing downside rents or cost overruns means saving duplicate files (`Deal_v2_Downside.xlsx`) that quickly fall out of sync | Centralized `XLOOKUP` / `CHOOSE` scenario engine toggles **Base**, **Optimistic**, and **Downside** across the whole model in one file |

---

### Everyday DIY Spreadsheets vs. This Workbook

Manual spreadsheets can work well for quick, single-metric back-of-the-envelope checks. As soon as a deal combines financing, renovation timing, and multi-year cash flows, structural differences become clear:

| Real-World Challenge | Common DIY / Manual Approach | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Comparing different deal strategies** | Maintaining separate, incompatible templates for rentals, flips, BRRRR, and builds | Unified 4-tab structure adapts across strategies so KPIs stay directly comparable |
| **Updating assumptions during negotiation** | Editing scattered cells across tabs and hoping downstream totals and charts stay linked | Centralized inputs in `02_Assumptions` flow strictly one way into `03_Calculation_Engine` and `04_Dashboard` |
| **Checking liquidity before closing** | Estimating reserves with a rough contingency percentage on top of purchase and rehab | Models exact monthly cash inflows, outflows, debt draws, and VAT lags to quantify Peak Equity and shortfall months |
| **Presenting numbers to lenders or partners** | Cleaning up raw calculation tabs or re-typing figures into separate slides or summaries | Dedicated `04_Dashboard` presents executive KPIs, cash-burn visuals, and scenario comparisons directly from the engine |
| **Auditing assumptions and catching typos** | Relying on manual visual review to notice blank fields, out-of-range LTVs, or premature exits | Built-in input validation rules flag incomplete inputs, high leverage, invalid dates, and unbalanced CapEx curves |

---

## Who Uses It & Supported Investment Scenarios

### 4 Supported Investment Workflows

1. **Buy-and-Hold Rental & Short-Term Rental (Airbnb/STR):** Evaluate single-family homes, duplexes, triplexes, or seasonal STR properties using current interest rates, occupancy assumptions, and operating expenses to verify Cash-on-Cash Return, DSCR, and 5-year equity build.
2. **Fix-and-Flip & Value-Add Rehab:** Model purchase costs, monthly contractor draw schedules, and bridge-loan carry over a 6-to-24-month window to quantify monthly holding burn, **Net Flip Profit**, **Return on Cost**, and **Break-Even Sale Price**.
3. **BRRRR & Small Multifamily Repositioning:** Track temporary income dips during renovations, project stabilized post-rehab **NOI**, and evaluate post-renovation refinancing and capital recovery.
4. **Ground-Up Construction & Commercial Development:** Map land acquisition costs, multi-month construction spending (S-curve), contractor retention, delayed VAT refunds, and construction-to-permanent debt structures in a structured, lender-ready Excel format.

### Who This Template Is Built For

- **Rental Investors & House Hackers:** Underwrite monthly cash flow and downside vacancy resilience before submitting an offer.
- **House Flippers, Rehabbers & BRRRR Operators:** Track rehab draw schedules, bridge-loan interest burn, and peak out-of-pocket cash requirements.
- **Short-Term Rental (STR) Hosts:** Stress-test occupancy swings, furnishing CapEx, and payback horizons.
- **Wholesalers, Real Estate Agents & CRE Brokers:** Underwrite multiple leads consistently and share transparent ROI summaries with clients or buyers.
- **Small Developers & Private Lenders:** Audit construction draw pacing, VAT cash timing, and downside DSCR coverage.

### Scope & Limitations

- **Intended Scope:** This workbook is built specifically for **pre-acquisition deal underwriting, 60-month cash-flow forecasting, scenario analysis, and investment decision support**.
- **Out of Scope:** It is not designed to replace day-to-day property management, tenant billing, lease administration, or general-ledger accounting software (such as Yardi, Buildium, or AppFolio). Tax and VAT timing fields are configurable modeling inputs and do not constitute formal legal or tax advice.

---

## Technical Details

<details>
<summary><strong>Click to expand: 4-Tab Architecture, Illustrative Case Study, Native Excel Formulas, Validation Safeguards & Browser Trial Scope</strong></summary>

### Layered Workbook Architecture (4 Modular Worksheets)

The `.xlsx` workbook separates strategy controls, centralized inputs, the 60-month calculation engine, and executive outputs to keep auditing straightforward and avoid circular references:

| Worksheet Tab | Core Function | Primary Underwriting Outputs |
| :--- | :--- | :--- |
| **`01_Setup_Scenarios`** | Global strategy & scenario control | Active strategy switches, Base / Optimistic / Downside scenario drivers |
| **`02_Assumptions`** | Centralized project & financing inputs | Acquisition, CapEx, OpEx, rent/exit, tax/VAT, and debt parameters |
| **`03_Calculation_Engine`** | Dynamic 60-month financial engine | Monthly cash flows, debt schedules, credit sweeps, VAT timing, XIRR/NPV |
| **`04_Dashboard`** | Executive presentation & reporting | Visual KPI cards, monthly cash-burn charts, scenario comparison tables |

Data flows strictly in one direction:

```text
Investment Strategy Selection (01_Setup_Scenarios)
        │
        ▼
Scenario Toggle (Base / Optimistic / Downside)
        │
        ▼
Centralized Project Assumptions (02_Assumptions)
        │
        ▼
60-Month Timeline & Calculation Engine (03_Calculation_Engine)
        │
        ▼
Senior Debt, Revolving Credit & Cash Flow Waterfall
        │
        ▼
Return Metrics (Unlevered/Levered XIRR, EMx, NPV, DSCR, Peak Equity)
        │
        ▼
Executive Underwriting Dashboard (04_Dashboard)
```

---

### Illustrative Quantitative Case Study: Liquidity Timing & Capital Efficiency

*(All figures below are synthetic, mathematically consistent examples designed to illustrate how the calculation engine exposes liquidity timing and capital efficiency.)*

#### Example Refurbishment & Resale Parameters

| Input Parameter | Illustrative Value |
| :--- | ---: |
| **Acquisition Purchase Price** | €3,200,000 |
| **Acquisition Transfer Tax** | 6.0% |
| **Construction & CapEx Budget** | €1,450,000 |
| **Senior Loan-to-Value (LTV)** | 70.0% |
| **Senior Debt Interest Rate** | 5.4% |
| **Construction Duration** | 18 Months |
| **Planned Disposition (Exit)** | Month 24 |

In this illustrative case, the monthly engine exposes a **temporary liquidity deficit between Months 11 and 15**, where cumulative construction outlays and delayed VAT refunds exceed senior loan draw capacity. Identifying that funding gap prior to closing enables the sponsor to arrange a revolving credit line in advance rather than confronting an unplanned cash shortfall mid-build.

#### Illustrative Capital Efficiency Comparison (Project A vs. Project B)

| Metric | Project A (Higher Accounting Profit) | Project B (Higher Capital Efficiency) |
| :--- | ---: | ---: |
| **Projected Development Profit** | €2.90M | €2.50M |
| **Peak Equity Required** | €5.80M | €3.90M |
| **Levered Equity IRR (`XIRR`)** | **17.8%** | **21.4%** |

Although Project A yields €400k more total accounting profit, Project B achieves a **360 bps higher Levered `XIRR`** while placing **€1.9M less peak cash at risk**.

---

### Modular Formula Reference (100% Native Excel, Zero VBA)

- **Scenario Management Module:** Uses `=XLOOKUP(Active_Scenario, Scenario_Table[Scenario], Scenario_Table[Value])` and `=CHOOSE(Scenario_ID, Base, Optimistic, Downside)` to switch stress-test assumptions dynamically.
- **Dynamic Timeline Engine:** Uses `=SEQUENCE(1, Project_Months+1, 0)` and `=EDATE(Project_Start, Month_Index)` to synchronize acquisition, CapEx draws, lease-up, and loan maturity.
- **Debt & Credit Line Engine:** Supports **Bullet (Interest-Only)**, **French (Constant Payment)**, and **Italian (Constant Principal)** amortization alongside automated **Revolving Credit Facility** sweeps (`=MIN(Funding_Gap, Credit_Facility_Limit)` whenever `Running_Cash_Balance < 0`).
- **Return & Peak-Cash Engine:** Computes exact time-weighted returns via `=XIRR(Cash_Flows, Dates)`, `=NPV(Discount_Rate, Cash_Flows)`, and peak capital exposure via `=ABS(MIN(Cumulative_Equity_Cash_Flow))`.

---

### Built-In Input Validation & Error Safeguards

| Input Field | Validation Rule | Model Safeguard Behavior |
| :--- | :--- | :--- |
| **Investment Strategy** | Must match supported strategy list | Invalid selection blocked |
| **Active Scenario** | Base / Optimistic / Downside only | Unrecognized scenario prevented |
| **Purchase Price** | Greater than `0` | Warning alert displayed |
| **Construction Allocation** | Monthly CapEx curve must sum to `100%` | Schedule imbalance flagged on dashboard |
| **Loan-to-Value (LTV)** | Between `0%` and `90%` | High-leverage warning triggered |
| **Senior Interest Rate** | Non-negative percentage (`>= 0%`) | Financing engine paused on negative entry |
| **VAT Recovery Delay** | `0` to `12` months | Out-of-bounds delay resets to default timing |
| **Exit Month** | Must occur strictly after acquisition | Premature exit calculation blocked |
| **Occupancy Rate** | Between `0%` and `100%` | Invalid rental revenue estimate rejected |
| **Mandatory Inputs** | Core assumptions cannot be blank | Dashboard banner switches to **Incomplete Inputs** |

---

### Browser Trial Experience Scope

The [GitHub Pages Browser Trial](https://hyvoid.github.io/Real-Estate-Valuation/) is a lightweight browser-based walkthrough built to illustrate the product's underwriting flow using simplified web logic. It intentionally omits the full 4-tab Excel calculation engine, customizable 60-month CapEx curves, multi-mode debt amortization and revolving credit sweeps, VAT recovery timing schedules, built-in Excel validation safeguards, and offline file persistence.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use the workbook or try the browser workflow, you can ask questions, suggest improvements, report reproducible issues, or follow updates through the channels below:

- **Questions & workflow fit:** [Ask a question](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest an improvement](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or issue:** [Open the product issue form](https://github.com/HyVoid/Real-Estate-Valuation-all-in-one-calculator/issues/new?template=bug-report.yml) *(include the affected workflow, Excel/OS environment, and synthetic reproduction steps)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

_Privacy reminder: Share anonymized or synthetic examples only. Do not post property-owner, tenant, borrower, lender, supplier, or transaction records, nor attach unredacted rent rolls, bank statements, loan agreements, invoices, contracts, identity documents, or credentials in public GitHub Issues or Discussions. For the browser trial experience, do not enter confidential or production deal data unless you have independently reviewed its current privacy and data-handling behavior; this README does not claim that browser inputs are processed strictly locally or never transmitted or retained._

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [Real Estate Investment & Valuation All-in-One Calculator](https://theseusworkshop.com/l/enrvgk?utm_source=github&utm_medium=GitHub%20README)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com?utm_source=github&utm_medium=GitHub%20README_About)

### Companion Tools

Related tools that support adjacent stages of real estate underwriting, lending, and construction cost control:

- **[real-estate-development-feasibility-excel](https://github.com/HyVoid/real-estate-development-feasibility-excel)** — Quick static feasibility screening to determine the maximum land price for a residential subdivision or townhouse build before full monthly modeling.
- **[Multifamily-Value-Add-Acquisition-Model](https://github.com/HyVoid/Multifamily-Value-Add-Acquisition-Model)** — Dedicated 5+ unit apartment acquisition model for unit-by-unit rent roll rollovers, CapEx pacing, and LTV/DSCR/Debt Yield loan sizing.
- **[RTL_Loan_Sizer_Pricer](https://github.com/HyVoid/RTL_Loan_Sizer_Pricer)** — Sizes and prices bridge or fix-and-flip loans across borrower and collateral scenarios.
- **[construction-job-costing-excel-template](https://github.com/HyVoid/construction-job-costing-excel-template)** — Tracks project-level job costs and contractor margins once a rehab or build moves into active site execution.
- **[UK-residential-construction-estimating](https://github.com/HyVoid/UK-residential-construction-estimating)** — Estimates UK residential build margins across trade rates, waste factors, and site logistics.

---

## License

The documentation in this repository and the open-source browser trial preview components are licensed under the **Apache License 2.0** (see the [LICENSE](LICENSE) file for full legal text).

The commercial **Full All-in-One Excel Workbook (`.xlsx`)** distributed through Theseus Workshop is a separate commercial deliverable governed by the purchase and license terms shown on the [Theseus Workshop product page](https://theseusworkshop.com/l/enrvgk?utm_source=github&utm_medium=GitHub%20README), and is not covered by the Apache License 2.0.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your project planning clearer, smoother, and more rewarding.
