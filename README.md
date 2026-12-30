# Narrowbody Aircraft Lease Cash Flow & Debt Model (10-Year / 120-Month)

A dynamic, pre-tax, asset-level Excel cash flow model evaluating the economics, debt service coverage, and leverage sensitivity of a single modern narrowbody aircraft (e.g., A320neo) over a 10-year (120-month) hold period.

Core lease, leverage, and funding inputs are **calibrated to public aircraft lessor filings** (primarily **BOC Aviation Limited** FY2024 Annual Report and FY2023 full-year results announcement), while single-aircraft technical, maintenance reserve, and exit parameters are explicitly flagged as **illustrative structural placeholders**.

---

## Highlights & Engineering Design

* **Zero VBA & Cross-Platform Dynamic Sensitivities:** Instead of volatile Excel `{=TABLE()}` data tables (which fail in Google Sheets and require manual recalculation in some viewers), all 55 sensitivity IRR outputs are powered by a live, collapsible 120-month formula engine (`Assumptions` rows `52–146`, grouped and hidden by default). Changing any base assumption or sensitivity axis header updates every output automatically.
* **Institutional Formatting Conventions:** Color-coded inputs and links (Blue = hardcoded input, Black = same-sheet formula, Green = cross-sheet link), frozen panes (`E8`), clean flow-vs-balance summation rules, conditional formatting on DSCR (`<1.0x` red / `≥1.25x` green), and two native Excel charts.
* **Built-In Integrity Checks:** Five automated audit checks (`Cash Flow & Debt!C43:C47`) roll up into a master status indicator (`Summary & Sensitivity!F10` → `ALL OK`).
* **Transparent Data Provenance:** Distinguishes portfolio-level public filing proxies from unbundled single-asset deal assumptions directly inside `Assumptions!D4:D42` and the `Scope & Limitations` footnotes.

---

## Base Case Summary (Option A — BOC Aviation FY2024 Proxy)

| Metric | Value | Notes |
| :--- | :---: | :--- |
| **Total Acquisition Cost (`M0`)** | **$50,750,000** | $50.0M purchase price + 1.5% acquisition fee |
| **Initial Debt / Equity (`M0`)** | **$35,714,286 / $15,035,714** | 71.4% D/Cap proxy (`=2.5/(2.5+1)`); 4.50% fixed, 30% balloon |
| **Monthly Debt Payment (PMT)** | **$270,930** | 120-month amortization with $15.0M target balloon |
| **Total Equity Invested** | **$16,298,503** | Includes $1.26M downtime equity top-up (`M96–M98`) |
| **Total 10Y NOI** | **$45,977,500** | 95m Lease 1 + 3m downtime + 22m Lease 2, net of fees |
| **Total Interest Paid** | **($11,797,262)** | Reconciles exactly to `SUM(LCF) − SUM(UFCF)` |
| **Total Net Equity Profit (LCF)** | **$12,830,238** | Net cash distributions minus total equity invested |
| **Equity Multiple (MOIC)** | **1.79x** | Total equity inflows ($29.13M) ÷ invested ($16.30M) |
| **Unlevered XIRR / XNPV (`@7.1%`)** | **6.29% / ($2,280,045)** | Pre-tax asset-level return |
| **Levered XIRR / XNPV (`@10.0%`)** | **9.71% / ($241,830)** | **+341 bps** positive leverage spread vs. unlevered |
| **DSCR (Min / Avg)** | **0.98x / 1.41x** | Year 1–7: 1.51x · Year 8: 1.34x · Year 9: **0.98x** · Year 10: 1.28x |
| **M84 Heavy Check MR Buffer** | **$540,000 surplus** | $5.04M MR accrued vs. $4.50M gross check ($0 shortfall) |
| **Master Model Check** | **`ALL OK`** | All 5 integrity checks passing |

### Key Analytical Takeaways

1. **Positive Leverage Across Base Assumptions:** Because the unlevered asset XIRR (**6.29%**) clears the fixed cost of debt (**4.50%**), debt financing lifts levered equity XIRR to **9.71%** (**+341 bps**).
2. **Shifted Negative-Leverage Crossover:** At 4.50% debt cost, leverage turns negative only below roughly **42.9% gross residual value** (~4.59% IRR). Every residual scenario tested in the 45%–65% base grid generates positive leverage.
3. **Year 9 Liquidity Pinch (Transition Window):** With a 95-month initial lease, the 3-month transition downtime falls across **M96–M98** (spanning Year 8–Year 9). Coupled with a 15% re-lease haircut, Year 9 DSCR dips to **0.98x**, requiring **$1.26M** in cumulative equity top-ups ($420.9K/month during M96–M98).
4. **Maintenance Reserve Escrow Cushion:** At $60K/month, the segregated MR pool accumulates **$5.04M** by Month 84, fully funding the **$4.50M** heavy check with a **$540K** buffer. Under conservative `0%` MR retention at exit, the remaining **$2.52M** ending balance transfers with the aircraft at Month 120.

---

## Sensitivity Analysis Highlights

### 1. Levered XIRR: Gross Residual Value × Fixed Debt Rate

| Gross Residual \ Debt Rate | 3.5% | 4.0% | **4.5% (Base)** | 5.0% | 5.5% |
| :---: | :---: | :---: | :---: | :---: | :---: |
| **45%** | 7.98% | 6.69% | 5.39% | 4.07% | 2.74% |
| **50%** | 9.43% | 8.25% | 7.05% | 5.85% | 4.64% |
| **55%** | 10.70% | 9.58% | 8.47% | 7.35% | 6.23% |
| **60% (Base)** | 11.81% | 10.76% | **9.71%** | 8.65% | 7.60% |
| **65%** | 12.82% | 11.81% | 10.81% | 9.81% | 8.81% |

### 2. Re-lease Stress Grid (`Assumptions!G13:L18`)

Across **0–12 months** of transition downtime and **5%–25%** Lease 2 rent haircuts (at 60% residual / 4.50% debt rate), Levered XIRR spans **6.70%** (12m DT, 25% haircut) to **11.03%** (0m DT, 5% haircut).

### 3. Leverage Effect Across Residual Values

| Gross Residual (% of P0) | Unlevered XIRR | Levered XIRR | Spread (bps) | Effect |
| :---: | :---: | :---: | :---: | :--- |
| **45%** | 4.82% | 5.39% | +57 bps | Positive leverage |
| **50%** | 5.34% | 7.05% | +172 bps | Positive leverage |
| **55%** | 5.83% | 8.47% | +264 bps | Positive leverage |
| **60% (Base)** | **6.29%** | **9.71%** | **+341 bps** | **Base case** |
| **65%** | 6.74% | 10.81% | +407 bps | Positive leverage |

---

## Data Calibration: Public Filing Proxies vs. Illustrative Inputs

Public aircraft lessors report **portfolio-level averages**, not single-aircraft lease contracts. Out of **23 editable input cells** (`Assumptions!C4:C42`, excluding 7 formula rows), **5 inputs (21.7%)** are anchored to public filings and **18 inputs** remain structural or illustrative placeholders.

### Public-Filing-Calibrated Proxies (5 Inputs)

| Cell | Input | Model Value | Source & Proxy Caveat |
| :--- | :--- | :---: | :--- |
| `C12` | Lease 1 Term (mo) | **`95`** | **BOC Aviation FY2024 Annual Report:** Weighted-average remaining lease term of **7.9 yrs** (~94.8m). Represents a seasoned fleet average, not a new-delivery lease tenor. |
| `C15` | Lease 1 Monthly LRF | **`=10%/12`** (`0.83%`) | **BOC Aviation FY2024 Annual Report:** Annual operating lease rate factor of **10.0%** (FY2023: 10.0%). Formula form avoids rounding error (`0.83%` hardcoded lowers Levered XIRR by ~15 bps). |
| `C30` | Debt LTV (% of P0) | **`=2.5/(2.5+1)`** (`71.4%`) | **BOC Aviation FY2024 Annual Report:** Net debt-to-equity of **2.5x** converted to `D/(D+E)`. Corporate leverage proxy — not single-asset secured mortgage LTV. |
| `C32` | Annual Fixed Debt Rate | **`4.50%`** | **BOC Aviation FY2024 Annual Report:** Average cost of funds of **4.5%**. |
| `C41` | Unlevered Hurdle Rate | **`7.1%`** | **BOC Aviation FY2023 Full-Year Results:** Net lease yield of **7.1%** (FY2022: 7.0%). Operating yield benchmark — not an asset impairment discount rate. |

### Illustrative / Structural Placeholders (18 Inputs)

| Cells | Parameters | Model Value | Why Not Taken Directly from Annual Reports |
| :--- | :--- | :--- | :--- |
| `C4–C5` | Prototype label, Start date | `A320neo`, `2027-01-01` | User-defined label and closing date. |
| `C6` | Purchase Price (`P0`) | `$50,000,000` | Illustrative narrowbody price (for context, ALC FY24 blended order avg was ~$63.6M incl. widebodies). |
| `C7`, `C39` | Acquisition / Exit selling fees | `1.5%`, `2.0%` | Transaction/remarketing fees are netted or capitalized in aggregate in public filings. |
| `C11`, `C33–C34` | Hold / Amort term, Balloon | `120m`, `120m`, `30.0%` | Deal-level structure assumptions. |
| `C13`, `C16` | Transition downtime, Haircut | `3m`, `15.0%` | Conservative stress assumptions (note: ALC FY25 utilization was 100%; lessors do not disclose single-type re-lease haircuts). |
| `C21` | Asset / Tech Mgmt Fee | `2.0%` | Single-asset ABS servicing fee proxy. *Cross-check:* AerCap FY25 corporate SG&A/Total Rev was ~6.4% incl. SBC (~5.7% excl. SBC vs. basic rent), which includes HQ overhead. Raising `C21` to 5.69%–6.41% lowers Option A Levered XIRR to 8.33%–8.06% (Min DSCR: 0.94x–0.93x). |
| `C22–C26` | Transition cost, MR, Heavy check, MR retained | `$150K/m`, `$60K/m`, `M84`, `$4.5M`, `0%` | Public filings consolidate maintenance rents/liabilities and do not unbundle event-level shop-visit costs or monthly MR rates. |
| `C38` | Gross Residual Value (`% P0`) | `60.0%` | Illustrative Year-10 exit assumption (for context, ALC FY24 reported 25-yr useful life; BOC FY24 fleet appraisal stood +15% vs. NBV). |
| `C42` | Levered Hurdle Rate | `10.0%` | Analyst equity hurdle. *(Optional cross-check: using AerCap FY25 adj. ROE of 15.0% shifts Levered XNPV to -$3.57M.)* |

---

## Workbook Architecture

```text
Narrowbody_Aircraft_Lease_CF_Model.xlsx
├── Assumptions (146 × 124)
│   ├── B4:D42    Single source of inputs + English provenance notes
│   ├── G4:L27    3 dynamic sensitivity tables (base cells navy-outlined)
│   └── R52:R146  Collapsed 120-month scenario engine (click "+" to audit)
├── Cash Flow & Debt (49 × 124)
│   ├── Col D     Month 0 acquisition & debt drawdown
│   ├── E:DT      Months 1–120 monthly operating, MR escrow, debt & equity CFs
│   └── C43:C47   5 automated integrity checks
└── Summary & Sensitivity (57 × 17)
    ├── Top       KPI cards (Returns, Credit/Status, Deal Snapshot)
    ├── Middle    10-year annual summary & DSCR table + Key Takeaways
    └── Bottom    Heatmaps, 2 native charts (Cash Flow Combo & Leverage Curve), Scope & Limitations
```

**Integrity Checks (`Cash Flow & Debt!C43:C47`):**
1. **Sources & Uses:** `M0 Equity + Debt Draw = Total Acquisition Cost`
2. **Debt Payoff:** Ending debt balance at Month 120 equals `$0.00`
3. **Timeline:** Lease 1, Downtime, and Lease 2 month flags match `Assumptions`
4. **CF Reconciliation:** `SUM(LCF) − SUM(UFCF) = SUM(Scheduled Interest)`
5. **MR Non-Negative:** Segregated MR escrow balance remains `≥ $0` across all 120 months

---

## Scope, Limitations & Planned Extensions

* **Tax Basis:** Pre-tax, asset-level model. Excludes MACRS/tax depreciation shields, corporate income taxes, and interest deductibility caps.
* **Credit & Remarketing Risk:** Assumes 100% timely rent and MR collection; excludes lessee default, repossession lag, legal recovery costs, and redelivery disputes.
* **Simplified MR Pool:** Models airframe, engine (PR), LLP, landing gear, and APU reserves as one consolidated escrow pool without end-of-lease true-up formulas.
* **Filing Vintage Note:** Proxy benchmarks reference audited **BOC Aviation FY2024** figures (and **FY2023** net lease yield) for single-company consistency. Subsequent reporting cycles (e.g., BOC Aviation FY2025 Annual Report, published April 2026) should be verified before live underwriting.

**Future Extensions:**
* Add a Python **Monte Carlo simulation** layer (modeling stochastic residual value, downtime, and re-lease haircut distributions for P10/P50/P90 IRR & shortfall probabilities).
* Recalibrate single-asset technical inputs (`C22–C25`) and residual curves against public aircraft **ABS / EETC offering circulars** and appraiser reports.
* Refresh filing proxies directly from the latest audited **FY2025 / 2026** annual reports.

---

## Usage

1. Download `Narrowbody_Aircraft_Lease_CF_Model.xlsx` and open in Microsoft Excel (or Google Sheets).
2. Edit only **blue** cells in `Assumptions` (`C4:C42` and sensitivity axis headers `H4:L4`, `G5:G9`, `H13:L13`, `G14:G18`, `G23:G27`).
3. Confirm `Summary & Sensitivity!F10` displays **`ALL OK`** and `Summary!C6` matches `Assumptions!J8` and `Assumptions!J15`.
4. *Optional:* Paste screenshots of `Summary & Sensitivity` into a `/figures` folder and embed them above the Base Case table for quick preview on GitHub.

## Disclaimer

For educational and portfolio demonstration purposes only. Not investment advice, credit underwriting, or a live aircraft valuation.
