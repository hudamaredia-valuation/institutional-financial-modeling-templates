# Institutional Financial Modeling & Credit Valuation Templates

An open-source suite of institutional-grade Excel valuation models built programmatically using Python (`openpyxl`) and AI-assisted financial engineering. Designed for credit analysts, valuation professionals, and finance students.

---

## Available Templates

### 1. Private Credit & Debt DCF Valuation Model
* **Excel Template:** [`templates/Private_Credit_Debt_DCF_Model.xlsx`](templates/Private_Credit_Debt_DCF_Model.xlsx)
* **Python Generator:** [`generators/build_debt_dcf.py`](generators/build_debt_dcf.py)

A 4-tab discounted cash flow valuation model tailored for fixed and floating-rate corporate debt instruments (ASC 820 / direct lending style):
* **`Assumptions_Inputs`**: Facility terms, `FIXED` vs. `FLOATING` rate toggle, PIK interest capitalization split, market yield buildup (Risk-Free Rate + Credit Spread + Illiquidity Premium), and PD/Recovery assumptions.
* **`SOFR_Forward_Curve`**: Implied semi-annual SOFR forward curve with contractual SOFR floor logic (`=MAX(Forward, Floor)`).
* **`Cash_Flow_Schedule`**: Period-by-period principal compounding (PIK), cash coupon, cumulative survival probability, Expected Credit Loss (ECL), and risk-adjusted cash flows.
* **`Valuation_Sensitivity`**: Fair Value ($ and % of Par), Credit Valuation Adjustment (CVA), Contractual YTM, Macaulay & Modified Duration, and a 2-way sensitivity matrix.

![Private Credit DCF Preview](docs/preview.png)

---

### 2. Enterprise Value (EV) Recovery Waterfall Model
* **Excel Template:** [`templates/EV_Recovery_Waterfall_Model.xlsx`](templates/EV_Recovery_Waterfall_Model.xlsx)
* **Python Generator:** [`generators/build_recovery_waterfall.py`](generators/build_recovery_waterfall.py)

A 3-tab distressed credit and restructuring waterfall model built under Absolute Priority Rules (APR):
* **`Capital_Structure_Inputs`**: Distressed LTM EBITDA, exit multiple, restructuring/advisory fee leakage, encumbered vs. unencumbered collateral pools, and a 6-tranche capital structure (DIP, 1L Revolver, 1L Term Loan B, 2L Notes, Senior Unsecured, and Common Equity).
* **`Waterfall_Allocation`**: Cascading collateral distribution, automatic **deficiency claim spillover** into the *pari passu* general unsecured pool, tranche-level Implied Recovery (%), Loss Given Default (LGD %), and dynamic **Fulcrum Security** identification.
* **`Recovery_Sensitivity`**: Multi-tranche recovery sensitivity across exit EV multiples (`3.50x`–`7.50x`) paired with a native Excel **Recovery Cliff** chart.

![EV Recovery Waterfall Preview](docs/recovery_waterfall_preview.png)

---

## How to Download & Use
1. Navigate to the [`templates/`](templates/) folder above.
2. Click on the `.xlsx` file you want and select **Download raw file** (or the download icon in the top-right corner).
3. Open in Microsoft Excel:
   * **Blue font (`#0000FF`)**: Editable hardcoded inputs
   * **Black font (`#000000`)**: Same-sheet formulas
   * **Green font (`#008000`)**: Cross-sheet links

## Disclaimer
*All figures, curves, spreads, and capital structures are illustrative and provided strictly for educational purposes.*
