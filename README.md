# Institutional Financial Modeling & Credit Valuation Templates

An open-source collection of institutional-grade Excel valuation models built programmatically using Python (`openpyxl`) and AI-assisted financial engineering. Designed for students, credit analysts, and valuation professionals.

## Available Models

### 1. Private Credit & Debt DCF Valuation Model (`templates/Private_Credit_Debt_DCF_Model.xlsx`)
A 4-tab discounted cash flow model tailored for fixed and floating-rate corporate debt instruments (ASC 820 / private credit style):
* **`Assumptions_Inputs`**: Facility terms, Fixed vs. Floating rate toggle, PIK interest capitalization split, market yield buildup, and PD/Recovery assumptions.
* **`SOFR_Forward_Curve`**: Implied semi-annual SOFR forward curve with contractual SOFR floor logic.
* **`Cash_Flow_Schedule`**: Period-by-period principal compounding (PIK), cash coupon, cumulative survival probability, Expected Credit Loss (ECL), and risk-adjusted cash flows.
* **`Valuation_Sensitivity`**: Fair Value ($ and % of Par), Credit Valuation Adjustment (CVA), Macaulay/Modified Duration, and 2-way sensitivity matrices.

![Model Preview](docs/preview.png)

## How to Download & Use
1. Navigate to the `templates/` folder above.
2. Click on `Private_Credit_Debt_DCF_Model.xlsx` and click **Download raw file** (or the download icon).
3. Open in Microsoft Excel. All blue-font cells (`#0000FF`) are editable inputs; black and green cells update dynamically.

## Disclaimer
*All figures, curves, and spreads are illustrative and provided strictly for educational purposes.*
