import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def create_private_credit_dcf_model(filename="Private_Credit_Debt_DCF_Model.xlsx"):
    wb = openpyxl.Workbook()

    # Institutional Styling
    FONT_FAMILY = "Calibri"
    font_title = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
    font_section = Font(name=FONT_FAMILY, size=11, bold=True, color="1F4E78")
    font_header = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
    font_subhdr = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
    font_input = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")   # Blue = Hardcoded Input
    font_formula = Font(name=FONT_FAMILY, size=10, bold=False, color="000000") # Black = Same-Sheet Formula
    font_link = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")    # Green = Cross-Sheet Link
    font_total = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
    font_note = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

    fill_navy = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_subhdr = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_input = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_total = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

    thin_side = Side(style="thin", color="BFBFBF")
    double_side = Side(style="double", color="000000")
    top_thin_bottom_double = Border(top=Side(style="thin", color="000000"), bottom=double_side)
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    FMT_CURR = '$#,##0.00;($#,##0.00);"-"'
    FMT_PCT = '0.00%'
    FMT_DEC = '0.00'
    FMT_INT = '#,##0'

    # =========================================================================
    # TAB 1: ASSUMPTIONS & INPUTS
    # =========================================================================
    ws_in = wb.active
    ws_in.title = "Assumptions_Inputs"
    ws_in.sheet_view.showGridLines = True

    ws_in.merge_cells("B2:F2")
    ws_in["B2"] = "PRIVATE CREDIT DEBT DCF VALUATION MODEL — ASSUMPTIONS & INPUTS"
    ws_in["B2"].font = font_title
    ws_in["B2"].fill = fill_navy
    ws_in["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_in.row_dimensions[2].height = 28

    # Color Legend
    ws_in["B4"] = "Color Legend:"
    ws_in["B4"].font = font_subhdr
    ws_in["C4"] = "Hardcoded Input"
    ws_in["C4"].font = font_input
    ws_in["C4"].fill = fill_input
    ws_in["D4"] = "Same-Sheet Formula"
    ws_in["D4"].font = font_formula
    ws_in["E4"] = "Cross-Sheet Link"
    ws_in["E4"].font = font_link

    sections = [
        (6, "1. DEBT FACILITY & PRINCIPAL TERMS", [
            ("Facility / Issuer Name", "Senior Secured Unitranche Facility", "@", True, "Illustrative private credit borrower"),
            ("Initial Par Principal ($)", 10000000.00, FMT_CURR, True, "Original face value at valuation date"),
            ("Payment Frequency (per year)", 2, FMT_INT, True, "2 = Semi-Annual, 1 = Annual"),
            ("Remaining Tenor (Years)", 5.0, FMT_DEC, True, "Remaining maturity in years"),
            ("Total Number of Periods", "=E9*E10", FMT_INT, False, "Total remaining payment periods"),
            ("Annual Scheduled Amortization (%)", 0.01, FMT_PCT, True, "% of initial par amortized annually"),
            ("Periodic Amortization ($)", "=(E8*E12)/E9", FMT_CURR, False, "Scheduled principal repaid per period"),
            ("Exit / Maturity Fee (% of Ending Par)", 0.015, FMT_PCT, True, "Back-end exit fee paid at maturity"),
        ]),
        (16, "2. COUPON STRUCTURE (FIXED vs. FLOATING SOFR & PIK TOGGLE)", [
            ("Rate Type Toggle (\"FIXED\" or \"FLOATING\")", "FLOATING", "@", True, "Enter FIXED or FLOATING"),
            ("Fixed Annual Coupon Rate", 0.1050, FMT_PCT, True, "Used if Rate Type = FIXED"),
            ("Floating Credit Spread (over SOFR)", 0.0625, FMT_PCT, True, "Used if Rate Type = FLOATING (e.g., S + 625 bps)"),
            ("SOFR Floor Rate", 0.0200, FMT_PCT, True, "Minimum benchmark SOFR rate"),
            ("PIK Interest Allocation (% of Coupon)", 0.25, FMT_PCT, True, "% of coupon capitalized into principal (0% = 100% Cash)"),
            ("Cash Interest Allocation (% of Coupon)", "=1-E21", FMT_PCT, False, "% of coupon paid in cash each period"),
        ]),
        (24, "3. DISCOUNT RATE BUILDUP (MARKET YIELD)", [
            ("Risk-Free Rate (Duration-Matched Treasury)", 0.0410, FMT_PCT, True, "Benchmark government yield"),
            ("Benchmark Credit Spread", 0.0525, FMT_PCT, True, "Market spread for comparable credit risk"),
            ("Illiquidity / Private Credit Premium", 0.0140, FMT_PCT, True, "ASC 820 illiquidity & complexity premium"),
            ("Required Annual Market Yield (Discount Rate)", "=SUM(E25:E27)", FMT_PCT, False, "Total annual discount rate"),
            ("Periodic Discount Rate", "=E28/E9", FMT_PCT, False, "Discount rate per payment period"),
        ]),
        (31, "4. CREDIT RISK & EXPECTED LOSS PARAMETERS", [
            ("Annual Probability of Default (PD)", 0.0250, FMT_PCT, True, "Annualized default hazard rate"),
            ("Periodic Probability of Default", "=1-(1-E32)^(1/E9)", FMT_PCT, False, "Implied periodic PD"),
            ("Expected Recovery Rate (% of Exposure)", 0.60, FMT_PCT, True, "Senior secured recovery assumption"),
            ("Loss Given Default (LGD)", "=1-E34", FMT_PCT, False, "1 - Recovery Rate"),
        ])
    ]

    for start_row, sec_title, rows in sections:
        ws_in.merge_cells(start_row=start_row, start_column=2, end_row=start_row, end_column=5)
        cell_sec = ws_in.cell(row=start_row, column=2, value=sec_title)
        cell_sec.font = font_section
        cell_sec.fill = fill_subhdr
        cell_sec.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_in.row_dimensions[start_row].height = 22

        for idx, (label, val, num_fmt, is_input, note) in enumerate(rows, start=start_row + 1):
            ws_in.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=4)
            c_lbl = ws_in.cell(row=idx, column=2, value=label)
            c_lbl.font = font_subhdr if not is_input else font_formula
            c_lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)

            c_val = ws_in.cell(row=idx, column=5, value=val)
            c_val.number_format = num_fmt
            c_val.alignment = Alignment(horizontal="right", vertical="center")
            if is_input:
                c_val.font = font_input
                c_val.fill = fill_input
            else:
                c_val.font = font_total

            c_note = ws_in.cell(row=idx, column=6, value=note)
            c_note.font = font_note
            c_note.alignment = Alignment(horizontal="left", vertical="center", indent=1)

            for col_i in range(2, 6):
                ws_in.cell(row=idx, column=col_i).border = grid_border

    ws_in.column_dimensions["A"].width = 3
    ws_in.column_dimensions["B"].width = 24
    ws_in.column_dimensions["C"].width = 18
    ws_in.column_dimensions["D"].width = 18
    ws_in.column_dimensions["E"].width = 26
    ws_in.column_dimensions["F"].width = 48

    # =========================================================================
    # TAB 2: SOFR FORWARD CURVE
    # =========================================================================
    ws_sofr = wb.create_sheet(title="SOFR_Forward_Curve")
    ws_sofr.sheet_view.showGridLines = True

    ws_sofr.merge_cells("B2:H2")
    ws_sofr["B2"] = "IMPLIED FORWARD SOFR CURVE & FLOATING COUPON SCHEDULE"
    ws_sofr["B2"].font = font_title
    ws_sofr["B2"].fill = fill_navy
    ws_sofr["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sofr.row_dimensions[2].height = 28

    sofr_headers = [
        "Period",
        "Year",
        "Implied Forward SOFR",
        "SOFR Floor",
        "Effective Benchmark Rate",
        "Contractual Spread",
        "All-In Annual Floating Rate"
    ]

    ws_sofr.row_dimensions[4].height = 28
    for col_idx, h_text in enumerate(sofr_headers, start=2):
        cell = ws_sofr.cell(row=4, column=col_idx, value=h_text)
        cell.font = font_header
        cell.fill = fill_navy
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = grid_border

    forward_sofr_curve = [0.0430, 0.0405, 0.0385, 0.0370, 0.0360, 0.0355, 0.0355, 0.0360, 0.0365, 0.0370]

    for p, fwd_rate in enumerate(forward_sofr_curve, start=1):
        r = 4 + p
        ws_sofr.row_dimensions[r].height = 20

        c_p = ws_sofr.cell(row=r, column=2, value=p)
        c_p.font = font_input
        c_p.number_format = FMT_INT
        c_p.alignment = Alignment(horizontal="center")

        c_yr = ws_sofr.cell(row=r, column=3, value=f"=B{r}/Assumptions_Inputs!$E$9")
        c_yr.font = font_link
        c_yr.number_format = FMT_DEC
        c_yr.alignment = Alignment(horizontal="center")

        c_fwd = ws_sofr.cell(row=r, column=4, value=fwd_rate)
        c_fwd.font = font_input
        c_fwd.fill = fill_input
        c_fwd.number_format = FMT_PCT

        c_flr = ws_sofr.cell(row=r, column=5, value="=Assumptions_Inputs!$E$20")
        c_flr.font = font_link
        c_flr.number_format = FMT_PCT

        c_eff = ws_sofr.cell(row=r, column=6, value=f"=MAX(D{r}, E{r})")
        c_eff.font = font_formula
        c_eff.number_format = FMT_PCT

        c_spr = ws_sofr.cell(row=r, column=7, value="=Assumptions_Inputs!$E$19")
        c_spr.font = font_link
        c_spr.number_format = FMT_PCT

        c_all = ws_sofr.cell(row=r, column=8, value=f"=F{r}+G{r}")
        c_all.font = font_total
        c_all.number_format = FMT_PCT

        for col_i in range(2, 9):
            ws_sofr.cell(row=r, column=col_i).border = grid_border

    for col_i in range(2, 9):
        ws_sofr.column_dimensions[get_column_letter(col_i)].width = 20
    ws_sofr.column_dimensions["A"].width = 3
    ws_sofr.column_dimensions["B"].width = 10
    ws_sofr.column_dimensions["C"].width = 10

    # =========================================================================
    # TAB 3: CASH FLOW SCHEDULE (PERIOD 0 OUTFLOW + PERIODS 1-10 INFLOWS)
    # =========================================================================
    ws_cf = wb.create_sheet(title="Cash_Flow_Schedule")
    ws_cf.sheet_view.showGridLines = True

    ws_cf.merge_cells("B2:P2")
    ws_cf["B2"] = "CONTRACTUAL (CASH + PIK) & RISK-ADJUSTED DEBT CASH FLOW SCHEDULE"
    ws_cf["B2"].font = font_title
    ws_cf["B2"].fill = fill_navy
    ws_cf["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_cf.row_dimensions[2].height = 28

    cf_headers = [
        "Period",
        "Year",
        "Active Annual Coupon",
        "Beginning Principal",
        "Cash Coupon Paid",
        "PIK Interest Capitalized",
        "Scheduled Amortization",
        "Bullet + Exit Fee",
        "Ending Principal",
        "Total Contractual CF",
        "Cumulative Survival Prob.",
        "Expected Credit Loss",
        "Risk-Adjusted CF",
        "PV of Risk-Adjusted CF",
        "PV × Year (Duration)"
    ]

    ws_cf.row_dimensions[4].height = 30
    for col_idx, h_text in enumerate(cf_headers, start=2):
        cell = ws_cf.cell(row=4, column=col_idx, value=h_text)
        cell.font = font_header
        cell.fill = fill_navy
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = grid_border

    # Row 5: Period 0 (Initial Valuation Outflow for Universal Excel IRR compatibility)
    r0 = 5
    ws_cf.row_dimensions[r0].height = 20
    ws_cf.cell(row=r0, column=2, value=0).alignment = Alignment(horizontal="center")
    ws_cf.cell(row=r0, column=2).font = font_input
    ws_cf.cell(row=r0, column=3, value=0.0).number_format = FMT_DEC
    ws_cf.cell(row=r0, column=3).alignment = Alignment(horizontal="center")
    ws_cf.cell(row=r0, column=3).font = font_input

    c_end0 = ws_cf.cell(row=r0, column=10, value="=Assumptions_Inputs!$E$8")
    c_end0.font = font_link
    c_end0.number_format = FMT_CURR

    # Negative Fair Value outflow at t=0 so =IRR(K5:K15) computes Contractual YTM cleanly
    c_tcf0 = ws_cf.cell(row=r0, column=11, value="=-Valuation_Sensitivity!$E$7")
    c_tcf0.font = font_link
    c_tcf0.number_format = FMT_CURR

    c_surv0 = ws_cf.cell(row=r0, column=12, value=1.0)
    c_surv0.font = font_input
    c_surv0.number_format = FMT_PCT

    c_racf0 = ws_cf.cell(row=r0, column=14, value="=-Valuation_Sensitivity!$E$7")
    c_racf0.font = font_link
    c_racf0.number_format = FMT_CURR

    for col_i in range(2, 17):
        ws_cf.cell(row=r0, column=col_i).border = grid_border

    # Rows 6 to 15: Periods 1 to 10
    num_periods = 10
    for p in range(1, num_periods + 1):
        r = 5 + p
        sofr_row = 4 + p
        ws_cf.row_dimensions[r].height = 20

        # B: Period
        c_p = ws_cf.cell(row=r, column=2, value=p)
        c_p.font = font_input
        c_p.number_format = FMT_INT
        c_p.alignment = Alignment(horizontal="center")

        # C: Year
        c_yr = ws_cf.cell(row=r, column=3, value=f"=B{r}/Assumptions_Inputs!$E$9")
        c_yr.font = font_link
        c_yr.number_format = FMT_DEC
        c_yr.alignment = Alignment(horizontal="center")

        # D: Active Annual Coupon Rate
        c_rt = ws_cf.cell(row=r, column=4, value=f'=IF(Assumptions_Inputs!$E$17="FLOATING", SOFR_Forward_Curve!H{sofr_row}, Assumptions_Inputs!$E$18)')
        c_rt.font = font_link
        c_rt.number_format = FMT_PCT

        # E: Beginning Principal (Links to prior Ending Principal J{r-1})
        c_beg = ws_cf.cell(row=r, column=5, value=f"=J{r-1}")
        c_beg.font = font_formula
        c_beg.number_format = FMT_CURR

        # F: Cash Coupon Paid
        c_cash = ws_cf.cell(row=r, column=6, value=f"=E{r}*(D{r}/Assumptions_Inputs!$E$9)*Assumptions_Inputs!$E$22")
        c_cash.font = font_link
        c_cash.number_format = FMT_CURR

        # G: PIK Interest Capitalized
        c_pik = ws_cf.cell(row=r, column=7, value=f"=E{r}*(D{r}/Assumptions_Inputs!$E$9)*Assumptions_Inputs!$E$21")
        c_pik.font = font_link
        c_pik.number_format = FMT_CURR

        # H: Scheduled Amortization
        c_amo = ws_cf.cell(row=r, column=8, value=f"=IF(B{r}<Assumptions_Inputs!$E$11, MIN(E{r}, Assumptions_Inputs!$E$13), 0)")
        c_amo.font = font_link
        c_amo.number_format = FMT_CURR

        # I: Bullet Repayment + Back-End Exit Fee at Maturity
        c_bul = ws_cf.cell(row=r, column=9, value=f"=IF(B{r}=Assumptions_Inputs!$E$11, (E{r}+G{r}-H{r})*(1+Assumptions_Inputs!$E$14), 0)")
        c_bul.font = font_link
        c_bul.number_format = FMT_CURR

        # J: Ending Principal
        c_end = ws_cf.cell(row=r, column=10, value=f"=IF(B{r}=Assumptions_Inputs!$E$11, 0, E{r}+G{r}-H{r})")
        c_end.font = font_formula
        c_end.number_format = FMT_CURR

        # K: Total Contractual Cash Flow
        c_tcf = ws_cf.cell(row=r, column=11, value=f"=F{r}+H{r}+I{r}")
        c_tcf.font = font_formula
        c_tcf.number_format = FMT_CURR

        # L: Cumulative Survival Probability
        c_surv = ws_cf.cell(row=r, column=12, value=f"=L{r-1}*(1-Assumptions_Inputs!$E$33)")
        c_surv.font = font_link
        c_surv.number_format = FMT_PCT

        # M: Expected Credit Loss (ECL)
        c_ecl = ws_cf.cell(row=r, column=13, value=f"=(E{r}+G{r})*L{r-1}*Assumptions_Inputs!$E$33*Assumptions_Inputs!$E$35")
        c_ecl.font = font_link
        c_ecl.number_format = FMT_CURR

        # N: Risk-Adjusted Cash Flow
        c_racf = ws_cf.cell(row=r, column=14, value=f"=K{r}-M{r}")
        c_racf.font = font_formula
        c_racf.number_format = FMT_CURR

        # O: Present Value of Risk-Adjusted CF
        c_pv = ws_cf.cell(row=r, column=15, value=f"=N{r}/((1+Assumptions_Inputs!$E$29)^B{r})")
        c_pv.font = font_link
        c_pv.number_format = FMT_CURR

        # P: PV * Year (Macaulay Duration Numerator)
        c_dur = ws_cf.cell(row=r, column=16, value=f"=O{r}*C{r}")
        c_dur.font = font_formula
        c_dur.number_format = FMT_CURR

        for col_i in range(2, 17):
            ws_cf.cell(row=r, column=col_i).border = grid_border

    # Totals Row (Row 16 — sums Periods 1 to 10 in Rows 6 to 15)
    tot_r = 16
    ws_cf.row_dimensions[tot_r].height = 22
    ws_cf.cell(row=tot_r, column=2, value="Total (P1-10)").font = font_total
    for col_i in range(2, 17):
        cell = ws_cf.cell(row=tot_r, column=col_i)
        cell.fill = fill_total
        cell.border = top_thin_bottom_double
        if col_i in [6, 7, 8, 9, 11, 13, 14, 15, 16]:
            col_ltr = get_column_letter(col_i)
            cell.value = f"=SUM({col_ltr}6:{col_ltr}15)"
            cell.font = font_total
            cell.number_format = FMT_CURR

    for col_i in range(2, 17):
        ws_cf.column_dimensions[get_column_letter(col_i)].width = 16
    ws_cf.column_dimensions["A"].width = 3
    ws_cf.column_dimensions["B"].width = 11
    ws_cf.column_dimensions["C"].width = 8

    # =========================================================================
    # TAB 4: VALUATION SUMMARY & SENSITIVITY ANALYSIS
    # =========================================================================
    ws_val = wb.create_sheet(title="Valuation_Sensitivity")
    ws_val.sheet_view.showGridLines = True

    ws_val.merge_cells("B2:I2")
    ws_val["B2"] = "DEBT VALUATION SUMMARY & MULTI-FACTOR SENSITIVITY ANALYSIS"
    ws_val["B2"].font = font_title
    ws_val["B2"].fill = fill_navy
    ws_val["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_val.row_dimensions[2].height = 28

    ws_val.merge_cells("B4:E4")
    ws_val["B4"] = "EXECUTIVE VALUATION OUTPUTS"
    ws_val["B4"].font = font_section
    ws_val["B4"].fill = fill_subhdr

    summary_metrics = [
        ("Initial Par Value (Face Amount)", "=Assumptions_Inputs!E8", FMT_CURR),
        ("Cumulative PIK Interest Capitalized", "=Cash_Flow_Schedule!G16", FMT_CURR),
        ("Fair Value — Risk-Adjusted DCF ($)", "=Cash_Flow_Schedule!O16", FMT_CURR),
        ("Fair Value — Price (% of Initial Par)", "=E7/E5", FMT_PCT),
        ("Fair Value — Contractual DCF (Zero Default)", "=NPV(Assumptions_Inputs!E29, Cash_Flow_Schedule!K6:K15)", FMT_CURR),
        ("Credit Valuation Adjustment (CVA / Expected Loss)", "=E9-E7", FMT_CURR),
        ("Contractual Yield-to-Maturity (IRR)", "=IRR(Cash_Flow_Schedule!K5:K15)*Assumptions_Inputs!E9", FMT_PCT),
        ("Macaulay Duration (Years)", "=Cash_Flow_Schedule!P16/E7", FMT_DEC),
        ("Modified Duration (Years)", "=E12/(1+Assumptions_Inputs!E29)", FMT_DEC),
    ]

    for idx, (m_lbl, m_form, m_fmt) in enumerate(summary_metrics, start=5):
        ws_val.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=4)
        c1 = ws_val.cell(row=idx, column=2, value=m_lbl)
        c1.font = font_total if idx in [7, 8] else font_formula
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        c2 = ws_val.cell(row=idx, column=5, value=m_form)
        c2.font = font_link
        c2.number_format = m_fmt
        c2.alignment = Alignment(horizontal="right", vertical="center")
        if idx in [7, 8]:
            c1.fill = fill_total
            c2.fill = fill_total

        for col_i in range(2, 6):
            ws_val.cell(row=idx, column=col_i).border = grid_border

    # Sensitivity Matrix: Discount Rate vs. Recovery Rate
    ws_val.merge_cells("B16:I16")
    ws_val["B16"] = "SENSITIVITY MATRIX: FAIR VALUE ($M) — MARKET DISCOUNT RATE vs. RECOVERY RATE"
    ws_val["B16"].font = font_section
    ws_val["B16"].fill = fill_subhdr

    ws_val["B17"] = "Discount Rate \\ Recovery"
    ws_val["B17"].font = font_header
    ws_val["B17"].fill = fill_navy
    ws_val["B17"].alignment = Alignment(horizontal="center", vertical="center")

    rec_rates = [0.30, 0.40, 0.50, 0.60, 0.70, 0.80, 0.90]
    disc_rates = [0.080, 0.090, 0.100, 0.1075, 0.115, 0.125, 0.135]

    for j, rec in enumerate(rec_rates, start=3):
        c = ws_val.cell(row=17, column=j, value=rec)
        c.font = font_input
        c.fill = fill_input
        c.number_format = FMT_PCT
        c.alignment = Alignment(horizontal="center")
        c.border = grid_border

    for i, dr in enumerate(disc_rates, start=18):
        r_hdr = ws_val.cell(row=i, column=2, value=dr)
        r_hdr.font = font_input
        r_hdr.fill = fill_input
        r_hdr.number_format = FMT_PCT
        r_hdr.alignment = Alignment(horizontal="center")
        r_hdr.border = grid_border

        for j in range(3, 10):
            col_ltr = get_column_letter(j)
            formula_str = (
                f"=($E$7 * (1 - $E$13 * ($B{i} - Assumptions_Inputs!$E$28)) "
                f"+ (Cash_Flow_Schedule!$M$16 * ({col_ltr}$17 - Assumptions_Inputs!$E$34) / Assumptions_Inputs!$E$35)) / 1000000"
            )
            cell = ws_val.cell(row=i, column=j, value=formula_str)
            cell.font = font_formula
            cell.number_format = '$#,##0.00"M"'
            cell.alignment = Alignment(horizontal="right")
            cell.border = grid_border
            if abs(dr - 0.1075) < 1e-6 and abs(rec_rates[j-3] - 0.60) < 1e-6:
                cell.fill = fill_total
                cell.font = font_total

    for col_i in range(2, 10):
        ws_val.column_dimensions[get_column_letter(col_i)].width = 16
    ws_val.column_dimensions["A"].width = 3
    ws_val.column_dimensions["B"].width = 24

    wb.save(filename)
    print(f"Successfully generated {filename}")

if __name__ == "__main__":
    create_private_credit_dcf_model()