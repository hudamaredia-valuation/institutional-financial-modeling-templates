import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

def create_recovery_waterfall_model(filename="EV_Recovery_Waterfall_Model.xlsx"):
    wb = openpyxl.Workbook()

    # Institutional Styling
    FONT_FAMILY = "Calibri"
    font_title = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
    font_section = Font(name=FONT_FAMILY, size=11, bold=True, color="1F4E78")
    font_header = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
    font_subhdr = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
    font_input = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")    # Blue = Hardcoded Input
    font_formula = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")  # Black = Same-Sheet Formula
    font_link = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")     # Green = Cross-Sheet Link
    font_total = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
    font_fulcrum = Font(name=FONT_FAMILY, size=10, bold=True, color="9C0006")  # Dark Red = Fulcrum Alert
    font_note = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

    fill_navy = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_subhdr = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_input = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_total = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    fill_fulcrum = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    thin_side = Side(style="thin", color="BFBFBF")
    double_side = Side(style="double", color="000000")
    top_thin_bottom_double = Border(top=Side(style="thin", color="000000"), bottom=double_side)
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    FMT_CURR = '$#,##0.00;($#,##0.00);"-"'
    FMT_PCT = '0.00%'
    FMT_MULT = '0.00"x"'

    # =========================================================================
    # TAB 1: CAPITAL STRUCTURE & DISTRESSED EV INPUTS
    # =========================================================================
    ws_in = wb.active
    ws_in.title = "Capital_Structure_Inputs"
    ws_in.sheet_view.showGridLines = True

    ws_in.merge_cells("B2:H2")
    ws_in["B2"] = "PRIVATE CREDIT ENTERPRISE VALUE (EV) RECOVERY WATERFALL — INPUTS"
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

    # Section 1: Distressed Enterprise Value & Collateral Pool Setup
    ws_in.merge_cells("B6:F6")
    ws_in["B6"] = "1. DISTRESSED ENTERPRISE VALUE & COLLATERAL POOL ALLOCATION"
    ws_in["B6"].font = font_section
    ws_in["B6"].fill = fill_subhdr
    ws_in["B6"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_in.row_dimensions[6].height = 22

    ev_rows = [
        ("Borrower / Restructuring Case", "Apex Industrial Holdings LLC", "@", True, "Illustrative distressed private credit borrower"),
        ("Distressed / Restructuring LTM EBITDA ($)", 42000000.00, FMT_CURR, True, "Normalized restructuring EBITDA"),
        ("Distressed Exit / Reorganization EV Multiple", 5.50, FMT_MULT, True, "Valuation multiple at emergence / sale"),
        ("Gross Enterprise Value ($)", "=E8*E9", FMT_CURR, False, "Implied Gross Enterprise Value"),
        ("Less: Restructuring, Legal & Advisory Fees (%)", 0.045, FMT_PCT, True, "Chapter 11 / out-of-court professional fees"),
        ("Less: Restructuring & Advisory Fees ($)", "=E10*E11", FMT_CURR, False, "Total administrative fee leakage"),
        ("Net Distributable Enterprise Value ($)", "=E10-E12", FMT_CURR, False, "Total value available for creditor waterfall"),
        ("Encumbered Collateral Share (% of Net EV)", 0.85, FMT_PCT, True, "% of Net EV subject to 1L/2L security liens"),
        ("Unencumbered Asset Pool (% of Net EV)", "=1-E14", FMT_PCT, False, "% of Net EV free of liens (General Unsecured pool)"),
        ("Encumbered Collateral Pool ($)", "=E13*E14", FMT_CURR, False, "Value strictly backing secured liens first"),
        ("Unencumbered Value Pool ($)", "=E13*E15", FMT_CURR, False, "Value shared pari passu by unsecured & deficiency claims"),
    ]

    for idx, (lbl, val, fmt, is_inp, note) in enumerate(ev_rows, start=7):
        ws_in.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=4)
        c_lbl = ws_in.cell(row=idx, column=2, value=lbl)
        c_lbl.font = font_total if idx in [10, 13] else (font_formula if is_inp else font_subhdr)
        c_lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        c_val = ws_in.cell(row=idx, column=5, value=val)
        c_val.number_format = fmt
        c_val.alignment = Alignment(horizontal="right", vertical="center")
        if is_inp:
            c_val.font = font_input
            c_val.fill = fill_input
        else:
            c_val.font = font_total
            if idx == 13:
                c_val.fill = fill_total
                c_lbl.fill = fill_total

        c_note = ws_in.cell(row=idx, column=6, value=note)
        c_note.font = font_note
        c_note.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        for col_i in range(2, 6):
            ws_in.cell(row=idx, column=col_i).border = grid_border

    # Section 2: Capital Structure Tranches (Rows 19 to 26)
    ws_in.merge_cells("B19:H19")
    ws_in["B19"] = "2. MULTI-TRANCHE CAPITAL STRUCTURE (ORDERED BY LEGAL PRIORITY)"
    ws_in["B19"].font = font_section
    ws_in["B19"].fill = fill_subhdr
    ws_in["B19"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_in.row_dimensions[19].height = 22

    cap_headers = [
        "Priority",
        "Debt / Equity Tranche",
        "Lien / Claim Classification",
        "Principal Balance ($)",
        "Accrued Unpaid Interest ($)",
        "Total Allowed Claim ($)",
        "Cumulative Claims ($)"
    ]

    ws_in.row_dimensions[20].height = 26
    for col_idx, h_text in enumerate(cap_headers, start=2):
        cell = ws_in.cell(row=20, column=col_idx, value=h_text)
        cell.font = font_header
        cell.fill = fill_navy
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = grid_border

    tranches = [
        (1, "DIP / Super-Priority Facility", "Super-Priority", 15000000.00, 450000.00),
        (2, "First-Lien Senior Secured Revolver", "1st Lien Secured", 25000000.00, 1125000.00),
        (3, "First-Lien Senior Term Loan B", "1st Lien Secured", 120000000.00, 5700000.00),
        (4, "Second-Lien Senior Secured Notes", "2nd Lien Secured", 45000000.00, 2700000.00),
        (5, "Senior Unsecured Notes & Trade Claims", "General Unsecured", 35000000.00, 1925000.00),
        (6, "Preferred & Common Equity", "Residual Equity", 50000000.00, 0.00),
    ]

    for i, (prio, name, lien_type, prin, acc_int) in enumerate(tranches):
        r = 21 + i
        ws_in.row_dimensions[r].height = 20

        c1 = ws_in.cell(row=r, column=2, value=prio)
        c1.font = font_input
        c1.alignment = Alignment(horizontal="center")

        c2 = ws_in.cell(row=r, column=3, value=name)
        c2.font = font_input
        c2.fill = fill_input

        c3 = ws_in.cell(row=r, column=4, value=lien_type)
        c3.font = font_input
        c3.alignment = Alignment(horizontal="center")

        c4 = ws_in.cell(row=r, column=5, value=prin)
        c4.font = font_input
        c4.fill = fill_input
        c4.number_format = FMT_CURR

        c5 = ws_in.cell(row=r, column=6, value=acc_int)
        c5.font = font_input
        c5.fill = fill_input
        c5.number_format = FMT_CURR

        # Total Allowed Claim = Principal + Accrued Interest
        c6 = ws_in.cell(row=r, column=7, value=f"=E{r}+F{r}")
        c6.font = font_formula
        c6.number_format = FMT_CURR

        # Cumulative Claims
        c7 = ws_in.cell(row=r, column=8, value=f"=G{r}" if i == 0 else f"=H{r-1}+G{r}")
        c7.font = font_formula
        c7.number_format = FMT_CURR

        for col_i in range(2, 9):
            ws_in.cell(row=r, column=col_i).border = grid_border

    # Totals Row (Row 27)
    ws_in.row_dimensions[27].height = 22
    ws_in.cell(row=27, column=3, value="Total Capital Structure").font = font_total
    for col_i in range(2, 9):
        cell = ws_in.cell(row=27, column=col_i)
        cell.fill = fill_total
        cell.border = top_thin_bottom_double
        if col_i in [5, 6, 7]:
            col_ltr = get_column_letter(col_i)
            cell.value = f"=SUM({col_ltr}21:{col_ltr}26)"
            cell.font = font_total
            cell.number_format = FMT_CURR

    ws_in.column_dimensions["A"].width = 3
    ws_in.column_dimensions["B"].width = 10
    ws_in.column_dimensions["C"].width = 34
    ws_in.column_dimensions["D"].width = 20
    ws_in.column_dimensions["E"].width = 20
    ws_in.column_dimensions["F"].width = 22
    ws_in.column_dimensions["G"].width = 22
    ws_in.column_dimensions["H"].width = 22

    # =========================================================================
    # TAB 2: WATERFALL ALLOCATION ENGINE (SECURED + DEFICIENCY SPILLOVER)
    # =========================================================================
    ws_wf = wb.create_sheet(title="Waterfall_Allocation")
    ws_wf.sheet_view.showGridLines = True

    ws_wf.merge_cells("B2:M2")
    ws_wf["B2"] = "ABSOLUTE PRIORITY WATERFALL — SECURED RECOVERY, DEFICIENCY CLAIMS & LGD"
    ws_wf["B2"].font = font_title
    ws_wf["B2"].fill = fill_navy
    ws_wf["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_wf.row_dimensions[2].height = 28

    # Pool Summary Banner (Rows 4-5)
    ws_wf["B4"] = "Net Distributable EV:"
    ws_wf["B4"].font = font_subhdr
    ws_wf["C4"] = "=Capital_Structure_Inputs!E13"
    ws_wf["C4"].font = font_link
    ws_wf["C4"].number_format = FMT_CURR

    ws_wf["E4"] = "Encumbered Collateral Pool:"
    ws_wf["E4"].font = font_subhdr
    ws_wf["F4"] = "=Capital_Structure_Inputs!E16"
    ws_wf["F4"].font = font_link
    ws_wf["F4"].number_format = FMT_CURR

    ws_wf["H4"] = "Unencumbered Asset Pool:"
    ws_wf["H4"].font = font_subhdr
    ws_wf["I4"] = "=Capital_Structure_Inputs!E17"
    ws_wf["I4"].font = font_link
    ws_wf["I4"].number_format = FMT_CURR

    wf_headers = [
        "Tranche Name",
        "Claim Type",
        "Allowed Claim ($)",
        "Collateral Entering ($)",
        "Secured Recovery ($)",
        "Collateral Remaining ($)",
        "Unsecured / Deficiency Claim ($)",
        "Pari Passu Unencumbered Recovery ($)",
        "Total Recovery ($)",
        "Implied Recovery (%)",
        "Implied LGD (%)",
        "Restructuring Status"
    ]

    hdr_r = 6
    ws_wf.row_dimensions[hdr_r].height = 30
    for col_idx, h_text in enumerate(wf_headers, start=2):
        cell = ws_wf.cell(row=hdr_r, column=col_idx, value=h_text)
        cell.font = font_header
        cell.fill = fill_navy
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = grid_border

    # Populate 6 Tranches (Rows 7 to 12, mapping to Capital_Structure_Inputs Rows 21 to 26)
    for i in range(6):
        r = 7 + i
        in_r = 21 + i
        ws_wf.row_dimensions[r].height = 22

        # B: Tranche Name
        c_name = ws_wf.cell(row=r, column=2, value=f"=Capital_Structure_Inputs!C{in_r}")
        c_name.font = font_link

        # C: Claim Type
        c_type = ws_wf.cell(row=r, column=3, value=f"=Capital_Structure_Inputs!D{in_r}")
        c_type.font = font_link
        c_type.alignment = Alignment(horizontal="center")

        # D: Allowed Claim ($)
        c_clm = ws_wf.cell(row=r, column=4, value=f"=Capital_Structure_Inputs!G{in_r}")
        c_clm.font = font_link
        c_clm.number_format = FMT_CURR

        # E: Encumbered Collateral Entering Tranche ($)
        if i == 0:
            c_ent = ws_wf.cell(row=r, column=5, value="=$F$4")
        else:
            c_ent = ws_wf.cell(row=r, column=5, value=f"=G{r-1}")
        c_ent.font = font_formula
        c_ent.number_format = FMT_CURR

        # F: Secured Collateral Recovery ($) — Applies to Super-Priority, 1st Lien, and 2nd Lien
        c_sec_rec = ws_wf.cell(
            row=r, column=6,
            value=f'=IF(OR(C{r}="Super-Priority", C{r}="1st Lien Secured", C{r}="2nd Lien Secured"), MIN(D{r}, E{r}), 0)'
        )
        c_sec_rec.font = font_formula
        c_sec_rec.number_format = FMT_CURR

        # G: Collateral Remaining ($)
        c_rem = ws_wf.cell(row=r, column=7, value=f"=E{r}-F{r}")
        c_rem.font = font_formula
        c_rem.number_format = FMT_CURR

        # H: Unsecured / Deficiency Claim ($) — Unsatisfied secured claim + General Unsecured claims
        c_def = ws_wf.cell(
            row=r, column=8,
            value=f'=IF(C{r}="Residual Equity", 0, D{r}-F{r})'
        )
        c_def.font = font_formula
        c_def.number_format = FMT_CURR

        # I: Pari Passu Unencumbered Pool Recovery ($)
        # Pro-rata share of (Unencumbered Pool + Any leftover unused Encumbered Collateral G12)
        c_unsec_rec = ws_wf.cell(
            row=r, column=9,
            value=f'=IF(C{r}="Residual Equity", MAX(0, ($I$4+$G$12)-SUM($H$7:$H$11)), IF($H$13>0, MIN(H{r}, (H{r}/$H$13)*($I$4+$G$12)), 0))'
        )
        c_unsec_rec.font = font_formula
        c_unsec_rec.number_format = FMT_CURR

        # J: Total Recovery ($)
        c_tot_rec = ws_wf.cell(row=r, column=10, value=f"=F{r}+I{r}")
        c_tot_rec.font = font_total
        c_tot_rec.number_format = FMT_CURR

        # K: Implied Recovery (%)
        c_rec_pct = ws_wf.cell(row=r, column=11, value=f"=IF(D{r}>0, J{r}/D{r}, 0)")
        c_rec_pct.font = font_total
        c_rec_pct.number_format = FMT_PCT

        # L: Implied LGD (%)
        c_lgd = ws_wf.cell(row=r, column=12, value=f'=IF(C{r}="Residual Equity", 0, 1-K{r})')
        c_lgd.font = font_formula
        c_lgd.number_format = FMT_PCT

        # M: Restructuring Status / Fulcrum Flag
        c_flag = ws_wf.cell(
            row=r, column=13,
            value=f'=IF(K{r}>=0.9999, "Par Recovery (Unimpaired)", IF(K{r}>0.0001, "FULCRUM SECURITY", "Impaired / Wiped Out"))'
        )
        c_flag.font = font_subhdr
        c_flag.alignment = Alignment(horizontal="center")

        for col_i in range(2, 14):
            ws_wf.cell(row=r, column=col_i).border = grid_border

    # Totals Row (Row 13)
    tot_r = 13
    ws_wf.row_dimensions[tot_r].height = 22
    ws_wf.cell(row=tot_r, column=2, value="Total Distributions & Claims").font = font_total
    for col_i in range(2, 14):
        cell = ws_wf.cell(row=tot_r, column=col_i)
        cell.fill = fill_total
        cell.border = top_thin_bottom_double
        if col_i in [4, 6, 8, 9, 10]:
            col_ltr = get_column_letter(col_i)
            cell.value = f"=SUM({col_ltr}7:{col_ltr}12)"
            cell.font = font_total
            cell.number_format = FMT_CURR

    # Reconciliation Check Row (Row 15)
    ws_wf["B15"] = "EV Reconciliation Check (Total Distributed vs. Net EV):"
    ws_wf["B15"].font = font_subhdr
    ws_wf["J15"] = "=J13-C4"
    ws_wf["J15"].font = font_total
    ws_wf["J15"].number_format = FMT_CURR

    ws_wf.column_dimensions["A"].width = 3
    ws_wf.column_dimensions["B"].width = 34
    ws_wf.column_dimensions["C"].width = 18
    for col_i in range(4, 13):
        ws_wf.column_dimensions[get_column_letter(col_i)].width = 18
    ws_wf.column_dimensions["M"].width = 24

    # =========================================================================
    # TAB 3: SENSITIVITY MATRIX & RECOVERY CLIFF CHART
    # =========================================================================
    ws_sens = wb.create_sheet(title="Recovery_Sensitivity")
    ws_sens.sheet_view.showGridLines = True

    ws_sens.merge_cells("B2:I2")
    ws_sens["B2"] = "TRANCHE RECOVERY SENSITIVITY BY EXIT EV MULTIPLE & RECOVERY CLIFF"
    ws_sens["B2"].font = font_title
    ws_sens["B2"].fill = fill_navy
    ws_sens["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sens.row_dimensions[2].height = 28

    # Sensitivity Table Header (Row 4)
    ws_sens.merge_cells("B4:I4")
    ws_sens["B4"] = "SENSITIVITY: IMPLIED RECOVERY RATE (%) BY TRANCHE ACROSS EV MULTIPLES (85% ENCUMBERED)"
    ws_sens["B4"].font = font_section
    ws_sens["B4"].fill = fill_subhdr

    sens_headers = [
        "EV / EBITDA Multiple",
        "Net Distributable EV ($M)",
        "DIP Facility",
        "1L Revolver",
        "1L Term Loan B",
        "2nd Lien Notes",
        "Senior Unsecured",
        "Common Equity ($M)"
    ]

    ws_sens.row_dimensions[5].height = 28
    for col_idx, h_text in enumerate(sens_headers, start=2):
        cell = ws_sens.cell(row=5, column=col_idx, value=h_text)
        cell.font = font_header
        cell.fill = fill_navy
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = grid_border

    multiples = [3.50, 4.00, 4.50, 5.00, 5.50, 6.00, 6.50, 7.00, 7.50]

    for idx, mult in enumerate(multiples):
        r = 6 + idx
        ws_sens.row_dimensions[r].height = 20

        # B: EV Multiple
        c_m = ws_sens.cell(row=r, column=2, value=mult)
        c_m.font = font_input
        c_m.fill = fill_input
        c_m.number_format = FMT_MULT
        c_m.alignment = Alignment(horizontal="center")

        # C: Net Distributable EV ($M) = EBITDA * Mult * (1 - Fee%) / 1e6
        c_ev = ws_sens.cell(row=r, column=3, value=f"=(Capital_Structure_Inputs!$E$8*B{r}*(1-Capital_Structure_Inputs!$E$11))/1000000")
        c_ev.font = font_link
        c_ev.number_format = '$#,##0.00"M"'

        # Encumbered Pool ($M) = C{r} * Encumbered%
        # Unencumbered Pool ($M) = C{r} * (1 - Encumbered%)
        # Exact closed-form waterfall formulas across each tranche in ($M):
        # DIP Claim = Waterfall_Allocation!$D$7 / 1e6
        # 1L Rev Claim = Waterfall_Allocation!$D$8 / 1e6
        # 1L TLB Claim = Waterfall_Allocation!$D$9 / 1e6
        # 2L Claim = Waterfall_Allocation!$D$10 / 1e6
        # Unsec Claim = Waterfall_Allocation!$D$11 / 1e6

        enc_expr = f"(C{r}*Capital_Structure_Inputs!$E$14)"
        unenc_expr = f"(C{r}*Capital_Structure_Inputs!$E$15)"

        # D: DIP Recovery %
        c_dip = ws_sens.cell(row=r, column=4, value=f"=MIN(1, {enc_expr}/(Waterfall_Allocation!$D$7/1000000))")
        c_dip.font = font_formula
        c_dip.number_format = FMT_PCT

        # E: 1L Revolver Recovery %
        c_rev = ws_sens.cell(row=r, column=5, value=f"=MIN(1, MAX(0, {enc_expr}-(Waterfall_Allocation!$D$7/1000000))/(Waterfall_Allocation!$D$8/1000000))")
        c_rev.font = font_formula
        c_rev.number_format = FMT_PCT

        # F: 1L Term Loan B Recovery % (Secured + Pro-rata Unencumbered Share of Deficiency)
        tlb_sec = f"MIN(Waterfall_Allocation!$D$9/1000000, MAX(0, {enc_expr}-(Capital_Structure_Inputs!$H$22/1000000)))"
        tlb_def = f"MAX(0, (Waterfall_Allocation!$D$9/1000000) - {tlb_sec})"
        l2_sec = f"MIN(Waterfall_Allocation!$D$10/1000000, MAX(0, {enc_expr}-(Capital_Structure_Inputs!$H$23/1000000)))"
        l2_def = f"MAX(0, (Waterfall_Allocation!$D$10/1000000) - {l2_sec})"
        unsec_clm = "(Waterfall_Allocation!$D$11/1000000)"
        tot_def_pool = f"({tlb_def}+{l2_def}+{unsec_clm})"
        rem_enc = f"MAX(0, {enc_expr}-(Capital_Structure_Inputs!$H$24/1000000))"

        c_tlb = ws_sens.cell(
            row=r, column=6,
            value=f"=MIN(1, ({tlb_sec} + IF({tot_def_pool}>0, ({tlb_def}/{tot_def_pool})*({unenc_expr}+{rem_enc}), 0))/(Waterfall_Allocation!$D$9/1000000))"
        )
        c_tlb.font = font_formula
        c_tlb.number_format = FMT_PCT

        # G: 2nd Lien Recovery %
        c_2l = ws_sens.cell(
            row=r, column=7,
            value=f"=MIN(1, ({l2_sec} + IF({tot_def_pool}>0, ({l2_def}/{tot_def_pool})*({unenc_expr}+{rem_enc}), 0))/(Waterfall_Allocation!$D$10/1000000))"
        )
        c_2l.font = font_formula
        c_2l.number_format = FMT_PCT

        # G: 2nd Lien Recovery %
        c_2l = ws_sens.cell(
            row=r, column=7,
            value=f"=({l2_sec} + IF({tot_def_pool}>0, ({l2_def}/{tot_def_pool})*({unenc_expr}+{rem_enc}), 0))/(Waterfall_Allocation!$D$10/1000000)"
        )
        c_2l.font = font_formula
        c_2l.number_format = FMT_PCT

        # H: Senior Unsecured Recovery %
        c_uns = ws_sens.cell(
            row=r, column=8,
            value=f"=MIN(1, IF({tot_def_pool}>0, ({unsec_clm}/{tot_def_pool})*({unenc_expr}+{rem_enc}), 0)/{unsec_clm})"
        )
        c_uns.font = font_formula
        c_uns.number_format = FMT_PCT

        # I: Common Equity Residual Value ($M)
        c_eq = ws_sens.cell(
            row=r, column=9,
            value=f"=MAX(0, C{r}-(Waterfall_Allocation!$D$13/1000000 - Waterfall_Allocation!$D$12/1000000))"
        )
        c_eq.font = font_formula
        c_eq.number_format = '$#,##0.00"M"'

        for col_i in range(2, 10):
            cell = ws_sens.cell(row=r, column=col_i)
            cell.border = grid_border
            if abs(mult - 5.50) < 1e-6:
                cell.fill = fill_total
                cell.font = font_total

    # Add Native Excel Bar Chart ("Recovery Cliff Across Exit EV Multiples")
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.grouping = "clustered"
    chart.title = "Tranche Recovery Cliff Across Distressed Exit EV Multiples"
    chart.y_axis.title = "Implied Recovery (%)"
    chart.x_axis.title = "Exit EV / EBITDA Multiple"
    chart.y_axis.scaling.min = 0
    chart.y_axis.scaling.max = 1.0
    chart.width = 22
    chart.height = 11

    data = Reference(ws_sens, min_col=4, min_row=5, max_col=8, max_row=14)
    cats = Reference(ws_sens, min_col=2, min_row=6, max_row=14)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws_sens.add_chart(chart, "B17")

    for col_i in range(2, 10):
        ws_sens.column_dimensions[get_column_letter(col_i)].width = 18
    ws_sens.column_dimensions["A"].width = 3
    ws_sens.column_dimensions["B"].width = 20

    wb.save(filename)
    print(f"Successfully generated {filename}")

if __name__ == "__main__":
    create_recovery_waterfall_model()
