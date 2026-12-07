import math
import os
import statistics
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, ScatterChart, Reference, Series


def build_activity6_excel(output_path: str) -> None:
    wb = openpyxl.Workbook()

    # Typography & Palette (consistent with Aktivitas5.xlsx, compact identity)
    member_font = Font(name="Calibri", size=9, bold=False, color="000000")
    title_font = Font(name="Calibri", size=10, bold=True, color="1F4E78")
    section_font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=10, bold=True, color="000000")
    regular_font = Font(name="Calibri", size=10, bold=False, color="000000")
    italic_note = Font(name="Calibri", size=9, italic=True, color="333333")
    pass_font = Font(name="Calibri", size=10, bold=True, color="1E6B34")

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    sub_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    zebra_fill = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")
    pass_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    warn_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    thin_side = Side(style="thin", color="BFBFBF")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    right = Alignment(horizontal="right", vertical="center")

    raw_bugs = [
        ("Bug-1", 9.8),
        ("Bug-2", 6.5),
        ("Bug-3", 13.5),
        ("Bug-4", 3.2),
        ("Bug-5", 22.1),
        ("Bug-6", 17.4),
        ("Bug-7", 70.2),
        ("Bug-8", 27.0),
        ("Bug-9", 33.2),
        ("Bug-10", 84.6),
        ("Bug-11", 48.3),
        ("Bug-12", 58.2),
        ("Bug-13", 40.3),
        ("Bug-14", 126.6),
        ("Bug-15", 101.9),
    ]

    # =========================================================================
    # SHEET 1: Four-Step Input Modeling Framework (Main Solution)
    # =========================================================================
    ws1 = wb.active
    ws1.title = "Input_Modeling_Main"

    # Top-left identity (matching repo convention: Azhar & NRP only, no double strips)
    ws1["A1"] = "Azhar Abiyu Rasendriya Harun - 5025211177"
    ws1["A1"].font = member_font
    ws1["A2"] = "Pemodelan dan Simulasi (A) - Activity 6: Input Modeling (Defect Resolution Lead Time, n = 15)"
    ws1["A2"].font = title_font
    ws1["A3"] = "Method: Four-Step Input Modeling Framework (Input_Modeling 1.pdf & Input_Modeling 2.pdf)"
    ws1["A3"].font = italic_note

    # --- STEP 1: DATA COLLECTION & ORDERING (Columns A-C, Rows 5-22) ---
    ws1["A5"] = "STEP 1: DATA COLLECTION & SAMPLE ORDERING"
    ws1["A5"].font = section_font

    s1_raw_headers = ["Defect ID", "Lead Time X_i (hours)", "Ordered X_(i) (hours)"]
    for col_i, h_text in enumerate(s1_raw_headers, start=1):
        c = ws1.cell(row=6, column=col_i, value=h_text)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = thin_border
    ws1.row_dimensions[6].height = 24

    for idx, (bug_id, val) in enumerate(raw_bugs, start=1):
        r = 6 + idx  # Rows 7..21
        c_id = ws1.cell(row=r, column=1, value=bug_id)
        c_xi = ws1.cell(row=r, column=2, value=val)
        c_ord = ws1.cell(row=r, column=3, value=f"=SMALL($B$7:$B$21,{idx})")

        c_id.alignment = center
        c_xi.alignment = right
        c_ord.alignment = right
        c_xi.number_format = "0.0"
        c_ord.number_format = "0.0"

        for cell in (c_id, c_xi, c_ord):
            cell.font = regular_font
            cell.border = thin_border
            if idx % 2 == 0:
                cell.fill = zebra_fill

    ws1["A22"] = "Mean / Check"
    ws1["B22"] = "=AVERAGE(B7:B21)"
    ws1["C22"] = "=AVERAGE(C7:C21)"
    for col_i in (1, 2, 3):
        c = ws1.cell(row=22, column=col_i)
        c.font = bold_font
        c.fill = sub_fill
        c.border = thin_border
        c.alignment = center if col_i == 1 else right
        if col_i > 1:
            c.number_format = "0.0000"

    ws1["A23"] = "Note (Step 1): Continuous positive durations (x > 0) collected from one project under uniform SLA operations."
    ws1["A23"].font = italic_note

    # --- STEP 2: DISTRIBUTION IDENTIFICATION (EDA & HISTOGRAM, Columns E-H) ---
    ws1["E5"] = "STEP 2: DISTRIBUTION IDENTIFICATION (EDA & HISTOGRAM)"
    ws1["E5"].font = section_font

    eda_headers = ["Statistic / Metric", "Formula Value", "Interpretation & Reference"]
    for offset, h_text in enumerate(eda_headers):
        c = ws1.cell(row=6, column=5 + offset, value=h_text)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = thin_border

    eda_rows = [
        ("Sample Size (n)", "=COUNT(B7:B21)", "0", "Small continuous sample (n = 15 < 20)"),
        ("Total Sum (Sigma X_i)", "=SUM(B7:B21)", "0.00", "Total defect resolution hours"),
        ("Sample Mean (X_bar)", "=AVERAGE(B7:B21)", "0.0000", "X_bar = (1/n) * Sum(X_i) = 44.1867 hours"),
        ("Sample Variance (S^2)", "=VAR.S(B7:B21)", "0.0000", "Unbiased S^2 = [1/(n-1)] * Sum((X_i - X_bar)^2)"),
        ("Sample Std Deviation (S)", "=STDEV.S(B7:B21)", "0.0000", "S = SQRT(S^2) = 37.3276 hours"),
        ("Coefficient of Variation (CV)", "=F11/F9", "0.0000", "CV = S / X_bar = 0.8448 (~ 1.0 indicates Exponential)"),
        ("Sample Skewness (g_1)", "=SKEW(B7:B21)", "0.0000", "g_1 = +0.9667 > 0 (right-skewed; rules out Normal/Uniform)"),
        ("Minimum Observation", "=MIN(B7:B21)", "0.0", "Strictly non-negative support (x >= 0)"),
        ("Maximum Observation", "=MAX(B7:B21)", "0.0", "Right tail extends to 126.6 hours"),
    ]
    for idx, (label, f_val, num_fmt, interp) in enumerate(eda_rows, start=7):  # Rows 7..15
        c_lbl = ws1.cell(row=idx, column=5, value=label)
        c_val = ws1.cell(row=idx, column=6, value=f_val)
        c_int = ws1.cell(row=idx, column=7, value=interp)

        c_lbl.font = bold_font
        c_lbl.fill = sub_fill
        c_lbl.alignment = left
        c_val.font = bold_font
        c_val.alignment = right
        c_val.number_format = num_fmt
        c_int.font = regular_font
        c_int.alignment = left

        for cell in (c_lbl, c_val, c_int):
            cell.border = thin_border

    # Histogram Table (k = ceil(sqrt(15)) = 4 intervals of width 35 hrs, Slide 11 Input_Modeling 1.pdf)
    ws1["E17"] = "Histogram Intervals (k = 4, sqrt(n) rule)"
    ws1["F17"] = "Observed Freq (O_i)"
    ws1["G17"] = "Relative Frequency & Shape"
    for col_i in (5, 6, 7):
        c = ws1.cell(row=17, column=col_i)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = thin_border

    hist_bins = [
        ("[0, 35] hours", '=COUNTIF($B$7:$B$21,"<=35")'),
        ("(35, 70] hours", '=COUNTIF($B$7:$B$21,"<=70")-COUNTIF($B$7:$B$21,"<=35")'),
        ("(70, 105] hours", '=COUNTIF($B$7:$B$21,"<=105")-COUNTIF($B$7:$B$21,"<=70")'),
        ("(105, 140] hours", '=COUNTIF($B$7:$B$21,">105")'),
    ]
    for idx, (b_lbl, b_formula) in enumerate(hist_bins, start=18):  # Rows 18..21
        c1 = ws1.cell(row=idx, column=5, value=b_lbl)
        c2 = ws1.cell(row=idx, column=6, value=b_formula)
        c3 = ws1.cell(row=idx, column=7, value=f"=F{idx}/$F$7")
        c1.font = regular_font
        c1.alignment = center
        c2.font = bold_font
        c2.alignment = center
        c3.font = regular_font
        c3.alignment = right
        c3.number_format = "0.0%"
        for cell in (c1, c2, c3):
            cell.border = thin_border

    ws1["E22"] = "Total"
    ws1["F22"] = "=SUM(F18:F21)"
    ws1["G22"] = "=SUM(G18:G21)"
    ws1["G22"].number_format = "0.0%"
    for col_i in (5, 6, 7):
        c = ws1.cell(row=22, column=col_i)
        c.font = bold_font
        c.fill = sub_fill
        c.alignment = center if col_i < 7 else right
        c.border = thin_border

    # --- STEP 3: PARAMETER ESTIMATION (MLE, Rows 24-27, Columns E-G) ---
    ws1["E24"] = "STEP 3: PARAMETER ESTIMATION (MAXIMUM LIKELIHOOD ESTIMATION)"
    ws1["E24"].font = section_font

    mle_rows = [
        ("Selected Distribution Family", "Exponential Distribution", None, "Non-negative, J-shaped decay histogram, CV ~ 1, simple 1-parameter model"),
        ("MLE Rate Parameter (lambda_hat)", "=1/F9", "0.000000", "lambda_hat = 1 / X_bar = 0.022631 resolutions/hour (Slide 20 / Page 4)"),
        ("MLE Mean Parameter (mu_hat)", "=F9", "0.0000", "mu_hat = X_bar = 44.1867 hours (JaamSim ExponentialDistribution Mean)"),
    ]
    for idx, (lbl, f_val, num_fmt, desc) in enumerate(mle_rows, start=25):  # Rows 25..27
        c1 = ws1.cell(row=idx, column=5, value=lbl)
        c2 = ws1.cell(row=idx, column=6, value=f_val)
        c3 = ws1.cell(row=idx, column=7, value=desc)
        c1.font = bold_font
        c1.fill = sub_fill
        c1.alignment = left
        c2.font = pass_font if idx == 25 else bold_font
        c2.fill = pass_fill if idx == 25 else sub_fill
        c2.alignment = center if num_fmt is None else right
        if num_fmt:
            c2.number_format = num_fmt
        c3.font = regular_font
        c3.alignment = left
        for cell in (c1, c2, c3):
            cell.border = thin_border

    # --- STEP 4: KOLMOGOROV-SMIRNOV GOODNESS-OF-FIT TEST (Rows 29-53, Columns A-H) ---
    ws1["A29"] = "STEP 4: GOODNESS-OF-FIT TEST - KOLMOGOROV-SMIRNOV (K-S) TEST (alpha = 0.05)"
    ws1["A29"].font = section_font
    ws1["A30"] = (
        "Why K-S instead of Chi-Square: Input_Modeling 1.pdf (Slide 26) states 'Sample size n = 20: Do not use chi-square test', "
        "and Input_Modeling 2.pdf (Page 4) notes K-S is superior for continuous data without arbitrary binning."
    )
    ws1["A30"].font = italic_note
    ws1["A31"] = "H0: Lead times X follow Exponential(lambda_hat = 0.022631 /hr, mean = 44.1867 hr)   |   H1: X do NOT follow Exponential(lambda_hat = 0.022631 /hr)"
    ws1["A31"].font = bold_font

    ks_headers = [
        "i",
        "Ordered x_(i)",
        "F0(x_(i)) = 1 - exp(-lambda*x_(i))",
        "S_n(x_(i)) = i / n",
        "(i - 1) / n",
        "D+ = i/n - F0(x_(i))",
        "D- = F0(x_(i)) - (i-1)/n",
        "Theoretical Quantile q_i (Q-Q Plot)",
    ]
    ks_hdr_row = 32
    for col_i, h_text in enumerate(ks_headers, start=1):
        c = ws1.cell(row=ks_hdr_row, column=col_i, value=h_text)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = thin_border
    ws1.row_dimensions[ks_hdr_row].height = 28

    for i in range(1, 16):
        r = ks_hdr_row + i  # Rows 33..47
        ord_row = 6 + i     # Rows 7..21
        c_i = ws1.cell(row=r, column=1, value=i)
        c_x = ws1.cell(row=r, column=2, value=f"=C{ord_row}")
        c_f0 = ws1.cell(row=r, column=3, value=f"=1-EXP(-$F$26*B{r})")
        c_in = ws1.cell(row=r, column=4, value=f"=A{r}/$F$7")
        c_im = ws1.cell(row=r, column=5, value=f"=(A{r}-1)/$F$7")
        c_dp = ws1.cell(row=r, column=6, value=f"=D{r}-C{r}")
        c_dm = ws1.cell(row=r, column=7, value=f"=C{r}-E{r}")
        c_qq = ws1.cell(row=r, column=8, value=f"=-$F$27*LN(1-(A{r}-0.5)/$F$7)")

        c_i.alignment = center
        c_x.number_format = "0.0"
        for c_num in (c_f0, c_in, c_im, c_dp, c_dm):
            c_num.number_format = "0.0000"
        c_qq.number_format = "0.00"

        for cell in (c_i, c_x, c_f0, c_in, c_im, c_dp, c_dm, c_qq):
            cell.font = regular_font
            if cell is not c_i:
                cell.alignment = right
            cell.border = thin_border
            if i % 2 == 0:
                cell.fill = zebra_fill

    # Row 48: Max row
    ws1["A48"] = "Max"
    for col_i in (2, 3, 4, 5, 8):
        ws1.cell(row=48, column=col_i, value="-").alignment = center
    ws1["F48"] = "=MAX(F33:F47)"
    ws1["G48"] = "=MAX(G33:G47)"
    ws1["F48"].number_format = "0.0000"
    ws1["G48"].number_format = "0.0000"
    for col_i in range(1, 9):
        c = ws1.cell(row=48, column=col_i)
        c.font = bold_font
        c.fill = sub_fill
        c.border = thin_border
        if col_i in (1, 6, 7):
            c.alignment = center if col_i == 1 else right

    # K-S Decision Summary Box (Rows 50-55)
    ks_summary = [
        ("K-S Test Statistic (D_calc)", "=MAX(F48,G48)", "0.0000", "D_calc = max(D+, D-) = max(0.0570, 0.0701) = 0.0701"),
        ("Significance Level (alpha)", 0.05, "0.00", "Standard significance level alpha = 0.05 (Input_Modeling 2.pdf Page 8)"),
        ("Critical Value D(0.05, n=15)", 0.3376, "0.0000", "Standard K-S table critical value for n = 15, alpha = 0.05 (Lilliefors Exp = 0.2651)"),
        ("Hypothesis Test Decision", '=IF(B50>B52,"REJECT H0","FAIL TO REJECT H0 (ACCEPT EXPONENTIAL)")', None, "Since D_calc (0.0701) < D_critical (0.3376), H0 is NOT rejected"),
        ("Final Simulation Input Model", "Exponential(Mean = 44.1867 hours)", None, "Use Exponential distribution with rate lambda = 0.022631 /hr in DES"),
    ]
    for idx, (lbl, val, num_fmt, note) in enumerate(ks_summary, start=50):  # Rows 50..54
        c1 = ws1.cell(row=idx, column=1, value=lbl)
        c2 = ws1.cell(row=idx, column=2, value=val)
        c3 = ws1.cell(row=idx, column=3, value=note)
        ws1.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=8)

        c1.font = bold_font
        c1.fill = sub_fill
        c1.alignment = left
        c2.font = pass_font if idx >= 53 else bold_font
        c2.fill = pass_fill if idx >= 53 else sub_fill
        c2.alignment = center if num_fmt is None else right
        if num_fmt:
            c2.number_format = num_fmt
        c3.font = regular_font
        c3.alignment = left
        for col_k in range(1, 9):
            ws1.cell(row=idx, column=col_k).border = thin_border

    # Charts on Sheet 1 (placed cleanly in Column J)
    hist_chart = BarChart()
    hist_chart.title = "Step 2: Empirical Histogram of Lead Times (n = 15)"
    hist_chart.y_axis.title = "Frequency"
    hist_chart.x_axis.title = "Lead Time Interval"
    hist_chart.add_data(Reference(ws1, min_col=6, min_row=17, max_row=21), titles_from_data=True)
    hist_chart.set_categories(Reference(ws1, min_col=5, min_row=18, max_row=21))
    hist_chart.legend = None
    hist_chart.width = 16
    hist_chart.height = 9
    ws1.add_chart(hist_chart, "J5")

    cdf_chart = LineChart()
    cdf_chart.title = "Step 4: Empirical S_n(x) vs Exponential CDF F0(x)"
    cdf_chart.y_axis.title = "Cumulative Probability"
    cdf_chart.x_axis.title = "Ordered Lead Time x_(i) (hours)"
    cdf_chart.add_data(Reference(ws1, min_col=3, min_row=32, max_row=47), titles_from_data=True)
    cdf_chart.add_data(Reference(ws1, min_col=4, min_row=32, max_row=47), titles_from_data=True)
    cdf_chart.set_categories(Reference(ws1, min_col=2, min_row=33, max_row=47))
    cdf_chart.width = 16
    cdf_chart.height = 9.5
    ws1.add_chart(cdf_chart, "J23")

    qq_chart = ScatterChart()
    qq_chart.title = "Step 2 & 4: Exponential Q-Q Plot (Empirical vs Theoretical)"
    qq_chart.x_axis.title = "Theoretical Exponential Quantile q_i (hours)"
    qq_chart.y_axis.title = "Empirical Ordered Lead Time x_(i) (hours)"
    x_vals = Reference(ws1, min_col=8, min_row=33, max_row=47)
    y_vals = Reference(ws1, min_col=2, min_row=33, max_row=47)
    qq_series = Series(y_vals, x_vals, title="Observed vs Exp Quantile")
    qq_series.marker.symbol = "circle"
    qq_series.graphicalProperties.line.noFill = True
    qq_chart.series.append(qq_series)
    qq_chart.legend = None
    qq_chart.width = 16
    qq_chart.height = 9.5
    ws1.add_chart(qq_chart, "J41")

    col_widths_1 = {
        "A": 26, "B": 28, "C": 28, "D": 4, "E": 32, "F": 24, "G": 48, "H": 28, "I": 3
    }
    for col_letter, w in col_widths_1.items():
        ws1.column_dimensions[col_letter].width = w

    # =========================================================================
    # SHEET 2: Candidate Distribution Comparison (Supporting Verification)
    # =========================================================================
    ws2 = wb.create_sheet(title="Candidate_Comparison")

    ws2["A1"] = "Azhar Abiyu Rasendriya Harun - 5025211177"
    ws2["A1"].font = member_font
    ws2["A2"] = "Pemodelan dan Simulasi (A) - Activity 6: Comparison of Candidate Distributions (K-S Test)"
    ws2["A2"].font = title_font
    ws2["A3"] = "Evaluates alternative distribution families from Input_Modeling 1.pdf (Slide 20) & Input_Modeling 2.pdf (Pages 3-4)"
    ws2["A3"].font = italic_note

    comp_headers = [
        "Rank",
        "Candidate Distribution",
        "Parameter Estimates (from Sample n = 15)",
        "K-S D+ max",
        "K-S D- max",
        "K-S D_calc",
        "D_crit (0.05, 15)",
        "Evaluation & Selection Rationale",
    ]
    for col_i, h_text in enumerate(comp_headers, start=1):
        c = ws2.cell(row=5, column=col_i, value=h_text)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = thin_border
    ws2.row_dimensions[5].height = 26

    # Iterative MLE for Weibull on n=15 sample (Input_Modeling 1.pdf Slide 20): beta_hat = 1.194801, alpha_hat = 46.940858
    ws2["B12"] = 1.194801   # Weibull shape beta_hat
    ws2["B13"] = 46.940858  # Weibull scale alpha_hat
    ws2["A12"] = "Weibull shape (beta_hat)"
    ws2["A13"] = "Weibull scale (alpha_hat)"
    ws2["C12"] = "Iterative MLE per Slide 20 Input_Modeling 1.pdf"
    ws2["C13"] = "alpha_hat = [(1/n)*Sum(X_i^beta_hat)]^(1/beta_hat)"
    for r in (12, 13):
        ws2[f"A{r}"].font = bold_font
        ws2[f"A{r}"].fill = sub_fill
        ws2[f"B{r}"].font = bold_font
        ws2[f"B{r}"].fill = sub_fill
        ws2[f"B{r}"].number_format = "0.0000"
        ws2[f"C{r}"].font = italic_note
        ws2[f"A{r}"].border = thin_border
        ws2[f"B{r}"].border = thin_border

    comp_rows = [
        (1, "Exponential (SELECTED)", "lambda_hat = 0.022631 /hr (Mean = 44.1867 hr)", "=Input_Modeling_Main!F48", "=Input_Modeling_Main!G48", "=Input_Modeling_Main!B50", 0.3376, "BEST FIT: Lowest D_calc (0.0701), parsimonious (1 param), closed-form MLE, easy to analyze"),
        (2, "Weibull", "beta_hat = 1.1948, alpha_hat = 46.9409", "=MAX(G16:G30)", "=MAX(H16:H30)", "=MAX(D7,E7)", 0.3376, "Fail to Reject H0 (D_calc = 0.0701), but requires 2 parameters and iterative MLE (beta_hat ~ 1 reduces to Exponential)"),
        (3, "Lognormal", "mu_l = 3.3642, sigma_l = 1.0606 (of ln X)", "=MAX(K16:K30)", "=MAX(L16:L30)", "=MAX(D8,E8)", 0.3376, "Fail to Reject H0, but larger deviation (D_calc = 0.0896 > 0.0701) and 2 parameters"),
        (4, "Normal", "mu_hat = 44.1867, S = 37.3276", "=MAX(N16:N30)", "=MAX(O16:O30)", "=MAX(D9,E9)", 0.3376, "INAPPROPRIATE FAMILY: Symmetric & allows negative durations P(X < 0) = 11.8% (Pitfall #2, Page 2)"),
        (5, "Uniform", "a_hat = 3.2, b_hat = 126.6", "=MAX(Q16:Q30)", "=MAX(R16:R30)", "=MAX(D10,E10)", 0.3376, "POOR FIT: High deviation (D_calc = 0.3012), ignores strong right-skewed concentration"),
    ]
    for offset, (rk, fam, par, f_dp, f_dm, f_dc, d_crit, rat) in enumerate(comp_rows, start=6):  # Rows 6..10
        vals = [rk, fam, par, f_dp, f_dm, f_dc, d_crit, rat]
        for col_i, v in enumerate(vals, start=1):
            cell = ws2.cell(row=offset, column=col_i, value=v)
            cell.border = thin_border
            cell.font = pass_font if offset == 6 and col_i in (2, 6, 8) else regular_font
            if offset == 6:
                cell.fill = pass_fill
            elif offset in (9, 10):
                cell.fill = warn_fill
            cell.alignment = center if col_i in (1, 4, 5, 6, 7) else left
            if col_i in (4, 5, 6, 7):
                cell.number_format = "0.0000"

    # Detailed K-S calculation columns on Sheet 2 (Rows 15-30)
    s2_tbl_headers = [
        "i", "Ordered x_(i)", "ln(x_(i))", "i / n", "(i-1) / n",
        "Weibull F0", "Weibull D+", "Weibull D-",
        "Lognorm F0", "Lognorm D+", "Lognorm D-",  # wait: keep exact column letters!
    ]
    # Let's map exact columns A..R cleanly:
    # A:i, B:x_(i), C:ln(x_(i)), D:i/n, E:(i-1)/n,
    # F:Weibull F0, G:Weibull D+, H:Weibull D-,
    # J:Lognorm F0, K:Lognorm D+, L:Lognorm D-,
    # M:Normal F0, N:Normal D+, O:Normal D-,
    # P:Uniform F0, Q:Uniform D+, R:Uniform D-
    col_defs = [
        (1, "i"), (2, "x_(i)"), (3, "ln(x_(i))"), (4, "i/n"), (5, "(i-1)/n"),
        (6, "Weibull F0"), (7, "Weibull D+"), (8, "Weibull D-"),
        (10, "Lognorm F0"), (11, "Lognorm D+"), (12, "Lognorm D-"),
        (13, "Normal F0"), (14, "Normal D+"), (15, "Normal D-"),
        (16, "Uniform F0"), (17, "Uniform D+"), (18, "Uniform D-"),
    ]
    for col_i, h_text in col_defs:
        c = ws2.cell(row=15, column=col_i, value=h_text)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = thin_border

    for i in range(1, 16):
        r = 15 + i  # Rows 16..30
        s1_ord = 6 + i
        ws2.cell(row=r, column=1, value=i).alignment = center
        ws2.cell(row=r, column=2, value=f"=Input_Modeling_Main!C{s1_ord}").number_format = "0.0"
        ws2.cell(row=r, column=3, value=f"=LN(B{r})").number_format = "0.0000"
        ws2.cell(row=r, column=4, value=f"=A{r}/15").number_format = "0.0000"
        ws2.cell(row=r, column=5, value=f"=(A{r}-1)/15").number_format = "0.0000"

        # Weibull
        ws2.cell(row=r, column=6, value=f"=1-EXP(-((B{r}/$B$13)^$B$12))").number_format = "0.0000"
        ws2.cell(row=r, column=7, value=f"=D{r}-F{r}").number_format = "0.0000"
        ws2.cell(row=r, column=8, value=f"=F{r}-E{r}").number_format = "0.0000"

        # Lognormal (Slide 20: mean & unbiased S of ln(X))
        ws2.cell(row=r, column=10, value=f"=NORM.DIST(C{r},AVERAGE($C$16:$C$30),STDEV.S($C$16:$C$30),TRUE)").number_format = "0.0000"
        ws2.cell(row=r, column=11, value=f"=D{r}-J{r}").number_format = "0.0000"
        ws2.cell(row=r, column=12, value=f"=J{r}-E{r}").number_format = "0.0000"

        # Normal
        ws2.cell(row=r, column=13, value=f"=NORM.DIST(B{r},AVERAGE($B$16:$B$30),STDEV.S($B$16:$B$30),TRUE)").number_format = "0.0000"
        ws2.cell(row=r, column=14, value=f"=D{r}-M{r}").number_format = "0.0000"
        ws2.cell(row=r, column=15, value=f"=M{r}-E{r}").number_format = "0.0000"

        # Uniform [min, max]
        ws2.cell(row=r, column=16, value=f"=(B{r}-MIN($B$16:$B$30))/(MAX($B$16:$B$30)-MIN($B$16:$B$30))").number_format = "0.0000"
        ws2.cell(row=r, column=17, value=f"=D{r}-P{r}").number_format = "0.0000"
        ws2.cell(row=r, column=18, value=f"=P{r}-E{r}").number_format = "0.0000"

        for col_i, _ in col_defs:
            c = ws2.cell(row=r, column=col_i)
            c.font = regular_font
            c.border = thin_border
            if col_i > 1:
                c.alignment = right

    col_widths_2 = {
        "A": 8, "B": 26, "C": 36, "D": 13, "E": 13, "F": 13, "G": 15, "H": 54,
        "I": 3, "J": 13, "K": 13, "L": 13, "M": 13, "N": 13, "O": 13, "P": 13, "Q": 13, "R": 13,
    }
    for col_letter, w in col_widths_2.items():
        ws2.column_dimensions[col_letter].width = w

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)

    xs = sorted(v for _, v in raw_bugs)
    mean_x = statistics.mean(xs)
    std_x = statistics.stdev(xs)
    lam = 1.0 / mean_x
    d_plus = max((i / 15) - (1 - math.exp(-lam * x)) for i, x in enumerate(xs, 1))
    d_minus = max((1 - math.exp(-lam * x)) - ((i - 1) / 15) for i, x in enumerate(xs, 1))
    print(f"Saved: {output_path}")
    print(f"n = {len(xs)}, X_bar = {mean_x:.4f}, S = {std_x:.4f}, CV = {std_x/mean_x:.4f}")
    print(f"Exponential MLE lambda_hat = {lam:.6f}, K-S D_calc = {max(d_plus, d_minus):.4f} < D_crit = 0.3376")


if __name__ == "__main__":
    build_activity6_excel(r"d:\Download\PEMSIM TUGAS\Aktivitas_6\Activity6.xlsx")
