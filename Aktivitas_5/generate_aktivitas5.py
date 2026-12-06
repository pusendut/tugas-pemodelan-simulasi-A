import math
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, Reference


def build_aktivitas5_excel(output_path: str) -> None:
    wb = openpyxl.Workbook()

    # Styling palette
    title_font = Font(name="Calibri", size=10, bold=True, color="1F4E78")
    member_font = Font(name="Calibri", size=9, bold=False, color="000000")
    section_font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=11, bold=True)
    regular_font = Font(name="Calibri", size=11)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    sub_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    zebra_fill = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")

    thin_side = Side(style="thin", color="BFBFBF")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")
    right = Alignment(horizontal="right", vertical="center")

    # =========================================================================
    # SHEET 1: LCM Random Number Generator (Ref: RNG1.pdf Page 9 & Page 12)
    # =========================================================================
    ws1 = wb.active
    ws1.title = "Sheet1_LCM"

    # Group Identity starting strictly at cell A1
    ws1["A1"] = "1. Azhar Abiyu Rasendriya Harun (NRP: 5025211177) - HADIR"
    ws1["A2"] = "2. Anggota Kelompok 2 (NRP: 50252XXXXX) - HADIR"
    ws1["A3"] = "3. Anggota Kelompok 3 (NRP: 50252XXXXX) - HADIR"
    for r in (1, 2, 3):
        ws1[f"A{r}"].font = member_font
    ws1["A4"] = "Pemodelan dan Simulasi (A) - Aktivitas 5 (Sheet 1: LCM Random Number Generator)"
    ws1["A4"].font = title_font

    # LCM Parameters (Full-period Mixed LCG: m = 2^16 = 65536, a = 1 + 4k = 25173, c = 13849 odd)
    x0, a, c, m = 12345, 25173, 13849, 65536

    ws1["A6"] = "Parameter Linear Congruential Method (RNG1.pdf Hal. 9 & 12)"
    ws1["A6"].font = section_font

    lcm_params = [
        ("Seed (X0)", x0, "Nilai awal deret bilangan bulat (X0)"),
        ("Multiplier (a)", a, "Pengali (a = 1 + 4k untuk periode penuh)"),
        ("Increment (c)", c, "Penambah (c > 0, relatif prima terhadap m)"),
        ("Modulus (m)", m, "Modulus (m = 2^16 = 65536, periode P = m)"),
    ]
    for idx, (label, val, desc) in enumerate(lcm_params, start=7):
        ws1[f"A{idx}"] = label
        ws1[f"A{idx}"].font = bold_font
        ws1[f"A{idx}"].fill = sub_fill
        ws1[f"A{idx}"].border = thin_border
        ws1[f"A{idx}"].alignment = left

        ws1[f"B{idx}"] = val
        ws1[f"B{idx}"].font = bold_font
        ws1[f"B{idx}"].fill = sub_fill
        ws1[f"B{idx}"].border = thin_border
        ws1[f"B{idx}"].alignment = center

        ws1[f"C{idx}"] = desc
        ws1[f"C{idx}"].font = regular_font
        ws1[f"C{idx}"].alignment = left

    # Table Headers on Row 12
    s1_headers = [
        "i",
        "X_{i-1}",
        "X_i = (a * X_{i-1} + c) mod m",
        "R_i = X_i / m",
    ]
    header_row_1 = 12
    for col_idx, h_text in enumerate(s1_headers, start=1):
        cell = ws1.cell(row=header_row_1, column=col_idx, value=h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = thin_border
    ws1.row_dimensions[header_row_1].height = 26

    # Generate 150 Random Numbers using Excel Formulas
    r_values = []
    curr_x = x0
    for i in range(1, 151):
        row = header_row_1 + i
        next_x = (a * curr_x + c) % m
        ri = next_x / m
        r_values.append(ri)
        curr_x = next_x

        c_idx = ws1.cell(row=row, column=1, value=i)
        c_prev = ws1.cell(row=row, column=2, value="=B7" if i == 1 else f"=C{row-1}")
        c_xi = ws1.cell(row=row, column=3, value=f"=MOD($B$8*B{row}+$B$9,$B$10)")
        c_ri = ws1.cell(row=row, column=4, value=f"=C{row}/$B$10")
        c_ri.number_format = "0.000000"

        for col_cell in (c_idx, c_prev, c_xi, c_ri):
            col_cell.font = regular_font
            col_cell.alignment = center
            col_cell.border = thin_border
            if i % 2 == 0:
                col_cell.fill = zebra_fill

    # Summary Statistics Panel on Sheet 1 (Ref: RNG1.pdf Page 4)
    ws1["F6"] = "Ringkasan Statistik 150 Bilangan Acak R_i (RNG1.pdf Hal. 4)"
    ws1["F6"].font = section_font
    stat_headers_1 = ["Metrik", "Nilai Sampel (n=150)", "Nilai Teoritis U(0,1)"]
    for idx, text in enumerate(stat_headers_1, start=6):
        c_hdr = ws1.cell(row=7, column=idx, value=text)
        c_hdr.font = header_font
        c_hdr.fill = header_fill
        c_hdr.alignment = center
        c_hdr.border = thin_border

    s1_stats = [
        ("Jumlah Sampel (n)", "=COUNT(D13:D162)", 150, "0"),
        ("Rata-rata / E(R)", "=AVERAGE(D13:D162)", "=1/2", "0.000000"),
        ("Variansi / V(R)", "=VAR.S(D13:D162)", "=1/12", "0.000000"),
        ("Nilai Minimum", "=MIN(D13:D162)", 0.0, "0.000000"),
        ("Nilai Maksimum", "=MAX(D13:D162)", 1.0, "0.000000"),
    ]
    for offset, (label, formula_val, theo_val, num_fmt) in enumerate(s1_stats, start=8):
        c1 = ws1.cell(row=offset, column=6, value=label)
        c2 = ws1.cell(row=offset, column=7, value=formula_val)
        c3 = ws1.cell(row=offset, column=8, value=theo_val)
        c1.font = bold_font
        c1.fill = sub_fill
        c1.alignment = left
        c2.font = regular_font
        c2.alignment = right
        c2.number_format = num_fmt
        c3.font = regular_font
        c3.alignment = right
        c3.number_format = num_fmt
        for cell in (c1, c2, c3):
            cell.border = thin_border

    # Line chart of 150 uniform random numbers R_i
    chart1 = LineChart()
    chart1.title = "Plot 150 Bilangan Acak Uniform R_i (Metode LCM)"
    chart1.style = 10
    chart1.y_axis.title = "R_i"
    chart1.x_axis.title = "Iterasi (i)"
    chart1.y_axis.scaling.min = 0.0
    chart1.y_axis.scaling.max = 1.0
    data_ref1 = Reference(ws1, min_col=4, min_row=12, max_row=162)
    cats_ref1 = Reference(ws1, min_col=1, min_row=13, max_row=162)
    chart1.add_data(data_ref1, titles_from_data=True)
    chart1.set_categories(cats_ref1)
    chart1.legend = None
    chart1.width = 18
    chart1.height = 10
    ws1.add_chart(chart1, "F15")

    ws1.column_dimensions["A"].width = 22
    ws1.column_dimensions["B"].width = 18
    ws1.column_dimensions["C"].width = 32
    ws1.column_dimensions["D"].width = 20
    ws1.column_dimensions["E"].width = 4
    ws1.column_dimensions["F"].width = 24
    ws1.column_dimensions["G"].width = 22
    ws1.column_dimensions["H"].width = 22

    # =========================================================================
    # SHEET 2: Inverse Transformation RVG (Ref: RVG1.pdf Pages 3-15)
    # Selected Variates:
    #   1. Exponential Distribution (Pages 7-9): X = -ln(1 - R) / lambda
    #   2. Weibull Distribution (Pages 10-13):   X = alpha * [-ln(1 - R)]^(1 / beta)
    # =========================================================================
    ws2 = wb.create_sheet(title="Sheet2_InverseTransform")

    # Group Identity starting strictly at cell A1
    ws2["A1"] = "1. Azhar Abiyu Rasendriya Harun (NRP: 5025211177) - HADIR"
    ws2["A2"] = "2. Anggota Kelompok 2 (NRP: 50252XXXXX) - HADIR"
    ws2["A3"] = "3. Anggota Kelompok 3 (NRP: 50252XXXXX) - HADIR"
    for r in (1, 2, 3):
        ws2[f"A{r}"].font = member_font
    ws2["A4"] = "Pemodelan dan Simulasi (A) - Aktivitas 5 (Sheet 2: Inverse Transformation RVG)"
    ws2["A4"].font = title_font

    # Parameters for Variate 1 (Exponential) & Variate 2 (Weibull)
    lam = 0.02       # Exponential rate parameter lambda -> Mean = 50
    alpha_w = 6.0    # Weibull scale parameter alpha (RVG1.pdf Hal. 11-12)
    beta_w = 1.5     # Weibull shape parameter beta  (RVG1.pdf Hal. 11-12)

    ws2["A6"] = "Variate 1: Distribusi Eksponensial (RVG1.pdf Hal. 7-9)"
    ws2["A6"].font = section_font
    ws2["A7"] = "Rate Parameter (lambda)"
    ws2["B7"] = lam
    ws2["C7"] = "Rumus Inverse Transform: X = -LN(1 - R_i) / lambda"

    ws2["A8"] = "Mean Teoritis (1 / lambda)"
    ws2["B8"] = "=1/B7"
    ws2["C8"] = "f(x) = lambda * e^(-lambda * x), F(x) = 1 - e^(-lambda * x)"

    ws2["A10"] = "Variate 2: Distribusi Weibull (RVG1.pdf Hal. 10-13)"
    ws2["A10"].font = section_font
    ws2["A11"] = "Parameter alpha (Scale)"
    ws2["B11"] = alpha_w
    ws2["C11"] = "Rumus Inverse Transform: X = alpha * (-LN(1 - R_i))^(1 / beta)"

    ws2["A12"] = "Parameter beta (Shape)"
    ws2["B12"] = beta_w
    ws2["C12"] = "Sesuai contoh RVG1.pdf Hal. 11-13: Weibull(beta=1.5, alpha=6)"

    for r in (7, 8, 11, 12):
        ws2[f"A{r}"].font = bold_font
        ws2[f"A{r}"].fill = sub_fill
        ws2[f"A{r}"].border = thin_border
        ws2[f"A{r}"].alignment = left

        ws2[f"B{r}"].font = bold_font
        ws2[f"B{r}"].fill = sub_fill
        ws2[f"B{r}"].border = thin_border
        ws2[f"B{r}"].alignment = center

        ws2[f"C{r}"].font = regular_font
        ws2[f"C{r}"].alignment = left

    # Table Headers on Row 14
    s2_headers = [
        "i",
        "R_i (dari Sheet 1)",
        "Variate 1: Eksponensial\nX_i = -LN(1 - R_i) / lambda",
        "Variate 2: Weibull\nX_i = alpha * [-LN(1 - R_i)]^(1/beta)",
    ]
    header_row_2 = 14
    for col_idx, h_text in enumerate(s2_headers, start=1):
        cell = ws2.cell(row=header_row_2, column=col_idx, value=h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = thin_border
    ws2.row_dimensions[header_row_2].height = 30

    # Generate 150 Random Variates using Excel Formulas
    for i in range(1, 151):
        row = header_row_2 + i
        s1_row = header_row_1 + i

        c_idx = ws2.cell(row=row, column=1, value=i)
        c_ri = ws2.cell(row=row, column=2, value=f"=Sheet1_LCM!D{s1_row}")
        c_exp = ws2.cell(row=row, column=3, value=f"=-LN(1-B{row})/$B$7")
        c_wei = ws2.cell(row=row, column=4, value=f"=$B$11*(-LN(1-B{row}))^(1/$B$12)")

        c_ri.number_format = "0.000000"
        c_exp.number_format = "0.0000"
        c_wei.number_format = "0.0000"

        for col_cell in (c_idx, c_ri, c_exp, c_wei):
            col_cell.font = regular_font
            col_cell.alignment = center
            col_cell.border = thin_border
            if i % 2 == 0:
                col_cell.fill = zebra_fill

    # Summary Statistics Panel on Sheet 2
    ws2["F6"] = "Ringkasan Statistik 150 Random Variates"
    ws2["F6"].font = section_font
    stat_headers_2 = ["Metrik", "Eksponensial (Sampel)", "Weibull (Sampel)"]
    for idx, text in enumerate(stat_headers_2, start=6):
        c_hdr = ws2.cell(row=7, column=idx, value=text)
        c_hdr.font = header_font
        c_hdr.fill = header_fill
        c_hdr.alignment = center
        c_hdr.border = thin_border

    s2_stats = [
        ("Jumlah Sampel (n)", "=COUNT(C15:C164)", "=COUNT(D15:D164)", "0"),
        ("Rata-rata Sampel", "=AVERAGE(C15:C164)", "=AVERAGE(D15:D164)", "0.0000"),
        ("Mean Teoritis", "=1/B7", "=B11*EXP(GAMMALN(1+1/B12))", "0.0000"),
        ("Simpangan Baku (StdDev)", "=STDEV.S(C15:C164)", "=STDEV.S(D15:D164)", "0.0000"),
        ("Nilai Minimum", "=MIN(C15:C164)", "=MIN(D15:D164)", "0.0000"),
        ("Nilai Maksimum", "=MAX(C15:C164)", "=MAX(D15:D164)", "0.0000"),
    ]
    for offset, (label, f_exp, f_wei, num_fmt) in enumerate(s2_stats, start=8):
        c1 = ws2.cell(row=offset, column=6, value=label)
        c2 = ws2.cell(row=offset, column=7, value=f_exp)
        c3 = ws2.cell(row=offset, column=8, value=f_wei)
        c1.font = bold_font
        c1.fill = sub_fill
        c1.alignment = left
        c2.font = regular_font
        c2.alignment = right
        c2.number_format = num_fmt
        c3.font = regular_font
        c3.alignment = right
        c3.number_format = num_fmt
        for cell in (c1, c2, c3):
            cell.border = thin_border

    # Add charts for Exponential and Weibull variates
    chart_exp = LineChart()
    chart_exp.title = "150 Sampel Random Variate Eksponensial (lambda = 0.02)"
    chart_exp.style = 12
    chart_exp.y_axis.title = "X_i (Eksponensial)"
    chart_exp.x_axis.title = "Iterasi (i)"
    chart_exp.add_data(Reference(ws2, min_col=3, min_row=14, max_row=164), titles_from_data=True)
    chart_exp.set_categories(Reference(ws2, min_col=1, min_row=15, max_row=164))
    chart_exp.legend = None
    chart_exp.width = 18
    chart_exp.height = 9.5
    ws2.add_chart(chart_exp, "F16")

    chart_wei = LineChart()
    chart_wei.title = "150 Sampel Random Variate Weibull (alpha = 6, beta = 1.5)"
    chart_wei.style = 13
    chart_wei.y_axis.title = "X_i (Weibull)"
    chart_wei.x_axis.title = "Iterasi (i)"
    chart_wei.add_data(Reference(ws2, min_col=4, min_row=14, max_row=164), titles_from_data=True)
    chart_wei.set_categories(Reference(ws2, min_col=1, min_row=15, max_row=164))
    chart_wei.legend = None
    chart_wei.width = 18
    chart_wei.height = 9.5
    ws2.add_chart(chart_wei, "F36")

    ws2.column_dimensions["A"].width = 25
    ws2.column_dimensions["B"].width = 20
    ws2.column_dimensions["C"].width = 34
    ws2.column_dimensions["D"].width = 38
    ws2.column_dimensions["E"].width = 4
    ws2.column_dimensions["F"].width = 24
    ws2.column_dimensions["G"].width = 24
    ws2.column_dimensions["H"].width = 24

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)

    # Print quick numerical verification in console
    exp_vals = [-math.log(1.0 - r) / lam for r in r_values]
    wei_vals = [alpha_w * ((-math.log(1.0 - r)) ** (1.0 / beta_w)) for r in r_values]
    print(f"Saved: {output_path}")
    print(f"Unique R_i count: {len(set(r_values))} / 150")
    print(f"R_i sample mean = {sum(r_values)/150:.6f} (theoretical 0.500000)")
    mean_r = sum(r_values) / 150
    var_r = sum((r - mean_r) ** 2 for r in r_values) / 149
    print(f"R_i sample var  = {var_r:.6f} (theoretical {1/12:.6f})")
    print(f"Exponential mean = {sum(exp_vals)/150:.4f} (theoretical {1/lam:.4f})")
    print(f"Weibull mean     = {sum(wei_vals)/150:.4f} (theoretical {alpha_w * math.gamma(1 + 1/beta_w):.4f})")


if __name__ == "__main__":
    build_aktivitas5_excel(r"d:\Download\PEMSIM TUGAS\Aktivitas_5\Aktivitas5.xlsx")
