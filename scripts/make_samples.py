"""Generate the sample workbooks shipped in public/samples."""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

OUT = Path(__file__).resolve().parent.parent / "public" / "samples"

MONEY = '"$"#,##0'
CENTS = '"$"#,##0.00'
PCT = "0.0%"
COUNT = "#,##0"
HEADER_FONT = Font(bold=True)
INPUT_FILL = PatternFill("solid", fgColor="FFF4D6")


def header(ws, *titles):
    ws.append(list(titles))
    for cell in ws[1]:
        cell.font = HEADER_FONT


def inputs(ws, rows):
    for label, value, fmt in rows:
        ws.append([label, value])
        cell = ws.cell(row=ws.max_row, column=2)
        cell.number_format = fmt
        cell.fill = INPUT_FILL
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 14


def runway():
    wb = Workbook()
    a = wb.active
    a.title = "Assumptions"
    header(a, "Assumption", "Value")
    inputs(a, [
        ("Starting cash", 1_500_000, MONEY),
        ("Customers today", 500, COUNT),
        ("Monthly price per customer", 149, MONEY),
        ("Monthly marketing spend", 20_000, MONEY),
        ("Customer acquisition cost", 450, MONEY),
        ("Monthly churn", 0.04, PCT),
        ("Headcount", 8, COUNT),
        ("Monthly salary per person", 9_000, MONEY),
        ("Office rent per month", 7_000, MONEY),
        ("Software and tools per month", 3_000, MONEY),
        ("Payment processing fee", 0.029, PCT),
    ])

    f = wb.create_sheet("Forecast")
    header(f, "Month", "New customers", "Customers", "Revenue", "Payroll",
           "Other costs", "Net cash flow", "Cash balance", "Solvent", "Runway months")
    for month in range(1, 61):
        r = month + 1
        p = r - 1
        if month == 1:
            customers = "=Assumptions!B3*(1-Assumptions!$B$7)+B2"
            payroll = "=Assumptions!B8*Assumptions!B9*(1+15%)"
            cash = "=Assumptions!B2+G2"
            solvent = "=IF(H2>0,1,0)"
            runway_months = "=IF(I2=1,1,IF(Assumptions!B2>0,Assumptions!B2/(Assumptions!B2-H2),0))"
        else:
            customers = f"=C{p}*(1-Assumptions!$B$7)+B{r}"
            payroll = f"=E{p}*(1+3%)"
            cash = f"=H{p}+G{r}"
            solvent = f"=IF(AND(I{p}=1,H{r}>0),1,0)"
            runway_months = f"=IF(I{r}=1,1,IF(I{p}=1,H{p}/(H{p}-H{r}),0))"
        f.append([
            month,
            "=Assumptions!$B$5/Assumptions!$B$6",
            customers,
            f"=C{r}*Assumptions!$B$4*(1-Assumptions!$B$12)",
            payroll,
            "=Assumptions!$B$10+Assumptions!$B$11+Assumptions!$B$5",
            f"=D{r}-E{r}-F{r}",
            cash,
            solvent,
            runway_months,
        ])
        for col, fmt in zip("BCDEFGHJ", [COUNT, COUNT, MONEY, MONEY, MONEY, MONEY, MONEY, "0.00"]):
            f[f"{col}{r}"].number_format = fmt
    for col in "BCDEFGHIJ":
        f.column_dimensions[col].width = 14

    s = wb.create_sheet("Summary")
    header(s, "Result", "Value")
    s.append(["Runway (months)", "=SUM(Forecast!J2:J61)"])
    s.append(["Cash after 12 months", "=Forecast!H13"])
    s.append(["Customers after 24 months", "=Forecast!C25"])
    s.append(["Monthly burn today", "=-Forecast!G2"])
    for r, fmt in zip(range(2, 6), ["0.0", MONEY, COUNT, MONEY]):
        s[f"B{r}"].number_format = fmt
    s.column_dimensions["A"].width = 30
    s.column_dimensions["B"].width = 14
    wb.save(OUT / "startup-runway.xlsx")


def mortgage():
    wb = Workbook()
    ws = wb.active
    ws.title = "Loan"
    header(ws, "Item", "Value")
    inputs(ws, [
        ("Home price", 450_000, MONEY),
        ("Down payment", 0.20, PCT),
        ("Annual interest rate", 0.065, "0.00%"),
        ("Loan term (years)", 30, "0"),
        ("Property tax rate per year", 0.011, "0.00%"),
        ("Home insurance per year", 1_800, MONEY),
        ("HOA dues per month", 250, MONEY),
    ])
    ws.append([])
    rows = [
        ("Loan amount", "=B2*(1-B3)", MONEY),
        ("Principal and interest per month", "=PMT(B4/12,B5*12,-B10)", CENTS),
        ("Property tax per month", "=B2*B6/12", CENTS),
        ("Insurance per month", "=B7/12", CENTS),
        ("Mortgage insurance per month", "=IF(B3<20%,B10*0.5%/12,0)", CENTS),
        ("Total monthly payment", "=B11+B12+B13+B14+B8", CENTS),
        (None, None, None),
        ("Total interest over the loan", "=B11*B5*12-B10", MONEY),
    ]
    for label, formula, fmt in rows:
        ws.append([label, formula])
        if fmt:
            ws.cell(row=ws.max_row, column=2).number_format = fmt
    ws["A15"].font = HEADER_FONT
    wb.save(OUT / "mortgage.xlsx")


def dcf():
    wb = Workbook()
    i = wb.active
    i.title = "Inputs"
    header(i, "Input", "Value")
    inputs(i, [
        ("Revenue last year", 2_000_000, MONEY),
        ("Revenue growth per year", 0.12, PCT),
        ("EBITDA margin", 0.22, PCT),
        ("Tax rate", 0.25, PCT),
        ("Capex as share of revenue", 0.05, PCT),
        ("Discount rate (WACC)", 0.10, PCT),
        ("Terminal growth rate", 0.025, PCT),
    ])

    d = wb.create_sheet("DCF")
    header(d, "", "Year 0", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5")
    years = "CDEFG"
    lines = [
        ("Revenue", lambda c, p: f"={p}2*(1+Inputs!$B$3)"),
        ("EBITDA", lambda c, p: f"={c}2*Inputs!$B$4"),
        ("Taxes", lambda c, p: f"={c}3*Inputs!$B$5"),
        ("Capex", lambda c, p: f"={c}2*Inputs!$B$6"),
        ("Working capital investment", lambda c, p: f"=15%*({c}2-{p}2)"),
        ("Free cash flow", lambda c, p: f"={c}3-{c}4-{c}5-{c}6"),
        ("Discount factor", lambda c, p: "=1/(1+Inputs!$B$7)" if c == "C" else f"={p}8/(1+Inputs!$B$7)"),
        ("Present value of cash flow", lambda c, p: f"={c}7*{c}8"),
    ]
    for label, formula in lines:
        row = [label, "=Inputs!B2" if label == "Revenue" else None]
        row += [formula(c, chr(ord(c) - 1)) for c in years]
        d.append(row)
    d.append([])
    d.append(["Terminal value", None, None, None, None, None, "=G7*(1+Inputs!B8)/(Inputs!B7-Inputs!B8)"])
    d.append(["Present value of terminal value", None, None, None, None, None, "=G11*G8"])
    d.append([])
    d.append(["Enterprise value", "=SUM(C9:G9)+G12"])
    d["A14"].font = HEADER_FONT
    for row in d.iter_rows(min_row=2, max_row=14, min_col=2, max_col=7):
        for cell in row:
            cell.number_format = "0.000" if cell.row == 8 else MONEY
    d.column_dimensions["A"].width = 32
    for col in "BCDEFG":
        d.column_dimensions[col].width = 13
    wb.save(OUT / "dcf-valuation.xlsx")


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    runway()
    mortgage()
    dcf()
