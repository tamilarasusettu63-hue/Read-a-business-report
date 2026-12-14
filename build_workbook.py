"""Builds report_kpis.xlsx: five KPIs from Infosys Limited's FY26 results (year ended 31 March 2026).
Source: Infosys Limited press release, IFRS - INR, 23 April 2026 (pages 1, 2, 7 and 8).
https://www.infosys.com/investors/reports-filings/quarterly-results/2025-2026/q4/documents/ifrs-inr-press-release.pdf
All money is in Rs crore (1 crore = 10 million) unless stated."""
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties

FONT = "Arial"
BLUE = Font(name=FONT, color="0000FF"); BASE = Font(name=FONT); BOLD = Font(name=FONT, bold=True)
GREEN_X = Font(name=FONT, color="008000")
HEAD_FILL = PatternFill("solid", fgColor="1E3A8A"); HEAD_FONT = Font(name=FONT, bold=True, color="FFFFFF")
SEC_FILL = PatternFill("solid", fgColor="DBEAFE"); KPI_FILL = PatternFill("solid", fgColor="EFF6FF")
thin = Side(style="thin", color="CBD5E1"); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
CR = "#,##0"; PCT = "0.0%"; RATIO = '0.00"x"'
SRC_P7 = "Press release p.7"
URL = "https://www.infosys.com/investors/reports-filings/quarterly-results/2025-2026/q4/documents/ifrs-inr-press-release.pdf"

# key, label, FY26, FY25, unit, statement/source
IS = [("rev", "Revenues", 178650, 162990), ("cos", "Cost of sales", 124735, 113347), ("gp", "Gross profit", 53915, 49643),
      ("sm", "Selling and marketing expenses", 9077, 7588), ("adm", "Administrative expenses", 8584, 7631),
      ("opex", "Total operating expenses", 17661, 15219), ("op", "Operating profit", 36254, 34424),
      ("oth", "Other income, net of finance cost", 3741, 3184), ("pbt", "Profit before income taxes", 39995, 37608),
      ("tax", "Income tax expense", 10521, 10858), ("np", "Net profit (before non-controlling interests)", 29474, 26750),
      ("npa", "Net profit (after non-controlling interests)", 29440, 26713)]
EPS = [("eps_b", "Basic EPS", 71.58, 64.50), ("eps_d", "Diluted EPS", 71.46, 64.34)]
BS = [("cash", "Cash and cash equivalents", 22201, 24455), ("cinv", "Current investments", 12950, 12482),
      ("rec", "Trade receivables", 35234, 31158), ("unb", "Unbilled revenue (current)", 15483, 12851),
      ("oca", "Other current assets", 17621, 16153), ("tca", "Total current assets", 103489, 97099),
      ("tnca", "Total non-current assets", 52478, 51804), ("ta", "Total assets", 155967, 148903),
      ("tp", "Trade payables", 4744, 4164), ("ue", "Unearned revenue", 11838, 8492),
      ("ebo", "Employee benefit obligations", 3524, 2908), ("ocl", "Other current liabilities and provisions", 32216, 27286),
      ("tcl", "Total current liabilities", 52322, 42850), ("tncl", "Total non-current liabilities", 10348, 9850),
      ("tl", "Total liabilities", 62670, 52700), ("eqa", "Equity attributable to equity holders of the company", 92852, 95818),
      ("nci", "Non-controlling interests", 445, 385), ("te", "Total equity", 93297, 96203)]

wb = Workbook()
k = wb.active; k.title = "KPIs"
rd = wb.create_sheet("Report Data"); ck = wb.create_sheet("Checks"); me = wb.create_sheet("Method"); rn = wb.create_sheet("Reading Notes")

def header(ws, row, col, labels):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=t)
        c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# ---------------- Report Data ----------------
rd["A1"] = "Infosys Limited: figures taken from the FY26 results press release"; rd["A1"].font = Font(name=FONT, bold=True, size=16, color="1E3A8A")
rd["A2"] = f"FY26 = year ended 31 March 2026. FY25 = year ended 31 March 2025. Rs crore unless stated. Source: {URL}"
rd["A2"].font = Font(name=FONT, italic=True, size=9, color="64748B")
header(rd, 4, 1, ["Line item", "FY26", "FY25", "Unit", "Statement", "Where in the report"])
R = {}; row = 5
def section(title):
    global row
    c = rd.cell(row=row, column=1, value=title); c.font = BOLD
    for j in range(1, 7): rd.cell(row=row, column=j).fill = SEC_FILL
    row += 1
def put(key, label, a, b, unit, stmt, src, fmt):
    global row
    R[key] = row
    rd.cell(row=row, column=1, value=label).font = BASE
    for col, v in ((2, a), (3, b)):
        c = rd.cell(row=row, column=col, value=v); c.font = BLUE; c.number_format = fmt
    rd.cell(row=row, column=4, value=unit).font = BASE; rd.cell(row=row, column=5, value=stmt).font = BASE; rd.cell(row=row, column=6, value=src).font = BASE
    for j in range(1, 7): rd.cell(row=row, column=j).border = BOX
    row += 1
section("Income statement (year ended 31 March)")
for key, lab, a, b in IS: put(key, lab, a, b, "Rs crore", "Income statement", SRC_P7, CR)
for key, lab, a, b in EPS: put(key, lab + " (Rs per share)", a, b, "Rs / share", "Income statement", SRC_P7, "0.00")
section("Balance sheet (as at 31 March)")
for key, lab, a, b in BS: put(key, lab, a, b, "Rs crore", "Balance sheet", SRC_P7, CR)
section("Figures the company reports itself (used only to cross-check my calculations)")
put("rep_rev_g", "Reported revenue growth, FY26 (reported currency)", 0.096, None, "%", "Company-reported", "Press release p.1", PCT)
put("rep_opm", "Reported IFRS operating margin", 0.203, 0.211, "%", "Company-reported", "Press release p.1 and p.8", PCT)
put("rep_eps_g", "Reported increase in EPS, FY26 (rupee terms)", 0.110, None, "%", "Company-reported", "Press release p.1", PCT)
put("adj_op", "Adjusted operating profit (excludes the labour-code provision)", 37543, 34424, "Rs crore", "Company-reported", "Press release p.8", CR)
put("rep_adj_opm", "Adjusted operating margin", 0.210, 0.211, "%", "Company-reported", "Press release p.8", PCT)
put("lc", "Labour-code provision excluded from adjusted figures", 1289, None, "Rs crore", "Company-reported", "Press release p.8, note 1", CR)
put("cc", "Revenue growth in constant currency, FY26", 0.031, None, "%", "Company-reported", "Press release p.1", PCT)
put("eps_adj", "EPS increase excluding one-off items (tax orders and labour codes), FY26", 0.121, None, "%", "Company-reported", "Press release p.8, note 2", PCT)
put("ret", "Returned to shareholders in FY26 (final dividend + interim dividend + buyback), at least", 37500, None, "Rs crore", "Company-reported", "Press release p.2 (CFO comment)", CR)
rd.freeze_panes = "B5"
for col, w in zip("ABCDEF", [74, 13, 13, 11, 18, 32]): rd.column_dimensions[col].width = w
def X(key, col): return f"'Report Data'!${col}${R[key]}"

# ---------------- Checks ----------------
ck["A1"] = "Checks: do the statements add up?"; ck["A1"].font = Font(name=FONT, bold=True, size=16, color="1E3A8A")
ck["A2"] = "A report's totals must equal the sum of their parts. If a number was mistyped from the report, one of these would fail."; ck["A2"].font = Font(name=FONT, italic=True, color="64748B")
header(ck, 4, 1, ["Check", "FY26 calculated", "FY26 reported", "FY26", "FY25 calculated", "FY25 reported", "FY25"])
checks = [
 ("Gross profit = Revenues - Cost of sales", "{rev}-{cos}", "gp"),
 ("Total operating expenses = Selling and marketing + Administrative", "{sm}+{adm}", "opex"),
 ("Operating profit = Gross profit - Total operating expenses", "{gp}-{opex}", "op"),
 ("Profit before tax = Operating profit + Other income", "{op}+{oth}", "pbt"),
 ("Net profit = Profit before tax - Income tax", "{pbt}-{tax}", "np"),
 ("Total current assets = sum of the five current asset lines", "{cash}+{cinv}+{rec}+{unb}+{oca}", "tca"),
 ("Total assets = Current assets + Non-current assets", "{tca}+{tnca}", "ta"),
 ("Total current liabilities = sum of the four lines", "{tp}+{ue}+{ebo}+{ocl}", "tcl"),
 ("Total liabilities = Current + Non-current liabilities", "{tcl}+{tncl}", "tl"),
 ("Total equity = Equity attributable + Non-controlling interests", "{eqa}+{nci}", "te"),
 ("The balance sheet balances: Total assets = Total liabilities + Total equity", "{tl}+{te}", "ta"),
]
for i, (label, expr, rep) in enumerate(checks):
    r = 5 + i; ck[f"A{r}"] = label; ck[f"A{r}"].font = BASE
    for (c1, c2, c3, sc) in (("B", "C", "D", "B"), ("E", "F", "G", "C")):
        cell = lambda key: f"'Report Data'!{sc}{R[key]}"            # e.g. 'Report Data'!B5
        f = "=" + expr.format(**{key: cell(key) for key in R})
        ck[f"{c1}{r}"] = f; ck[f"{c2}{r}"] = f"={cell(rep)}"; ck[f"{c3}{r}"] = f'=IF({c1}{r}={c2}{r},"PASS","FAIL")'
        ck[f"{c1}{r}"].number_format = ck[f"{c2}{r}"].number_format = CR
        ck[f"{c1}{r}"].font = ck[f"{c2}{r}"].font = GREEN_X
        ck[f"{c3}{r}"].font = BOLD; ck[f"{c3}{r}"].alignment = Alignment(horizontal="center")
    for c in "ABCDEFG": ck[f"{c}{r}"].border = BOX
LASTC = 4 + len(checks)
ck[f"A{LASTC+2}"] = "Checks passed"; ck[f"A{LASTC+2}"].font = BOLD
ck[f"B{LASTC+2}"] = f'=COUNTIF(D5:D{LASTC},"PASS")+COUNTIF(G5:G{LASTC},"PASS")'; ck[f"C{LASTC+2}"] = f"=COUNTA(D5:D{LASTC})+COUNTA(G5:G{LASTC})"
ck[f"B{LASTC+2}"].font = ck[f"C{LASTC+2}"].font = BOLD
ck[f"A{LASTC+3}"] = "(left = passed, right = total)"; ck[f"A{LASTC+3}"].font = Font(name=FONT, italic=True, size=9, color="64748B")
ck.conditional_formatting.add(f"D5:G{LASTC}", FormulaRule(formula=['D5="PASS"'], fill=PatternFill("solid", bgColor="BBF7D0"), font=Font(bold=True, color="166534")))
ck.conditional_formatting.add(f"D5:G{LASTC}", FormulaRule(formula=['D5="FAIL"'], fill=PatternFill("solid", bgColor="FECACA"), font=Font(bold=True, color="991B1B")))
for col, w in zip("ABCDEFG", [72, 15, 15, 9, 15, 15, 9]): ck.column_dimensions[col].width = w

# ---------------- KPIs ----------------
k["A1"] = "Five KPIs from Infosys's FY26 results"; k["A1"].font = Font(name=FONT, bold=True, size=18, color="1E3A8A")
k["A2"] = "Source: Infosys Limited press release (IFRS, INR), 23 April 2026. FY26 = year ended 31 March 2026. A learning exercise, not investment advice."
k["A2"].font = Font(name=FONT, italic=True, size=10, color="64748B")
header(k, 4, 1, ["#", "KPI", "Formula in words", "Excel formula (on Report Data)", "FY26", "FY25", "Change", "Company reports", "Check", "What it tells us"])
k.row_dimensions[4].height = 32
def f(key, col): return X(key, col)
rows = [
 ("Revenue growth (reported, INR)", "This year's revenue divided by last year's, minus 1",
  "Revenues FY26 / Revenues FY25 - 1", f"={f('rev','B')}/{f('rev','C')}-1", "n/a", PCT, None,
  f"={f('rep_rev_g','B')}", f'=IF(ROUND(E5,3)=ROUND(H5,3),"PASS","FAIL")',
  "Sales grew 9.6% in rupees. The company says growth was only 3.1% in constant currency, so a large part of this comes from exchange rates."),
 ("Operating margin", "Operating profit divided by revenue",
  "Operating profit / Revenues", f"={f('op','B')}/{f('rev','B')}", f"={f('op','C')}/{f('rev','C')}", PCT, "pp",
  f"={f('rep_opm','B')}", f'=IF(AND(ROUND(E6,3)=ROUND({f("rep_opm","B")},3),ROUND(F6,3)=ROUND({f("rep_opm","C")},3)),"PASS","FAIL")',
  "About 20 paise of every rupee of sales is operating profit. It fell 0.8 points, but about 0.7 points is a one-off labour-code provision; the company's adjusted margin is 21.0%."),
 ("EPS growth (basic)", "This year's basic earnings per share divided by last year's, minus 1",
  "Basic EPS FY26 / Basic EPS FY25 - 1", f"={f('eps_b','B')}/{f('eps_b','C')}-1", "n/a", PCT, None,
  f"={f('rep_eps_g','B')}", f'=IF(ROUND(E7,3)=ROUND(H7,3),"PASS","FAIL")',
  "Profit per share grew 11.0%. This is faster than total net profit (10.2%), which fits with fewer shares after the buyback the company mentions."),
 ("Return on equity (year-end equity)", "Net profit attributable to shareholders divided by shareholders' equity",
  "Net profit after NCI / Equity attributable to holders", f"={f('npa','B')}/{f('eqa','B')}", f"={f('npa','C')}/{f('eqa','C')}", PCT, "pp",
  "Not reported", "Derived by me",
  "Each rupee of shareholders' equity earned about 32 paise. It is high partly because equity shrank, as the company paid out more than it earned."),
 ("Current ratio", "Current assets divided by current liabilities",
  "Total current assets / Total current liabilities", f"={f('tca','B')}/{f('tcl','B')}", f"={f('tca','C')}/{f('tcl','C')}", RATIO, "x",
  "Not reported", "Derived by me",
  "Short-term assets cover short-term bills almost 2 times. That is comfortable, though lower than last year because current liabilities grew 22% against 7% for current assets."),
]
for i, (name, words, ftxt, f26, f25, fmt, chg, rep, chk, tells) in enumerate(rows):
    r = 5 + i
    k[f"A{r}"] = i + 1; k[f"B{r}"] = name; k[f"C{r}"] = words
    k[f"D{r}"] = ftxt
    k[f"E{r}"] = f26; k[f"F{r}"] = f25
    k[f"E{r}"].number_format = fmt
    if f25 != "n/a": k[f"F{r}"].number_format = fmt
    if chg == "pp": k[f"G{r}"] = f"=(E{r}-F{r})*100"; k[f"G{r}"].number_format = '+0.0" pp";-0.0" pp"'
    elif chg == "x": k[f"G{r}"] = f"=E{r}-F{r}"; k[f"G{r}"].number_format = '+0.00"x";-0.00"x"'
    else: k[f"G{r}"] = "n/a"
    k[f"H{r}"] = rep
    if str(rep).startswith("="): k[f"H{r}"].number_format = PCT
    k[f"I{r}"] = chk; k[f"J{r}"] = tells
    for c in "ABCDEFGHIJ":
        cell = k[f"{c}{r}"]; cell.border = BOX; cell.font = BASE
        cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center" if c in "AEFGHI" else None)
    k[f"B{r}"].font = BOLD; k[f"E{r}"].font = Font(name=FONT, bold=True, size=12, color="1E3A8A")
    k[f"D{r}"].font = Font(name="Courier New", size=9)
    k[f"E{r}"].font = Font(name=FONT, bold=True, size=12, color="1E3A8A"); k[f"F{r}"].font = Font(name=FONT, size=11)
    k[f"E{r}"].font = Font(name=FONT, bold=True, size=12, color="1E3A8A")
    k[f"H{r}"].font = GREEN_X if str(rep).startswith("=") else BASE
k.conditional_formatting.add("I5:I9", FormulaRule(formula=['$I5="PASS"'], fill=PatternFill("solid", bgColor="BBF7D0"), font=Font(bold=True, color="166534")))
k.conditional_formatting.add("I5:I9", FormulaRule(formula=['$I5="FAIL"'], fill=PatternFill("solid", bgColor="FECACA"), font=Font(bold=True, color="991B1B")))
k["A10"] = "Check: 'PASS' means my own calculation matches the figure the company prints in the same report. 'Derived by me' means the report does not state that ratio, so I worked it out from the statements."
k["A10"].font = Font(name=FONT, italic=True, size=9, color="64748B")

k["A12"] = "Context from the same report (needed to read the KPIs fairly)"; k["A12"].font = Font(name=FONT, bold=True, size=12, color="1E3A8A")
for col, text in (("B", "Item"), ("E", "FY26"), ("F", "FY25"), ("G", "Why it matters")):
    c = k[f"{col}13"]; c.value = text; c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BOX
    c.alignment = Alignment(horizontal="center", vertical="center")
for col in "CDHIJ": k[f"{col}13"].fill = HEAD_FILL; k[f"{col}13"].border = BOX
k.merge_cells("B13:D13"); k.merge_cells("G13:J13")
ctx = [
 ("Revenue growth in constant currency (company)", f"={f('cc','B')}", None, PCT, "Removes exchange-rate effects. Compare with the 9.6% reported growth in KPI 1."),
 ("Adjusted operating margin (my calculation)", f"={f('adj_op','B')}/{f('rev','B')}", f"={f('adj_op','C')}/{f('rev','C')}", PCT, "Excludes the one-off labour-code provision. Matches the company's 21.0% and shows margin was roughly steady."),
 ("EPS growth excluding one-offs (company)", f"={f('eps_adj','B')}", None, PCT, "One-off tax and labour-code items affect the 11.0% in KPI 3. Always read the footnotes."),
 ("Net profit growth, after NCI (my calculation)", f"={f('npa','B')}/{f('npa','C')}-1", None, PCT, "Compare with EPS growth to see the effect of fewer shares."),
 ("Returned to shareholders in FY26, at least (Rs crore, company)", f"={f('ret','B')}", None, CR, "The company says it returned over Rs 37,500 crore through dividends and a buyback."),
 ("Net profit after NCI (Rs crore)", f"={f('npa','B')}", f"={f('npa','C')}", CR, "Payouts were more than FY26 profit, so equity fell. This lifts ROE (KPI 4)."),
]
for i, (lab, a_, b_, fmt, why) in enumerate(ctx):
    r = 14 + i
    k[f"B{r}"] = lab; k[f"E{r}"] = a_; k[f"E{r}"].number_format = fmt
    if b_: k[f"F{r}"] = b_; k[f"F{r}"].number_format = fmt
    k[f"G{r}"] = why
    k.merge_cells(f"B{r}:D{r}"); k.merge_cells(f"G{r}:J{r}")
    for c in "BCDEFGHIJ": k[f"{c}{r}"].border = BOX
    k[f"B{r}"].font = BASE; k[f"G{r}"].font = BASE
    k[f"E{r}"].font = GREEN_X; k[f"F{r}"].font = GREEN_X
    k[f"B{r}"].alignment = Alignment(wrap_text=True, vertical="top"); k[f"G{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    k[f"E{r}"].alignment = Alignment(horizontal="center", vertical="top"); k[f"F{r}"].alignment = Alignment(horizontal="center", vertical="top")
for col, w in zip("ABCDEFGHIJ", [4, 27, 34, 38, 12, 12, 11, 14, 14, 62]): k.column_dimensions[col].width = w
k.freeze_panes = "C5"
k.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
k.page_setup.orientation = "landscape"; k.page_setup.fitToWidth = 1; k.page_setup.fitToHeight = 1

# ---------------- Method ----------------
me["A1"] = "How each KPI is calculated"; me["A1"].font = Font(name=FONT, bold=True, size=18, color="1E3A8A")
me["A2"] = "Worked numbers are for FY26, in Rs crore. The DAX is the equivalent Power BI measure for a table 'Financials' with one row per fiscal year. I could not run Power BI in this environment, so the DAX is written but not tested."
me["A2"].font = Font(name=FONT, italic=True, size=10, color="64748B"); me["A2"].alignment = Alignment(wrap_text=True)
header(me, 4, 1, ["KPI", "Definition and formula", "Worked example (FY26)", "Why it matters", "Watch out for", "Power BI DAX measure"])
def n(x): return f"{x:,.0f}"
w = [
 ("1. Revenue growth", "Revenue growth = Revenue this year / Revenue last year - 1",
  f"{n(178650)} / {n(162990)} - 1 = 9.6%", "Shows whether the business is getting bigger.",
  "Reported growth includes currency effects. The company's constant-currency growth is 3.1%, so I read both numbers together.",
  "Revenue Growth % =\nVAR y = MAX(Financials[FiscalYear])\nVAR prev = CALCULATE(SUM(Financials[Revenue]), Financials[FiscalYear] = y - 1)\nRETURN DIVIDE(SUM(Financials[Revenue]) - prev, prev)"),
 ("2. Operating margin", "Operating margin = Operating profit / Revenue",
  f"{n(36254)} / {n(178650)} = 20.3%   (FY25: {n(34424)} / {n(162990)} = 21.1%)", "Shows how much profit the core business keeps from each rupee of sales, before interest income and tax.",
  "FY26 includes a one-off Rs 1,289 crore labour-code provision. Adjusted: (36,254 + 1,289) / 178,650 = 21.0%.",
  "Operating Margin % =\nDIVIDE(SUM(Financials[OperatingProfit]), SUM(Financials[Revenue]))"),
 ("3. EPS growth", "EPS growth = Basic EPS this year / Basic EPS last year - 1",
  "71.58 / 64.50 - 1 = 11.0%", "Shows profit growth for each share an investor owns.",
  "Includes one-off items. The company says growth excluding them is 12.1%. Fewer shares (buybacks) lift EPS even if profit is flat.",
  "EPS Growth % =\nVAR y = MAX(Financials[FiscalYear])\nVAR prev = CALCULATE(SUM(Financials[BasicEPS]), Financials[FiscalYear] = y - 1)\nRETURN DIVIDE(SUM(Financials[BasicEPS]) - prev, prev)"),
 ("4. Return on equity", "ROE = Net profit attributable to shareholders / Equity attributable to shareholders (year-end)",
  f"{n(29440)} / {n(92852)} = 31.7%   (FY25: {n(26713)} / {n(95818)} = 27.9%)", "Shows how well shareholders' money is turned into profit.",
  "Many analysts use average equity: 29,440 / ((92,852 + 95,818) / 2) = 31.2%. A high ROE can also mean equity is small because cash was paid out.",
  "ROE % =\nDIVIDE(SUM(Financials[NetProfitAttributable]), SUM(Financials[EquityAttributable]))\n-- use a single fiscal year in the slicer"),
 ("5. Current ratio", "Current ratio = Total current assets / Total current liabilities",
  f"{n(103489)} / {n(52322)} = 1.98x   (FY25: {n(97099)} / {n(42850)} = 2.27x)", "Shows whether short-term assets cover short-term obligations.",
  "A good level depends on the industry. The fall came from unearned revenue (+39%) and other current liabilities (+18%).",
  "Current Ratio =\nDIVIDE(SUM(Financials[CurrentAssets]), SUM(Financials[CurrentLiabilities]))\n-- use a single fiscal year in the slicer"),
]
for i, rowv in enumerate(w):
    r = 5 + i
    for j, v in enumerate(rowv):
        c = me.cell(row=r, column=j + 1, value=v); c.border = BOX; c.alignment = Alignment(wrap_text=True, vertical="top")
        c.font = BOLD if j == 0 else (Font(name="Courier New", size=9) if j == 5 else BASE)
    me.row_dimensions[r].height = 95
for col, wd in zip("ABCDEF", [22, 38, 40, 34, 46, 62]): me.column_dimensions[col].width = wd
me.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
me.page_setup.orientation = "landscape"; me.page_setup.fitToWidth = 1; me.page_setup.fitToHeight = 1

# ---------------- Reading Notes ----------------
rn["A1"] = "How I read the report"; rn["A1"].font = Font(name=FONT, bold=True, size=18, color="1E3A8A")
notes = [
 ("1. Know what you are holding", "This is a results press release, not the full annual report. It has headline figures (pages 1 to 2), a condensed balance sheet and income statement (page 7), and a reconciliation of reported to adjusted figures (page 8)."),
 ("2. Check period, currency and units", "FY26 means the year ended 31 March 2026. Money is in Rs crore (1 crore = 10 million). A separate release gives the same results in US dollars, so I made sure I used one currency throughout."),
 ("3. Make sure the statements add up", "Before calculating anything I checked that each total equals its parts and that assets equal liabilities plus equity (the Checks sheet). All 22 checks pass."),
 ("4. Separate reported, adjusted and constant-currency numbers", "The company shows three versions of some figures. Reported (IFRS) is the official one. Adjusted removes a one-off item. Constant currency removes exchange-rate effects. I state which one each KPI uses."),
 ("5. Read the footnotes", "Notes on page 8 explain a one-off labour-code provision of Rs 1,289 crore and tax orders that change EPS growth from 11.0% to 12.1%. The headline number alone would mislead."),
 ("6. Compare with the company's own numbers", "Where the company prints a ratio (revenue growth, operating margin, EPS growth), my calculation matches it to one decimal place. Where it does not (ROE, current ratio), I say the figure is derived by me."),
 ("7. Say what the data cannot tell you", "Two years of figures show direction, not a long trend. KPIs for one company need comparison with peers, and nothing here is investment advice."),
 ("Glossary", "IFRS: international accounting standards. EPS: earnings per share. NCI: non-controlling interests (minority owners of subsidiaries). FCF: free cash flow. Constant currency: growth measured at last year's exchange rates."),
]
for i, (a, b) in enumerate(notes):
    r = 3 + i; rn[f"A{r}"] = a; rn[f"B{r}"] = b
    rn[f"A{r}"].font = BOLD; rn[f"B{r}"].font = BASE
    rn[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top"); rn[f"B{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    rn.row_dimensions[r].height = 50
rn.column_dimensions["A"].width = 36; rn.column_dimensions["B"].width = 120
for ws, orient in ((rd, "portrait"), (ck, "landscape"), (rn, "landscape")):
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.orientation = orient; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
wb.save("report_kpis.xlsx"); print("saved")
