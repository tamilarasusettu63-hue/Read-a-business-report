# Read a Business Report: Five KPIs from Infosys's FY26 Results

## What I did
My first version analysed a practice sales dataset. This version uses a real
public company report, as the task asks. I chose **Infosys Limited's results
for the year ended 31 March 2026 (FY26)**, published on 23 April 2026. I read
the company's own press release (IFRS, in Indian rupees), typed the line items
I needed into a spreadsheet, and calculated five KPIs with formulas. For each
one I wrote down the formula, a worked example with the real numbers, and what
the result tells us.

Source: Infosys Limited press release, IFRS - INR, 23 April 2026
(pages 1, 2, 7 and 8):
https://www.infosys.com/investors/reports-filings/quarterly-results/2025-2026/q4/documents/ifrs-inr-press-release.pdf

I chose a results release rather than the full annual report because it has a
complete income statement and balance sheet for two years in a few pages, so I
could check every number. All money is in Rs crore (1 crore = 10 million).

## The five KPIs
| # | KPI | Formula | FY26 | FY25 |
|---|---|---|---|---|
| 1 | Revenue growth (reported, INR) | Revenues FY26 / Revenues FY25 - 1 = 178,650 / 162,990 - 1 | **9.6%** | n/a |
| 2 | Operating margin | Operating profit / Revenues = 36,254 / 178,650 | **20.3%** | 21.1% |
| 3 | EPS growth (basic) | Basic EPS FY26 / Basic EPS FY25 - 1 = 71.58 / 64.50 - 1 | **11.0%** | n/a |
| 4 | Return on equity | Net profit attributable to shareholders / Equity attributable to shareholders (year-end) = 29,440 / 92,852 | **31.7%** | 27.9% |
| 5 | Current ratio | Total current assets / Total current liabilities = 103,489 / 52,322 | **1.98x** | 2.27x |

FY25 growth rates are n/a because they would need FY24 figures, which this
release does not contain.

## How I checked my work
- **The statements add up.** 22 checks (11 for each year) confirm that every
  total equals the sum of its parts and that assets equal liabilities plus
  equity. All pass, so I know I typed the numbers correctly.
- **My KPIs match the company's own.** The company prints revenue growth
  (9.6%), operating margin (20.3% and 21.1%) and EPS growth (11.0%). My
  formulas give the same figures. Return on equity and the current ratio are
  not printed in the release, so those two are marked "derived by me".

## What the KPIs say
- **Growth:** revenue grew 9.6% in rupees, but only 3.1% in constant currency,
  so exchange rates explain a large part of the headline growth.
- **Profitability:** operating margin fell from 21.1% to 20.3%. About 0.7
  points of that is a one-off Rs 1,289 crore labour-code provision. Excluding
  it, the company's adjusted margin is 21.0%, so the core margin was roughly
  steady.
- **Per share:** EPS grew 11.0%, faster than net profit (10.2%). That fits
  with fewer shares after a buyback the company mentions. The company says EPS
  growth excluding one-off items is 12.1%.
- **Returns:** ROE of 31.7% is high, but equity also shrank because the company
  returned more than Rs 37,500 crore to shareholders, which is more than its
  Rs 29,440 crore profit. A smaller equity base raises ROE.
- **Liquidity:** the current ratio fell from 2.27x to 1.98x because current
  liabilities grew 22% (mostly unearned revenue and other current liabilities)
  while current assets grew 7%. At almost 2x it is still comfortable.

## Files
- `report_kpis.xlsx` - sheets: **KPIs** (the five KPIs with formulas and checks), **Report Data** (every figure with its page in the report), **Checks** (22 statement checks), **Method** (definition, worked example, watch-outs and a Power BI DAX measure for each KPI), **Reading Notes** (how I read the report)
- `build_workbook.py` - script that builds the workbook
- `charts/revenue_to_profit.png` - where each Rs 100 of revenue went
- `screenshots/` - pictures of the sheets

## Limits
- This is a learning exercise, not investment advice. Two years of figures
  show direction, not a long trend, and one company needs comparing with peers.
- The press release has a condensed balance sheet, not the full annual report.
- The DAX measures in the Method sheet are written for a table with one row per
  fiscal year. I could not run Power BI in my environment, so they are not tested.

## What I learned
- A real report has more than one version of the same number. Reported,
  adjusted and constant-currency figures can all be correct, so I must say which
  one each KPI uses. Revenue growth is 9.6% or 3.1% depending on the question.
- Footnotes change the story. The one-off labour-code provision explains most
  of the margin fall, and one-off tax items change EPS growth from 11.0% to 12.1%.
- Check that the statements add up before calculating anything. If a total does
  not equal its parts, either I made a typing mistake or I misunderstood the layout.
- Matching the company's own printed ratios is a good test. Where they were
  not printed, I labelled my numbers as derived so nobody mistakes them for official ones.
- A good ratio can have a less good cause. ROE rose partly because equity
  fell after large payouts, so I need to look at the numbers behind a ratio.
- Writing the formula next to each result, with real numbers in a worked
  example, makes a KPI something another person can check.
