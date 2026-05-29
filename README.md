[README.md](https://github.com/user-attachments/files/28410125/README.md)
# Corporate Credit Risk Dashboard

An interactive Excel credit-analysis tool that evaluates a portfolio of corporate
borrowers using financial-statement analysis. It computes the standard credit
ratios, runs an interest-coverage covenant test, and applies a weighted scorecard
to assign each borrower a credit score and rating — then rolls everything up into
a portfolio dashboard.

> Synthetic data: 16 fictional borrowers spanning the full credit-quality
> spectrum (investment grade through distressed).

## What it does

**Ratio analysis** (live formulas): EBITDA margin, Debt/EBITDA (leverage),
EBITDA/Interest (coverage), current ratio (liquidity), and Debt/Equity (solvency).

**Weighted scorecard:** each ratio is converted to a 1–5 sub-score against defined
thresholds, weighted (coverage 25%, leverage 25%, profitability 20%, liquidity 15%,
solvency 15%), and scaled to a 0–100 credit score that maps to a rating band:

| Score | Rating |
|-------|--------|
| ≥ 80 | Investment Grade (Strong) |
| 65–79 | Investment Grade |
| 50–64 | Speculative (Watch) |
| < 50 | High Risk |

**Covenant test:** flags any borrower whose interest-coverage ratio falls below
the 3.0x threshold as a **BREACH** (conditional-formatted red).

## Fully dynamic

Every ratio, sub-score, composite score, rating, and covenant result is a **live
Excel formula** referencing input cells. The scorecard weights and the covenant
threshold sit in a dedicated **Scorecard Inputs** tab (blue = editable inputs).
Change any borrower financial or any weight and the entire model — including the
dashboard KPIs and the rating pie chart — recalculates.

## Workbook tabs

- **Dashboard** — KPI cards (total debt, avg score, breaches, high-risk count) and a rating-distribution pie chart
- **Credit Analysis** — borrower-level financials, ratios, scores, ratings, covenant results, with conditional formatting and a collapsible sub-score audit group
- **Scorecard Inputs** — editable weights and covenant threshold

## Result on the sample portfolio
16 borrowers · $4.5B total debt · average score 64 · **5 covenant breaches** and
**5 high-risk borrowers** correctly concentrated in the distressed cohort.

## Build
```bash
python3 build_credit_dashboard.py     # regenerates the workbook
```

## Stack
Python (openpyxl) · Excel (nested-IF scorecard, SUMPRODUCT-style weighting,
COUNTIF/AVERAGE roll-ups, conditional formatting, charts)

## Concepts demonstrated
Financial statement analysis · credit ratio analysis · leverage & coverage ·
covenant testing · weighted credit scoring · portfolio risk reporting.
