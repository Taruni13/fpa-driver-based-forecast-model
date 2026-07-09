# Driver-Based Revenue Forecast & Variance Model

**Part 1 of a 3-project FP&A portfolio series**, built to demonstrate full-cycle FP&A skills: budgeting, driver-based forecasting, variance analysis, and financial modeling — for a fictional multinational SaaS company, Northstar Cloud Solutions.

## Problem

FP&A teams need a single model that turns operating drivers (customer growth, churn, pricing) into a revenue and margin budget, then compares that budget to actuals each month and flags what needs management attention — across multiple international regions and currencies.

## What's in the model

Northstar Cloud Solutions operates in three regions — Americas (USD), EMEA (EUR), APAC (SGD) — each with its own customer base, churn rate, ARPU, FX rate, and opex trajectory.

- **Assumptions** — all hardcoded drivers (blue cells): starting customers, monthly new logos, churn %, ARPU and its monthly growth, FX rates, and opex growth, by region.
- **Budget Model** — fully formula-driven: ending customers → local revenue → USD revenue → opex → gross margin, for each region and consolidated, for all 12 months of FY2026.
- **Actuals** — FY2026 reported results by region (independent of the budget formulas, as real actuals would be).
- **Variance Analysis** — budget vs. actual variance in $ and %, with an automatic `REVIEW` flag on any month where variance exceeds 5%, plus an FY revenue-variance-by-region summary.
- **Dashboard** — KPI summary cards and two charts (Total Revenue: Budget vs. Actual, and FY Variance % by Region) that update automatically from the model.

## Key result

FY2026 actual revenue came in at **$6.20M vs. a $6.20M budget (+0.1% FY variance)**, with regional performance diverging: EMEA finished essentially on budget while APAC ran ~0.2% over — the kind of region-level variance a Financial Analyst would flag and explain in a monthly close deck.

## Tools

Excel (built programmatically with Python/openpyxl, using live formulas throughout — no hardcoded calculated values) — chosen because Excel-based modeling is still the default deliverable format in most FP&A teams.

## How to use it

Open `Northstar_FPA_Driver_Model.xlsx`. Change any blue assumption cell (e.g., churn rate, ARPU growth) and every downstream sheet — Budget Model, Variance Analysis, Dashboard — recalculates automatically.

## Color-coding convention

Blue = hardcoded input · Black = same-sheet formula · Green = cross-sheet link · Bold + shaded = totals.
