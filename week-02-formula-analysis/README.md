# Week 2 — Analyse with Formulas

**Repository:** [https://github.com/Saurabhkr8038/netflix-data-cleaning-portfolio](https://github.com/Saurabhkr8038/netflix-data-cleaning-portfolio)

## Overview

This project reuses `week-01-data-cleaning/data/cleaned/netflix_titles_cleaned.csv` and the Week 1 research questions. It creates a formula-driven Excel workbook, a per-cell formula audit with dynamically evaluated values, two visual previews, and a Word report. The workbook copies the source CSV data into `Cleaned_Data` and does not download or modify it.

## Formulas used

The KPI table uses `COUNTA`, `COUNTIF`, `SUM`, `SUMIF`, `AVERAGE`, `MAX`, `MIN`, `VLOOKUP`, and `IF`. Both pivot-style sheets use live `COUNTIFS`, `SUMIFS`, and `SUM` formulas with ranges and category rows derived from the source data.

## Week 1 questions answered

1. **How does the number of titles added change by year, and which years show the largest additions?** The peak known year is **2019** with **2,349** titles.
2. **Which primary genres appear most often, and how do they vary by type?** The leading overall genre is **Dramas** with **1,077** titles.

See `docs/formula_and_pivot_summary.md` for exact answers and the full formula audit.

## Run

From the repository root:

```bash
python week-02-formula-analysis/src/analyze_formulas.py
```
