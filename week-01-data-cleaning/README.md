# Week 1 — Find and Clean the Data

**Dataset:** [https://www.kaggle.com/datasets/shivamb/netflix-shows](https://www.kaggle.com/datasets/shivamb/netflix-shows)<br>
**Unauthenticated mirror used:** [https://raw.githubusercontent.com/prasertcbs/basic-dataset/384e197da3c6a623cfee28836872ead4273169ae/netflix_titles.csv](https://raw.githubusercontent.com/prasertcbs/basic-dataset/384e197da3c6a623cfee28836872ead4273169ae/netflix_titles.csv)<br>
**Repository:** [https://github.com/Saurabhkr8038/netflix-data-cleaning-portfolio](https://github.com/Saurabhkr8038/netflix-data-cleaning-portfolio)

## Overview

This project starts with the real Netflix Movies and TV Shows CSV.
The source file is kept unchanged for reproducibility.
Python computes every row, column, null, and duplicate metric from the CSV.
The cleaning pipeline standardizes fields and derives analysis-ready columns.
Deliverables include CSV, styled Excel, documentation, previews, and a Word report.
The script can be rerun from the repository root with the command below.

**Verified raw shape:** 6,234 rows × 12 columns.<br>
**Cleaned shape:** 6,234 rows × 18 columns.

## Cleaning steps

- Normalize headers to snake_case and trim/collapse whitespace in text cells.
- Remove 0 exact duplicate row(s); review and retain
  119 rows with repeated titles and
  0 rows with repeated `show_id` values.
- Standardize recognized `type` and rating labels; move
  0 duration-shaped rating value(s) only when duration is empty.
- Fill blank categorical values with `Unknown`; parse `date_added` to `YYYY-MM-DD` and
  retain unparseable/missing values as null.
- Cast `release_year` to nullable integer and split duration into value and unit.
- Add `year_added`, `month_added`, `primary_country`, and `primary_genre`.

## Research questions

1. How does the number of titles added change by year, and which years show the largest additions?
2. How do Movie and TV Show counts compare across release years?
3. Which primary genres appear most often, and how do they vary by type?
4. Which primary countries contribute the most titles?
5. How do duration values and units differ between Movies and TV Shows?

## Run

From the repository root:

```bash
python week-01-data-cleaning/src/clean_netflix.py
```
