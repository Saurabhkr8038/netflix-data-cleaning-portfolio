# Week 3 — Visualise the Data

**Repository:** [https://github.com/Saurabhkr8038/netflix-data-cleaning-portfolio](https://github.com/Saurabhkr8038/netflix-data-cleaning-portfolio)

## Overview

This project reuses the Week 1 cleaned Netflix titles CSV without downloading or changing the data. A reproducible Python script computes grouped chart data and dashboard KPIs, then builds an Excel dashboard, five high-DPI PNG charts, a combined dashboard preview, a chart-selection guide, and a Word report.

## Chart selection

**Article:** [A friendly guide to choosing a chart type — Datawrapper](https://www.datawrapper.de/blog/chart-types-guide)

The guide’s approach is to match the visual form to the comparison. A bar chart is best when readers need to compare a modest set of categories because aligned lengths make rank and differences easy to judge. A line chart suits ordered time data: the connected points emphasize direction, turning points, and continuity from one period to the next. A pie chart is suitable when the question is how a few mutually exclusive parts make up one whole; slices should be limited and percentages should sum to 100%. For many categories, close values, or changes across time, bars or lines are clearer than pie slices. Labels and context should make the intended comparison explicit.

## Charts and insights

1. **Top 10 Countries by Title Count — bar:** United States leads with 2,302 titles; Unknown country entries are excluded.
2. **Titles Added Over Time — line:** 2019 is the busiest year with 2,349 titles (1,546 Movies; 803 TV Shows).
3. **Movie and TV Show Share — donut:** Movies make up 68.4% (4,265) and TV Shows 31.6% (1,969) of all titles.
4. **Top 10 Primary Genres — horizontal bar:** Dramas is the largest primary genre with 1,077 titles.
5. **Ratings by Content Type — stacked bar:** TV-MA is the most common rating group (2,027 titles); Other combines the remaining ratings.

## Run

From the repository root:

```bash
python week-03-data-visualisation/src/visualise_data.py
```
