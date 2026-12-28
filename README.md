# Data Analytics Portfolio

This repository documents practical analytics projects, including the discovery, cleaning, and analysis of public datasets.

## Projects

| Week | Project | Status |
|---|---|---|
| 1 | [Find and Clean the Data](week-01-data-cleaning/README.md) | Complete |
| 2 | [Analyse with Formulas](week-02-formula-analysis/README.md) | Complete |
| 3 | [Visualise the Data](week-03-data-visualisation/README.md) | Complete |
| 4 | [Write the Insights Report](week-04-insights-report/README.md) | Complete |

### Week 1 — Find and Clean the Data

The Netflix titles dataset is preserved in its original form and processed with a reproducible Python script. The project includes cleaned CSV and Excel deliverables, a change log, research questions, before/after previews, and a concise Word report. See the [Week 1 project README](week-01-data-cleaning/README.md) for the source, verified dataset shape, cleaning details, and run command.

### Week 2 — Analyse with Formulas

The Week 1 cleaned Netflix data is summarized with live Excel formulas and dynamic pivot-style summaries. The project includes an auditable formula workbook, exact-number answers to two research questions, visual previews, and a concise Word report. See the [Week 2 project README](week-02-formula-analysis/README.md) for the formulas, questions, and run command.

### Week 3 — Visualise the Data

The Week 1 cleaned Netflix data is presented through five complementary charts and an Excel dashboard with KPI cards. See the [Week 3 project README](week-03-data-visualisation/README.md) for chart-selection rationale, visual insights, and the run command.

### Week 4 — Write the Insights Report

The final executive report brings together verified Week 1 cleaning decisions, Week 2 formula summaries, and Week 3 dashboard visuals. It presents six data-backed findings, three actionable recommendations, and transparent limitations. See the [Week 4 project README](week-04-insights-report/README.md) for deliverable links and the run command.

## Run a project

Install the dependencies with `pip install -r requirements.txt`, then run:

```bash
python week-01-data-cleaning/src/clean_netflix.py
```

```bash
python week-02-formula-analysis/src/analyze_formulas.py
```

```bash
python week-03-data-visualisation/src/visualise_data.py
```

```bash
python week-04-insights-report/src/build_final_report.py
```
