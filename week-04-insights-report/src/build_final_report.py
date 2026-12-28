#!/usr/bin/env python3
"""Build the Week 4 executive insights report from checked-in Week 1–3 outputs."""

from __future__ import annotations

import re
import subprocess
import zipfile
from pathlib import Path
from typing import Any

import pandas as pd
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[2]
PROJECT = ROOT / "week-04-insights-report"
DATA_PATH = ROOT / "week-01-data-cleaning/data/cleaned/netflix_titles_cleaned.csv"
RAW_PATH = ROOT / "week-01-data-cleaning/data/raw/netflix_titles.csv"
QUESTIONS_PATH = ROOT / "week-01-data-cleaning/docs/research_questions.md"
WEEK1_LOG = ROOT / "week-01-data-cleaning/docs/data_cleaning_log.md"
WEEK2_BOOK = ROOT / "week-02-formula-analysis/data/netflix_week2_analysis.xlsx"
WEEK3_CHARTS = ROOT / "week-03-data-visualisation/docs/charts"
WEEK3_DASHBOARD = ROOT / "week-03-data-visualisation/docs/screenshots/dashboard_preview.png"
DOCS_DIR = PROJECT / "docs"
KAGGLE_URL = "https://www.kaggle.com/datasets/shivamb/netflix-shows"
PLACEHOLDERS = (
    "<<PASTE_WEEK2_SHEET_LINK_HERE>>",
    "<<PASTE_WEEK3_DASHBOARD_LINK_HERE>>",
)
CHARTS = {
    "country": ("01_top_countries.png", "Top 10 Countries by Title Count"),
    "added": ("02_titles_added_over_time.png", "Titles Added Over Time"),
    "type": ("03_movie_tv_share.png", "Movie and TV Show Share"),
    "genre": ("04_top_primary_genres.png", "Top 10 Primary Genres"),
    "rating": ("05_ratings_by_content_type.png", "Ratings by Content Type"),
}
COLORS = {
    "navy": RGBColor(35, 54, 75),
    "slate": RGBColor(77, 97, 119),
    "pale": RGBColor(228, 235, 242),
    "teal": RGBColor(32, 113, 120),
}


def repo_url() -> str:
    try:
        remote = subprocess.check_output(
            ["git", "-C", str(ROOT), "remote", "get-url", "origin"],
            text=True,
            stderr=subprocess.PIPE,
        ).strip()
    except (subprocess.CalledProcessError, FileNotFoundError) as exc:
        raise RuntimeError("Could not read the repository URL from origin.") from exc
    match = re.search(r"github\.com[:/]([^/]+/[^/.]+?)(?:\.git)?$", remote)
    if not match:
        raise RuntimeError(f"Unsupported GitHub origin URL: {remote}")
    return f"https://github.com/{match.group(1)}"


def read_questions() -> list[str]:
    if not QUESTIONS_PATH.is_file():
        raise FileNotFoundError(f"Week 1 research questions not found: {QUESTIONS_PATH}")
    questions = re.findall(r"^\d+\.\s+\*\*(.+?)\*\*", QUESTIONS_PATH.read_text(encoding="utf-8"), re.M)
    if len(questions) != 5:
        raise ValueError(f"Expected 5 Week 1 questions; found {len(questions)}.")
    return questions


def validate_prior_artifacts(frame: pd.DataFrame) -> dict[str, Any]:
    required = {
        "show_id", "type", "director", "cast", "country", "date_added",
        "release_year", "rating", "duration_value", "duration_unit",
        "year_added", "primary_country", "primary_genre",
    }
    missing = required - set(frame.columns)
    if missing:
        raise ValueError(f"Cleaned dataset is missing columns: {sorted(missing)}")
    for path in (RAW_PATH, WEEK1_LOG, WEEK2_BOOK, WEEK3_DASHBOARD):
        if not path.is_file():
            raise FileNotFoundError(f"Required Week 1–3 artifact is missing: {path}")
    for filename, _ in CHARTS.values():
        if not (WEEK3_CHARTS / filename).is_file():
            raise FileNotFoundError(f"Required Week 3 chart is missing: {filename}")

    raw = pd.read_csv(RAW_PATH)
    if raw.shape[1] != 12:
        raise ValueError(f"Unexpected Week 1 raw width: {raw.shape[1]}")
    week2 = load_workbook(WEEK2_BOOK, data_only=True, read_only=True)
    if week2.sheetnames != [
        "Cleaned_Data",
        "Formula_Analysis",
        "Pivot_Summary_1",
        "Pivot_Summary_2",
    ]:
        raise ValueError(f"Unexpected Week 2 workbook sheets: {week2.sheetnames}")
    kpi_sheet = week2["Formula_Analysis"]
    kpis = {
        str(kpi_sheet.cell(row, 1).value): kpi_sheet.cell(row, 3).value
        for row in range(2, kpi_sheet.max_row + 1)
        if kpi_sheet.cell(row, 1).value is not None
    }
    return {"raw": raw, "week2": week2, "kpis": kpis}


def calculate_metrics(frame: pd.DataFrame, prior: dict[str, Any]) -> dict[str, Any]:
    data = frame.copy()
    for column in ("release_year", "duration_value", "year_added"):
        data[column] = pd.to_numeric(data[column], errors="coerce")

    total = int(len(data))
    type_counts = data["type"].value_counts()
    movie_count = int(type_counts.get("Movie", 0))
    tv_count = int(type_counts.get("TV Show", 0))
    year_counts = (
        data.dropna(subset=["year_added"])
        .groupby(["year_added", "type"])
        .size()
        .unstack(fill_value=0)
        .reindex(columns=["Movie", "TV Show"], fill_value=0)
    )
    peak_year = int(year_counts.sum(axis=1).idxmax())
    peak_year_total = int(year_counts.loc[peak_year].sum())
    country_counts = data.loc[data["primary_country"].ne("Unknown"), "primary_country"].value_counts()
    top_country = str(country_counts.index[0])
    top_country_count = int(country_counts.iloc[0])
    top_three_country_count = int(country_counts.head(3).sum())
    genre_counts = data.loc[data["primary_genre"].ne("Unknown"), "primary_genre"].value_counts()
    top_genre = str(genre_counts.index[0])
    top_genre_count = int(genre_counts.iloc[0])
    tv_genre_counts = data.loc[data["type"].eq("TV Show"), "primary_genre"].value_counts()
    top_tv_genre = str(tv_genre_counts.index[0])
    top_tv_genre_count = int(tv_genre_counts.iloc[0])
    rating_table = pd.crosstab(data["rating"], data["type"])
    rating_table = rating_table.reindex(columns=["Movie", "TV Show"], fill_value=0)
    rating_counts = rating_table.sum(axis=1).sort_values(ascending=False)
    top_rating = str(rating_counts.index[0])
    top_rating_total = int(rating_counts.iloc[0])
    top_rating_movie = int(rating_table.loc[top_rating, "Movie"])
    top_rating_tv = int(rating_table.loc[top_rating, "TV Show"])
    modern_mask = data["release_year"].ge(2015)
    release_min = int(data["release_year"].min())
    release_max = int(data["release_year"].max())
    mean_release = float(data["release_year"].mean())
    modern_count = int(modern_mask.sum())
    avg_movie_minutes = float(
        data.loc[data["duration_unit"].eq("minutes"), "duration_value"].mean()
    )
    avg_tv_seasons = float(
        data.loc[data["duration_unit"].eq("seasons"), "duration_value"].mean()
    )
    added_year_min = int(data["year_added"].min())
    added_year_max = int(data["year_added"].max())
    dates = pd.to_datetime(data["date_added"], errors="coerce")
    latest_added_date = dates.max().date().isoformat()
    unknown_director = int(data["director"].eq("Unknown").sum())
    unknown_cast = int(data["cast"].eq("Unknown").sum())
    unknown_country = int(data["country"].eq("Unknown").sum())
    raw_exact_dupes = int(prior["raw"].duplicated().sum())
    raw_title_dupe_rows = int(prior["raw"]["title"].duplicated(keep=False).sum())
    raw_id_dupe_rows = int(prior["raw"]["show_id"].duplicated(keep=False).sum())
    cleaned_unknown_categoricals = sum(
        int(data[column].eq("Unknown").sum())
        for column in ("director", "cast", "country", "rating")
    )

    kpis = prior["kpis"]
    expected_kpis = {
        "Total titles": total,
        "Movie titles": movie_count,
        "TV Show titles": tv_count,
        "Average release year": mean_release,
        "Latest release year": release_max,
        "Earliest release year": release_min,
    }
    for label, expected in expected_kpis.items():
        observed = kpis.get(label)
        if observed is None or abs(float(observed) - float(expected)) > 1e-8:
            raise ValueError(
                f"Week 2 KPI mismatch for {label}: workbook={observed}, CSV={expected}"
            )
    for sheet_name, row_key, expected in (
        ("Pivot_Summary_1", peak_year, peak_year_total),
        ("Pivot_Summary_2", top_genre, top_genre_count),
    ):
        sheet = prior["week2"][sheet_name]
        found = None
        for row in range(2, sheet.max_row + 1):
            if str(sheet.cell(row, 1).value) == str(row_key):
                found = int(sheet.cell(row, 4).value)
                break
        if found != expected:
            raise ValueError(
                f"Week 2 {sheet_name} mismatch for {row_key}: workbook={found}, CSV={expected}"
            )

    return {
        "total": total,
        "columns": len(frame.columns),
        "raw_rows": int(len(prior["raw"])),
        "raw_columns": int(prior["raw"].shape[1]),
        "movie": movie_count,
        "tv": tv_count,
        "movie_share": movie_count / total,
        "tv_share": tv_count / total,
        "peak_year": peak_year,
        "peak_year_total": peak_year_total,
        "peak_year_movies": int(year_counts.loc[peak_year, "Movie"]),
        "peak_year_tv": int(year_counts.loc[peak_year, "TV Show"]),
        "addition_year_count": int(len(year_counts)),
        "unknown_year_titles": int(data["year_added"].isna().sum()),
        "country": top_country,
        "country_count": top_country_count,
        "country_share": top_country_count / total,
        "top_three_country_count": top_three_country_count,
        "top_three_country_share": top_three_country_count / total,
        "top_three_countries": [
            (str(name), int(count)) for name, count in country_counts.head(3).items()
        ],
        "genre": top_genre,
        "genre_count": top_genre_count,
        "genre_share": top_genre_count / total,
        "tv_genre": top_tv_genre,
        "tv_genre_count": top_tv_genre_count,
        "rating": top_rating,
        "rating_count": top_rating_total,
        "rating_movie": top_rating_movie,
        "rating_tv": top_rating_tv,
        "rating_share": top_rating_total / total,
        "release_min": release_min,
        "release_max": release_max,
        "mean_release": mean_release,
        "modern_release_count": modern_count,
        "modern_release_share": modern_count / total,
        "avg_movie_minutes": avg_movie_minutes,
        "avg_tv_seasons": avg_tv_seasons,
        "addition_year_min": added_year_min,
        "addition_year_max": added_year_max,
        "latest_added_date": latest_added_date,
        "unknown_director": unknown_director,
        "unknown_cast": unknown_cast,
        "unknown_country": unknown_country,
        "cleaned_unknown_categoricals": cleaned_unknown_categoricals,
        "exact_duplicates_removed": raw_exact_dupes,
        "duplicate_title_rows_reviewed": raw_title_dupe_rows,
        "duplicate_show_id_rows_reviewed": raw_id_dupe_rows,
        "raw_null_cells": int(prior["raw"].isna().sum().sum()),
        "cleaned_null_cells": int(frame.isna().sum().sum()),
    }


def build_findings(metrics: dict[str, Any]) -> list[dict[str, str]]:
    top_three = ", ".join(
        f"{name} ({count:,})" for name, count in metrics["top_three_countries"]
    )
    return [
        {
            "title": "The catalog is movie-led.",
            "text": (
                f"The cleaned catalog contains {metrics['total']:,} titles: "
                f"{metrics['movie']:,} Movies ({metrics['movie_share']:.1%}) and "
                f"{metrics['tv']:,} TV Shows ({metrics['tv_share']:.1%}). Movies outnumber "
                f"series by {metrics['movie'] - metrics['tv']:,} titles. This is a catalog "
                "mix measure, not a measure of audience preference."
            ),
            "visual": "Week 3 Movie and TV Show Share donut chart; Dashboard preview.",
            "image": "type",
        },
        {
            "title": "Additions peaked in 2019.",
            "text": (
                f"The largest observed addition year is {metrics['peak_year']}, with "
                f"{metrics['peak_year_total']:,} titles: {metrics['peak_year_movies']:,} Movies "
                f"and {metrics['peak_year_tv']:,} TV Shows. The yearly series covers "
                f"{metrics['addition_year_count']} years; {metrics['unknown_year_titles']:,} "
                "records have no addition year. Additions are not the same as releases."
            ),
            "visual": "Week 2 Pivot_Summary_1 and Week 3 Titles Added Over Time line chart.",
            "image": "added",
        },
        {
            "title": "The listed country mix is concentrated in a few markets.",
            "text": (
                f"{metrics['country']} is the most common primary country with "
                f"{metrics['country_count']:,} titles ({metrics['country_share']:.1%} of the "
                f"catalog). The top three are {top_three}, together representing "
                f"{metrics['top_three_country_share']:.1%}. Countries marked Unknown are "
                f"excluded from the ranking; the source has {metrics['unknown_country']:,} such rows."
            ),
            "visual": "Week 3 Top 10 Countries by Title Count bar chart.",
            "image": "country",
        },
        {
            "title": "Primary genres differ across Movies and TV Shows.",
            "text": (
                f"{metrics['genre']} is the largest primary genre overall with "
                f"{metrics['genre_count']:,} titles ({metrics['genre_share']:.1%}); all "
                "records in this leading group are Movies. For TV Shows, "
                f"{metrics['tv_genre']} leads with {metrics['tv_genre_count']:,} titles. "
                "Each record contributes only its first listed genre."
            ),
            "visual": "Week 2 Pivot_Summary_2 and Week 3 Top 10 Primary Genres chart.",
            "image": "genre",
        },
        {
            "title": "TV-MA is the largest rating group.",
            "text": (
                f"{metrics['rating']} appears on {metrics['rating_count']:,} titles "
                f"({metrics['rating_share']:.1%}): {metrics['rating_movie']:,} Movies and "
                f"{metrics['rating_tv']:,} TV Shows. Ratings are content classifications, not "
                "audience scores or proof of viewing demand."
            ),
            "visual": "Week 3 Ratings by Content Type stacked bar chart.",
            "image": "rating",
        },
        {
            "title": "Release dates and viewing-format durations span a broad range.",
            "text": (
                f"Release years range from {metrics['release_min']} to {metrics['release_max']}; "
                f"the average is {metrics['mean_release']:.2f}. "
                f"{metrics['modern_release_count']:,} titles ({metrics['modern_release_share']:.1%}) "
                f"were released in 2015 or later. Recorded duration averages are "
                f"{metrics['avg_movie_minutes']:.1f} minutes per Movie and "
                f"{metrics['avg_tv_seasons']:.2f} seasons per TV Show. The dashboard's addition "
                "trend is a separate date measure."
            ),
            "visual": "Week 2 formula KPIs; Week 3 dashboard preview and line-chart context.",
            "image": "added",
        },
    ]


def build_recommendations(metrics: dict[str, Any]) -> list[str]:
    return [
        (
            f"Use the country and genre mix as a portfolio planning baseline: review "
            f"{metrics['top_three_country_share']:.1%} top-three-country concentration alongside "
            f"the leading {metrics['genre']} and {metrics['tv_genre']} categories, then set "
            "quarterly acquisition targets for markets and formats the current catalog underrepresents."
        ),
        (
            f"Plan distinct Movie and series slates rather than treating the catalog as one format: "
            f"Movies currently represent {metrics['movie_share']:.1%}, while TV Shows represent "
            f"{metrics['tv_share']:.1%}; pair content-classification review for the "
            f"{metrics['rating']} segment with audience suitability and local-market checks."
        ),
        (
            "Before shifting production or acquisition budgets based on catalog counts, instrument "
            "title-level impressions, starts, completion, repeat viewing, and revenue by country, "
            "genre, type, and rating. Compare those outcomes with these catalog baselines in a "
            "quarterly test so supply patterns are not mistaken for demand."
        ),
    ]


def build_limitations(metrics: dict[str, Any]) -> list[str]:
    return [
        (
            f"Missing source categories: Week 1 filled {metrics['unknown_director']:,} director, "
            f"{metrics['unknown_cast']:,} cast, and {metrics['unknown_country']:,} country values "
            "with Unknown. Unknown means not supplied, not none."
        ),
        (
            "The dataset contains title metadata, not viewership, impressions, completion, revenue, "
            "profit, or audience rating scores; catalog counts cannot establish popularity, demand, "
            "or commercial performance."
        ),
        (
            f"This is a static catalog snapshot. The latest parsed date_added is "
            f"{metrics['latest_added_date']}; it does not describe current availability or later additions."
        ),
        (
            "For comparison, primary_country and primary_genre use only the first comma-separated "
            "value. Titles associated with multiple countries or genres are therefore simplified "
            "and later-listed categories are not counted in these primary-category rankings."
        ),
        (
            f"The addition-year series covers {metrics['addition_year_min']}–"
            f"{metrics['addition_year_max']} where known, with {metrics['unknown_year_titles']:,} "
            "missing dates; addition timing should not be read as release timing."
        ),
    ]


def markdown_report(
    repo: str,
    metrics: dict[str, Any],
    questions: list[str],
    findings: list[dict[str, str]],
    recommendations: list[str],
    limitations: list[str],
) -> str:
    lines = [
        "# Week 4 — Final Insights Report",
        "",
        f"- **Dataset source:** {KAGGLE_URL}",
        f"- **Repository:** {repo}",
        f"- **Final cleaned shape:** {metrics['total']:,} rows × {metrics['columns']} columns",
        "",
        "## About the Data",
        "",
        f"The Netflix Movies and TV Shows catalog is the Week 1 cleaned version of the public Kaggle dataset. The raw source contained {metrics['raw_rows']:,} rows × {metrics['raw_columns']} columns; the cleaned table contains {metrics['total']:,} rows × {metrics['columns']} columns. Cleaning standardized headers and whitespace, filled blank categorical fields with Unknown, parsed dates, and added year/month, duration components, primary country, and primary genre. Exact duplicate rows removed: {metrics['exact_duplicates_removed']:,}. Repeated title rows reviewed and retained: {metrics['duplicate_title_rows_reviewed']:,}; repeated show_id rows reviewed: {metrics['duplicate_show_id_rows_reviewed']:,}.",
        "",
        "## Questions Asked",
        "",
    ]
    lines.extend(f"{index}. {question}" for index, question in enumerate(questions, 1))
    lines.extend(["", "## Key Findings", ""])
    lines.extend(
        f"{index}. **{finding['title']}** {finding['text']} *Visual: {finding['visual']}*"
        for index, finding in enumerate(findings, 1)
    )
    lines.extend(["", "## Recommendations", ""])
    lines.extend(f"{index}. {item}" for index, item in enumerate(recommendations, 1))
    lines.extend(["", "## Limitations", ""])
    lines.extend(f"- {item}" for item in limitations)
    return "\n".join(lines) + "\n"


def submission_summary(metrics: dict[str, Any]) -> str:
    text = (
        f"This final report combines four weeks of work on the Netflix Movies and TV Shows "
        f"catalog. Week 1 preserved and cleaned the public Kaggle source, producing "
        f"{metrics['total']:,} rows and {metrics['columns']} analysis-ready columns. Week 2 "
        f"built live Excel formulas and pivot summaries; Week 3 added five charts and a dashboard. "
        f"The analysis finds {metrics['movie']:,} Movies ({metrics['movie_share']:.1%}) and "
        f"{metrics['tv']:,} TV Shows ({metrics['tv_share']:.1%}). Additions peaked in "
        f"{metrics['peak_year']} at {metrics['peak_year_total']:,} titles. "
        f"{metrics['country']} leads primary countries with {metrics['country_count']:,} titles, "
        f"while the top three countries account for {metrics['top_three_country_share']:.1%}. "
        f"{metrics['genre']} leads primary genres with {metrics['genre_count']:,}; "
        f"{metrics['tv_genre']} leads TV Show genres with {metrics['tv_genre_count']:,}. "
        f"The largest rating group is {metrics['rating']} at {metrics['rating_count']:,}. "
        f"Release years span {metrics['release_min']}–{metrics['release_max']}, and "
        f"{metrics['modern_release_share']:.1%} of titles were released in 2015 or later. "
        f"These are catalog counts, not audience or revenue results. The report recommends "
        f"setting market and format acquisition targets using current catalog gaps; planning "
        f"separate Movie and series slates with appropriate content-classification checks; and "
        f"measuring impressions, starts, completion, repeat viewing, and revenue before moving "
        f"budgets. Limitations include missing director, cast, and country metadata filled as "
        f"Unknown; no viewership, revenue, or rating-score fields; a static snapshot whose latest "
        f"parsed addition date is {metrics['latest_added_date']}; and simplification to the first "
        f"listed country and genre. The report is reproducible from the existing repository data "
        f"and cites the formulas and visuals that support its findings clearly."
    )
    return text


def set_cell(cell: Any, text: str, bold: bool = False, font_size: float = 8) -> None:
    cell.text = text
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for paragraph in cell.paragraphs:
        paragraph.paragraph_format.space_after = Pt(1)
        for run in paragraph.runs:
            run.font.name = "Arial"
            run.font.size = Pt(font_size)
            run.font.bold = bold
            run.font.color.rgb = COLORS["navy"]


def add_page_heading(doc: Document, title: str, level: int = 1) -> None:
    heading = doc.add_heading(title, level=level)
    heading.paragraph_format.space_before = Pt(2)
    heading.paragraph_format.space_after = Pt(3)
    for run in heading.runs:
        run.font.name = "Arial"
        run.font.color.rgb = COLORS["navy"]
        run.font.size = Pt(15 if level == 1 else 11)


def add_finding(doc: Document, index: int, finding: dict[str, str]) -> None:
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_after = Pt(2)
    paragraph.paragraph_format.keep_together = True
    run = paragraph.add_run(f"{index}. {finding['title']} ")
    run.bold = True
    run.font.color.rgb = COLORS["teal"]
    paragraph.add_run(finding["text"])
    visual = doc.add_paragraph()
    visual.paragraph_format.space_after = Pt(2)
    visual.paragraph_format.left_indent = Inches(0.18)
    run = visual.add_run(f"Visual evidence: {finding['visual']}")
    run.italic = True
    run.font.size = Pt(7.5)
    run.font.color.rgb = COLORS["slate"]


def add_image(doc: Document, path: Path, width: float, caption: str | None = None) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_after = Pt(1)
    paragraph.add_run().add_picture(str(path), width=Inches(width))
    if caption:
        caption_paragraph = doc.add_paragraph(caption)
        caption_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        caption_paragraph.paragraph_format.space_after = Pt(2)
        for run in caption_paragraph.runs:
            run.italic = True
            run.font.size = Pt(7)
            run.font.color.rgb = COLORS["slate"]


def build_docx(
    repo: str,
    metrics: dict[str, Any],
    questions: list[str],
    findings: list[dict[str, str]],
    recommendations: list[str],
    limitations: list[str],
    output_path: Path,
) -> None:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.42)
    section.bottom_margin = Inches(0.42)
    section.left_margin = Inches(0.58)
    section.right_margin = Inches(0.58)
    section.header_distance = Inches(0.2)
    section.footer_distance = Inches(0.2)
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(8.1)
    normal.font.color.rgb = COLORS["navy"]
    normal.paragraph_format.space_after = Pt(2)
    normal.paragraph_format.line_spacing = 1.0
    for style_name in ("Heading 1", "Heading 2"):
        doc.styles[style_name].font.name = "Arial"
        doc.styles[style_name].font.color.rgb = COLORS["navy"]

    # Page 1: metadata, dataset overview, cleaning, and all five questions.
    title = doc.add_heading("WEEK 4 | FINAL INSIGHTS REPORT", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(4)
    for run in title.runs:
        run.font.name = "Arial"
        run.font.size = Pt(17)
        run.font.bold = True
        run.font.color.rgb = COLORS["navy"]
    metadata = doc.add_table(rows=5, cols=2)
    metadata.style = "Light Shading Accent 1"
    metadata.columns[0].width = Inches(1.55)
    metadata.columns[1].width = Inches(5.85)
    metadata_values = [
        ("Task", "Week 4 — Final Insights Report"),
        ("Dataset Source URL", KAGGLE_URL),
        ("GitHub Repo URL", repo),
        ("Week 2 Sheet", PLACEHOLDERS[0]),
        ("Week 3 Dashboard", PLACEHOLDERS[1]),
    ]
    for row, (label, value) in zip(metadata.rows, metadata_values):
        set_cell(row.cells[0], label, bold=True, font_size=7.6)
        set_cell(row.cells[1], value, font_size=7.6)

    add_page_heading(doc, "About the Data", level=1)
    doc.add_paragraph(
        f"The Netflix Movies and TV Shows catalog is the public Kaggle dataset by Shivam Bansal. "
        f"Its raw input contained {metrics['raw_rows']:,} rows × {metrics['raw_columns']} columns. "
        f"The final cleaned table contains {metrics['total']:,} rows × {metrics['columns']} columns."
    )
    doc.add_paragraph(
        f"Week 1 standardized headers and whitespace, moved duration-shaped rating values only "
        f"when duration was blank, filled categorical blanks with Unknown, parsed dates, cast "
        f"release years, split duration, and added year/month plus primary country/genre fields. "
        f"It removed {metrics['exact_duplicates_removed']:,} exact duplicate rows. It reviewed "
        f"{metrics['duplicate_title_rows_reviewed']:,} repeated-title rows and "
        f"{metrics['duplicate_show_id_rows_reviewed']:,} repeated-ID rows without dropping them "
        f"solely on title or ID."
    )
    add_page_heading(doc, "Questions Asked", level=1)
    for index, question in enumerate(questions, 1):
        paragraph = doc.add_paragraph()
        paragraph.paragraph_format.left_indent = Inches(0.12)
        paragraph.paragraph_format.first_line_indent = Inches(-0.12)
        paragraph.paragraph_format.space_after = Pt(2)
        run = paragraph.add_run(f"{index}. ")
        run.bold = True
        paragraph.add_run(question)

    # Page 2: findings 1–3 with their Week 3 chart visuals.
    doc.add_page_break()
    add_page_heading(doc, "Key Findings", level=1)
    for index in range(3):
        finding = findings[index]
        add_finding(doc, index + 1, finding)
        add_image(
            doc,
            WEEK3_CHARTS / CHARTS[finding["image"]][0],
            2.65,
            CHARTS[finding["image"]][1],
        )

    # Page 3: findings 4–6 with genre, rating, and trend visuals.
    doc.add_page_break()
    add_page_heading(doc, "Key Findings (continued)", level=1)
    for index in range(3, 6):
        finding = findings[index]
        add_finding(doc, index + 1, finding)
        if index in (3, 4):
            add_image(
                doc,
                WEEK3_CHARTS / CHARTS[finding["image"]][0],
                2.85,
                CHARTS[finding["image"]][1],
            )
        else:
            add_image(
                doc,
                WEEK3_CHARTS / CHARTS["added"][0],
                4.3,
                "Week 3 Titles Added Over Time — addition timing is distinct from release year.",
            )

    # Page 4: concrete actions, explicit limitations, and the complete dashboard.
    doc.add_page_break()
    add_page_heading(doc, "Recommendations", level=1)
    for index, recommendation in enumerate(recommendations, 1):
        paragraph = doc.add_paragraph()
        paragraph.paragraph_format.left_indent = Inches(0.18)
        paragraph.paragraph_format.first_line_indent = Inches(-0.18)
        paragraph.paragraph_format.space_after = Pt(4)
        run = paragraph.add_run(f"{index}. ")
        run.bold = True
        paragraph.add_run(recommendation)
    add_page_heading(doc, "Limitations", level=1)
    for limitation in limitations:
        paragraph = doc.add_paragraph(style="List Bullet")
        paragraph.paragraph_format.left_indent = Inches(0.18)
        paragraph.paragraph_format.first_line_indent = Inches(-0.1)
        paragraph.paragraph_format.space_after = Pt(2)
        paragraph.add_run(limitation)
    add_page_heading(doc, "Week 3 Dashboard", level=2)
    add_image(
        doc,
        WEEK3_DASHBOARD,
        5.1,
        "Dashboard preview: three KPIs and all five data visualizations.",
    )
    doc.save(output_path)


def main() -> None:
    for path in (DATA_PATH, QUESTIONS_PATH, WEEK2_BOOK):
        if not path.is_file():
            raise FileNotFoundError(f"Required prior-week input is missing: {path}")
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    frame = pd.read_csv(DATA_PATH)
    questions = read_questions()
    prior = validate_prior_artifacts(frame)
    metrics = calculate_metrics(frame, prior)
    findings = build_findings(metrics)
    recommendations = build_recommendations(metrics)
    limitations = build_limitations(metrics)
    repo = repo_url()

    markdown = markdown_report(
        repo, metrics, questions, findings, recommendations, limitations
    )
    (DOCS_DIR / "insights_report.md").write_text(markdown, encoding="utf-8")
    summary = submission_summary(metrics)
    word_count = len(re.findall(r"\b[\w'-]+\b", summary))
    if not 220 <= word_count <= 260:
        raise ValueError(
            f"Submission description must contain 220–260 words; found {word_count}."
        )
    (DOCS_DIR / "submission_description.txt").write_text(summary + "\n", encoding="utf-8")
    build_docx(
        repo,
        metrics,
        questions,
        findings,
        recommendations,
        limitations,
        DOCS_DIR / "Week4_Final_Insights_Report.docx",
    )
    print(
        f"Built Week 4 report: {metrics['total']:,} rows × {metrics['columns']} columns; "
        f"{word_count} summary words; 6 findings; 3 recommendations."
    )
    for index, finding in enumerate(findings, 1):
        print(f"Finding {index}: {finding['text']}")
    for index, recommendation in enumerate(recommendations, 1):
        print(f"Recommendation {index}: {recommendation}")


if __name__ == "__main__":
    main()
