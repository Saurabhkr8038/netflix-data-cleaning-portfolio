#!/usr/bin/env python3
"""Create a visual portfolio dashboard from the Week 1 cleaned Netflix CSV."""

from __future__ import annotations

import re
import subprocess
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from PIL import Image as PILImage


ROOT = Path(__file__).resolve().parents[2]
PROJECT = ROOT / "week-03-data-visualisation"
INPUT_CSV = ROOT / "week-01-data-cleaning" / "data" / "cleaned" / "netflix_titles_cleaned.csv"
OUTPUT_DIR = PROJECT / "data"
DOCS_DIR = PROJECT / "docs"
CHART_DIR = DOCS_DIR / "charts"
SHEET_PLACEHOLDER = "<<PASTE_GOOGLE_SHEET_LINK_HERE>>"
ARTICLE_URL = "https://www.datawrapper.de/blog/chart-types-guide"
ARTICLE_TITLE = "A friendly guide to choosing a chart type — Datawrapper"
COLORS = {
    "navy": "#17365D",
    "blue": "#2878B5",
    "teal": "#1B998B",
    "orange": "#F28E2B",
    "red": "#D9534F",
    "purple": "#7A68A6",
    "gray": "#8A96A3",
    "light": "#EDF3F8",
    "ink": "#283747",
    "muted": "#5D6D7E",
}
TYPE_COLORS = {"Movie": COLORS["blue"], "TV Show": COLORS["orange"]}
GUIDE_NOTE = (
    "The guide’s approach is to match the visual form to the comparison. A bar chart is best "
    "when readers need to compare a modest set of categories because aligned lengths make rank "
    "and differences easy to judge. A line chart suits ordered time data: the connected points "
    "emphasize direction, turning points, and continuity from one period to the next. A pie chart "
    "is suitable when the question is how a few mutually exclusive parts make up one whole; "
    "slices should be limited and percentages should sum to 100%. For many categories, close "
    "values, or changes across time, bars or lines are clearer than pie slices. Labels and "
    "context should make the intended comparison explicit."
)


def repository_url() -> str:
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


def require_columns(frame: pd.DataFrame) -> None:
    required = {
        "show_id",
        "type",
        "release_year",
        "year_added",
        "duration_value",
        "primary_country",
        "primary_genre",
        "rating",
    }
    missing = sorted(required - set(frame.columns))
    if missing:
        raise ValueError(f"Week 1 cleaned CSV is missing required columns: {missing}")
    if frame.empty:
        raise ValueError("Week 1 cleaned CSV contains no rows.")
    if frame["type"].isna().any():
        raise ValueError("The cleaned type column unexpectedly contains nulls.")


def build_aggregates(frame: pd.DataFrame) -> tuple[dict[str, pd.DataFrame], dict[str, Any]]:
    data = frame.copy()
    data["year_added"] = pd.to_numeric(data["year_added"], errors="coerce")
    data["release_year"] = pd.to_numeric(data["release_year"], errors="coerce")
    data["duration_value"] = pd.to_numeric(data["duration_value"], errors="coerce")
    total = int(len(data))
    type_counts = (
        data.groupby("type", dropna=False)
        .size()
        .reindex(["Movie", "TV Show"], fill_value=0)
        .rename("title_count")
        .reset_index()
    )
    country_counts = (
        data.loc[data["primary_country"].ne("Unknown")]
        .groupby("primary_country")
        .size()
        .sort_values(ascending=False, kind="stable")
        .head(10)
        .rename("title_count")
        .reset_index()
    )
    yearly = (
        data.dropna(subset=["year_added"])
        .groupby(["year_added", "type"])
        .size()
        .unstack(fill_value=0)
        .reindex(columns=["Movie", "TV Show"], fill_value=0)
        .sort_index()
    )
    year_rows = [
        {
            "year_added": int(year),
            "Movie": int(row["Movie"]),
            "TV Show": int(row["TV Show"]),
            "Total": int(row["Movie"] + row["TV Show"]),
        }
        for year, row in yearly.iterrows()
    ]
    year_summary = pd.DataFrame(
        year_rows, columns=["year_added", "Movie", "TV Show", "Total"]
    )
    genre_counts = (
        data.loc[data["primary_genre"].ne("Unknown")]
        .groupby("primary_genre")
        .size()
        .sort_values(ascending=False, kind="stable")
        .head(10)
        .rename("title_count")
        .reset_index()
    )
    rating_table = pd.crosstab(data["rating"].fillna("Unknown"), data["type"])
    rating_table = rating_table.reindex(columns=["Movie", "TV Show"], fill_value=0)
    common_ratings = rating_table.sum(axis=1).sort_values(ascending=False, kind="stable").head(7).index
    rating_rows: list[dict[str, Any]] = []
    for rating in common_ratings:
        rating_rows.append(
            {
                "rating": str(rating),
                "Movie": int(rating_table.loc[rating, "Movie"]),
                "TV Show": int(rating_table.loc[rating, "TV Show"]),
                "Total": int(rating_table.loc[rating].sum()),
            }
        )
    other_movie = int(rating_table.loc[~rating_table.index.isin(common_ratings), "Movie"].sum())
    other_tv = int(rating_table.loc[~rating_table.index.isin(common_ratings), "TV Show"].sum())
    if other_movie or other_tv:
        rating_rows.append(
            {
                "rating": "Other",
                "Movie": other_movie,
                "TV Show": other_tv,
                "Total": other_movie + other_tv,
            }
        )
    rating_summary = pd.DataFrame(
        rating_rows, columns=["rating", "Movie", "TV Show", "Total"]
    )

    top_added = year_summary.sort_values(
        ["Total", "year_added"], ascending=[False, True], kind="stable"
    ).iloc[0]
    top_country = country_counts.iloc[0]
    top_genre = genre_counts.iloc[0]
    movie_count = int(type_counts.loc[type_counts["type"].eq("Movie"), "title_count"].iloc[0])
    tv_count = int(type_counts.loc[type_counts["type"].eq("TV Show"), "title_count"].iloc[0])
    metrics: dict[str, Any] = {
        "total_titles": total,
        "movie_count": movie_count,
        "tv_count": tv_count,
        "movie_share": movie_count / total,
        "tv_share": tv_count / total,
        "top_added_year": int(top_added["year_added"]),
        "top_added_count": int(top_added["Total"]),
        "top_added_movies": int(top_added["Movie"]),
        "top_added_tv": int(top_added["TV Show"]),
        "unknown_year_titles": int(data["year_added"].isna().sum()),
        "top_country": str(top_country["primary_country"]),
        "top_country_count": int(top_country["title_count"]),
        "top_genre": str(top_genre["primary_genre"]),
        "top_genre_count": int(top_genre["title_count"]),
        "top_rating": str(rating_summary.iloc[0]["rating"]),
        "top_rating_count": int(rating_summary.iloc[0]["Total"]),
        "year_range_start": int(year_summary["year_added"].min()),
        "year_range_end": int(year_summary["year_added"].max()),
    }
    return (
        {
            "type_share": type_counts,
            "country": country_counts,
            "year_added": year_summary,
            "genre": genre_counts,
            "rating_type": rating_summary,
        },
        metrics,
    )


def insight_lines(metrics: dict[str, Any]) -> dict[str, str]:
    return {
        "country": (
            f"{metrics['top_country']} leads with {metrics['top_country_count']:,} titles; "
            "Unknown country entries are excluded."
        ),
        "year": (
            f"{metrics['top_added_year']} is the busiest year with "
            f"{metrics['top_added_count']:,} titles "
            f"({metrics['top_added_movies']:,} Movies; {metrics['top_added_tv']:,} TV Shows)."
        ),
        "type": (
            f"Movies make up {metrics['movie_share']:.1%} "
            f"({metrics['movie_count']:,}) and TV Shows {metrics['tv_share']:.1%} "
            f"({metrics['tv_count']:,}) of all titles."
        ),
        "genre": (
            f"{metrics['top_genre']} is the largest primary genre with "
            f"{metrics['top_genre_count']:,} titles."
        ),
        "rating": (
            f"{metrics['top_rating']} is the most common rating group "
            f"({metrics['top_rating_count']:,} titles); Other combines the remaining ratings."
        ),
    }


def chart_theme(axis: Any, title: str, subtitle: str) -> None:
    axis.set_title(title, fontsize=15, fontweight="bold", color=COLORS["navy"], loc="left", pad=15)
    axis.text(
        0,
        -0.32,
        subtitle,
        transform=axis.transAxes,
        ha="left",
        va="top",
        fontsize=8,
        color=COLORS["muted"],
        wrap=True,
        clip_on=False,
    )
    axis.set_facecolor("#FFFFFF")
    axis.figure.patch.set_facecolor("#FFFFFF")
    axis.grid(axis="y", color="#E6ECF1", linewidth=0.8)
    axis.set_axisbelow(True)
    for side in ("top", "right"):
        axis.spines[side].set_visible(False)
    axis.spines["left"].set_color("#CED6DE")
    axis.spines["bottom"].set_color("#CED6DE")
    axis.tick_params(colors=COLORS["muted"], labelsize=9)


def finish_chart(fig: Any, path: Path) -> None:
    fig.subplots_adjust(left=0.13, right=0.97, top=0.83, bottom=0.17)
    fig.savefig(path, dpi=240, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def draw_country_chart(
    aggregate: pd.DataFrame, insights: dict[str, str], path: Path, ax: Any = None
) -> Any:
    if ax is None:
        fig, ax = plt.subplots(figsize=(10.5, 5.2))
        own_fig = True
    else:
        fig = ax.figure
        own_fig = False
    values = aggregate.sort_values("title_count", ascending=False)
    bars = ax.bar(values["primary_country"], values["title_count"], color=COLORS["blue"])
    ax.set_xlabel("Primary country")
    ax.set_ylabel("Number of titles")
    ax.tick_params(axis="x", rotation=35)
    ax.grid(axis="y", color="#E6ECF1", linewidth=0.8)
    ax.grid(axis="x", visible=False)
    ax.bar_label(bars, labels=[f"{int(value):,}" for value in values["title_count"]], padding=3, fontsize=8)
    chart_theme(ax, "Top 10 Countries by Title Count", insights["country"])
    if own_fig:
        finish_chart(fig, path)
    return ax


def draw_year_chart(
    aggregate: pd.DataFrame, insights: dict[str, str], path: Path, ax: Any = None
) -> Any:
    if ax is None:
        fig, ax = plt.subplots(figsize=(10.5, 5.2))
        own_fig = True
    else:
        fig = ax.figure
        own_fig = False
    years = aggregate["year_added"]
    ax.plot(years, aggregate["Movie"], color=TYPE_COLORS["Movie"], marker="o", linewidth=2.2, label="Movie")
    ax.plot(years, aggregate["TV Show"], color=TYPE_COLORS["TV Show"], marker="o", linewidth=2.2, label="TV Show")
    ax.set_xlabel("Year added to Netflix")
    ax.set_ylabel("Number of titles")
    ax.set_xticks(years)
    ax.tick_params(axis="x", rotation=35)
    ax.grid(axis="y", color="#E6ECF1", linewidth=0.8)
    ax.grid(axis="x", visible=False)
    ax.legend(frameon=False, loc="upper left", ncol=2)
    chart_theme(ax, "Titles Added Over Time", insights["year"])
    if own_fig:
        finish_chart(fig, path)
    return ax


def draw_type_chart(
    aggregate: pd.DataFrame, insights: dict[str, str], path: Path, ax: Any = None
) -> Any:
    if ax is None:
        fig, ax = plt.subplots(figsize=(8, 5.2))
        own_fig = True
    else:
        fig = ax.figure
        own_fig = False
    labels = aggregate["type"].tolist()
    sizes = aggregate["title_count"].astype(int).tolist()
    colors = [TYPE_COLORS.get(label, COLORS["gray"]) for label in labels]
    wedges, _, autotexts = ax.pie(
        sizes,
        colors=colors,
        startangle=90,
        counterclock=False,
        autopct=lambda pct: f"{pct:.1f}%",
        pctdistance=0.75,
        wedgeprops={"width": 0.38, "edgecolor": "white", "linewidth": 2},
        textprops={"color": COLORS["ink"], "fontsize": 9},
    )
    for text in autotexts:
        text.set_fontweight("bold")
    ax.text(0, 0, f"{sum(sizes):,}\nTitles", ha="center", va="center", fontsize=15, weight="bold", color=COLORS["navy"])
    ax.legend(
        wedges,
        [f"{label}: {count:,}" for label, count in zip(labels, sizes)],
        loc="lower center",
        bbox_to_anchor=(0.5, -0.02),
        frameon=False,
        ncol=2,
    )
    ax.set_title("Movie and TV Show Share", fontsize=15, fontweight="bold", color=COLORS["navy"], loc="left", pad=15)
    ax.text(
        0,
        -0.25,
        insights["type"],
        transform=ax.transAxes,
        ha="left",
        fontsize=8,
        color=COLORS["muted"],
        wrap=True,
        clip_on=False,
    )
    if own_fig:
        fig.subplots_adjust(top=0.82, bottom=0.2)
        fig.savefig(path, dpi=240, bbox_inches="tight", facecolor="white")
        plt.close(fig)
    return ax


def draw_genre_chart(
    aggregate: pd.DataFrame, insights: dict[str, str], path: Path, ax: Any = None
) -> Any:
    if ax is None:
        fig, ax = plt.subplots(figsize=(10.5, 5.2))
        own_fig = True
    else:
        fig = ax.figure
        own_fig = False
    values = aggregate.sort_values("title_count", ascending=True)
    bars = ax.barh(values["primary_genre"], values["title_count"], color=COLORS["teal"])
    ax.set_xlabel("Number of titles")
    ax.set_ylabel("Primary genre")
    ax.grid(axis="x", color="#E6ECF1", linewidth=0.8)
    ax.grid(axis="y", visible=False)
    ax.bar_label(bars, labels=[f"{int(value):,}" for value in values["title_count"]], padding=4, fontsize=8)
    chart_theme(ax, "Top 10 Primary Genres", insights["genre"])
    if own_fig:
        finish_chart(fig, path)
    return ax


def draw_rating_chart(
    aggregate: pd.DataFrame, insights: dict[str, str], path: Path, ax: Any = None
) -> Any:
    if ax is None:
        fig, ax = plt.subplots(figsize=(10.5, 5.2))
        own_fig = True
    else:
        fig = ax.figure
        own_fig = False
    values = aggregate.sort_values("Total", ascending=True)
    y = np.arange(len(values))
    movie = values["Movie"].astype(int).to_numpy()
    tv = values["TV Show"].astype(int).to_numpy()
    ax.barh(y, movie, color=TYPE_COLORS["Movie"], label="Movie")
    ax.barh(y, tv, left=movie, color=TYPE_COLORS["TV Show"], label="TV Show")
    ax.set_yticks(y, labels=values["rating"])
    ax.set_xlabel("Number of titles")
    ax.set_ylabel("Rating")
    ax.grid(axis="x", color="#E6ECF1", linewidth=0.8)
    ax.grid(axis="y", visible=False)
    ax.legend(frameon=False, loc="lower right")
    for index, total in enumerate(values["Total"]):
        ax.text(int(total) + max(values["Total"]) * 0.01, index, f"{int(total):,}", va="center", fontsize=8, color=COLORS["ink"])
    chart_theme(ax, "Ratings by Content Type", insights["rating"])
    if own_fig:
        finish_chart(fig, path)
    return ax


def create_chart_files(
    aggregates: dict[str, pd.DataFrame], insights: dict[str, str]
) -> dict[str, Path]:
    CHART_DIR.mkdir(parents=True, exist_ok=True)
    chart_paths = {
        "country": CHART_DIR / "01_top_countries.png",
        "year": CHART_DIR / "02_titles_added_over_time.png",
        "type": CHART_DIR / "03_movie_tv_share.png",
        "genre": CHART_DIR / "04_top_primary_genres.png",
        "rating": CHART_DIR / "05_ratings_by_content_type.png",
    }
    draw_country_chart(aggregates["country"], insights, chart_paths["country"])
    draw_year_chart(aggregates["year_added"], insights, chart_paths["year"])
    draw_type_chart(aggregates["type_share"], insights, chart_paths["type"])
    draw_genre_chart(aggregates["genre"], insights, chart_paths["genre"])
    draw_rating_chart(aggregates["rating_type"], insights, chart_paths["rating"])
    return chart_paths


def create_dashboard_preview(
    aggregates: dict[str, pd.DataFrame],
    metrics: dict[str, Any],
    insights: dict[str, str],
    output_path: Path,
) -> None:
    fig = plt.figure(figsize=(18, 12), facecolor="#F4F7FA")
    grid = fig.add_gridspec(
        3,
        6,
        height_ratios=[0.78, 1.15, 1.15],
        hspace=0.58,
        wspace=0.42,
        left=0.06,
        right=0.97,
        top=0.9,
        bottom=0.06,
    )
    fig.suptitle(
        "NETFLIX TITLES | VISUAL DASHBOARD",
        x=0.06,
        y=0.975,
        ha="left",
        fontsize=21,
        fontweight="bold",
        color=COLORS["navy"],
    )
    cards = [
        ("TOTAL TITLES", f"{metrics['total_titles']:,}", "Week 1 cleaned records", COLORS["blue"]),
        (
            "MOVIE SHARE",
            f"{metrics['movie_share']:.1%}",
            f"{metrics['movie_count']:,} Movies · {metrics['tv_count']:,} TV Shows",
            COLORS["teal"],
        ),
        (
            "BUSIEST ADDITION YEAR",
            f"{metrics['top_added_year']}",
            f"{metrics['top_added_count']:,} titles added",
            COLORS["orange"],
        ),
    ]
    for index, (label, value, detail, color) in enumerate(cards):
        ax = fig.add_subplot(grid[0, index * 2 : (index + 1) * 2])
        ax.set_facecolor("white")
        ax.set_xticks([])
        ax.set_yticks([])
        for spine in ax.spines.values():
            spine.set_color("#DCE4EB")
            spine.set_linewidth(1.0)
        ax.text(0.06, 0.78, label, transform=ax.transAxes, fontsize=10, weight="bold", color=COLORS["muted"])
        ax.text(0.06, 0.37, value, transform=ax.transAxes, fontsize=25, weight="bold", color=color)
        ax.text(0.06, 0.12, detail, transform=ax.transAxes, fontsize=9, color=COLORS["ink"])

    chart_axes = [
        fig.add_subplot(grid[1, 0:2]),
        fig.add_subplot(grid[1, 2:4]),
        fig.add_subplot(grid[1, 4:6]),
        fig.add_subplot(grid[2, 0:3]),
        fig.add_subplot(grid[2, 3:6]),
    ]
    draw_country_chart(aggregates["country"], insights, Path(), chart_axes[0])
    draw_year_chart(aggregates["year_added"], insights, Path(), chart_axes[1])
    draw_type_chart(aggregates["type_share"], insights, Path(), chart_axes[2])
    draw_genre_chart(aggregates["genre"], insights, Path(), chart_axes[3])
    draw_rating_chart(aggregates["rating_type"], insights, Path(), chart_axes[4])
    for axis in chart_axes:
        axis.title.set_fontsize(11)
        axis.xaxis.label.set_fontsize(8)
        axis.yaxis.label.set_fontsize(8)
        axis.tick_params(labelsize=7)
    fig.savefig(output_path, dpi=220, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)


def chart_data_rows(aggregates: dict[str, pd.DataFrame]) -> pd.DataFrame:
    rows = []
    for chart_name, frame in aggregates.items():
        for record in frame.to_dict(orient="records"):
            rows.append(
                {
                    "chart": chart_name,
                    **record,
                }
            )
    return pd.DataFrame(rows)


def style_data_sheet(sheet: Any) -> None:
    fill = PatternFill("solid", fgColor=COLORS["navy"].lstrip("#"))
    font = Font(color="FFFFFF", bold=True)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.row_dimensions[1].height = 30
    for cell in sheet[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for cells in sheet.columns:
        width = max((len(str(cell.value)) if cell.value is not None else 0) for cell in cells)
        sheet.column_dimensions[get_column_letter(cells[0].column)].width = min(max(width + 2, 12), 42)
    sheet.sheet_view.showGridLines = False


def write_dashboard_sheet(
    sheet: Any,
    metrics: dict[str, Any],
    insights: dict[str, str],
    chart_paths: dict[str, Path],
    preview_path: Path,
) -> None:
    sheet.sheet_view.showGridLines = False
    for column in range(1, 21):
        sheet.column_dimensions[get_column_letter(column)].width = 13
    sheet.merge_cells("B2:S2")
    title = sheet["B2"]
    title.value = "NETFLIX TITLES | VISUAL DASHBOARD"
    title.font = Font(name="Arial", size=22, bold=True, color="17365D")
    title.alignment = Alignment(vertical="center")
    sheet.row_dimensions[2].height = 36

    cards = [
        {
            "range": "B4:F7",
            "label": "TOTAL TITLES",
            "value": f"{metrics['total_titles']:,}",
            "detail": "Week 1 cleaned records",
            "color": "2878B5",
        },
        {
            "range": "H4:L7",
            "label": "MOVIE SHARE",
            "value": f"{metrics['movie_share']:.1%}",
            "detail": f"{metrics['movie_count']:,} Movies · {metrics['tv_count']:,} TV Shows",
            "color": "1B998B",
        },
        {
            "range": "N4:R7",
            "label": "BUSIEST ADDITION YEAR",
            "value": str(metrics["top_added_year"]),
            "detail": f"{metrics['top_added_count']:,} titles added",
            "color": "F28E2B",
        },
    ]
    border = Border(
        left=Side(style="thin", color="DCE4EB"),
        right=Side(style="thin", color="DCE4EB"),
        top=Side(style="thin", color="DCE4EB"),
        bottom=Side(style="thin", color="DCE4EB"),
    )
    for card in cards:
        sheet.merge_cells(card["range"])
        start = card["range"].split(":")[0]
        cell = sheet[start]
        cell.value = f"{card['label']}\n{card['value']}\n{card['detail']}"
        cell.font = Font(name="Arial", size=12, bold=True, color=card["color"])
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.fill = PatternFill("solid", fgColor="F2F6FA")
        for row in sheet[card["range"]]:
            for item in row:
                item.border = border
                item.fill = PatternFill("solid", fgColor="F2F6FA")
        start_col = sheet[start].column
        start_row = sheet[start].row
        for row in range(start_row, start_row + 4):
            sheet.row_dimensions[row].height = 23

    placements = [
        ("country", "B9", "B23", "Top 10 Countries by Title Count"),
        ("year", "K9", "K23", "Titles Added Over Time"),
        ("type", "B37", "B51", "Movie and TV Show Share"),
        ("genre", "K37", "K51", "Top 10 Primary Genres"),
        ("rating", "F65", "F79", "Ratings by Content Type"),
    ]
    for key, image_anchor, insight_anchor, title_text in placements:
        image = ExcelImage(str(chart_paths[key]))
        with PILImage.open(chart_paths[key]) as source_image:
            original_width, original_height = source_image.size
        scale = min(520 / original_width, 275 / original_height)
        image.width = original_width * scale
        image.height = original_height * scale
        sheet.add_image(image, image_anchor)
        sheet[insight_anchor] = insights[key]
        sheet[insight_anchor].font = Font(name="Arial", size=9, italic=True, color="40566B")
        sheet[insight_anchor].alignment = Alignment(wrap_text=True, vertical="top")
        sheet.merge_cells(
            start_row=sheet[insight_anchor].row,
            start_column=sheet[insight_anchor].column,
            end_row=sheet[insight_anchor].row + 1,
            end_column=sheet[insight_anchor].column + 7,
        )
    sheet["B84"] = "Full dashboard preview"
    sheet["B84"].font = Font(bold=True, color="17365D")
    preview = ExcelImage(str(preview_path))
    preview.width = 1040
    preview.height = 690
    sheet.add_image(preview, "B85")
    sheet.freeze_panes = "B4"


def write_workbook(
    frame: pd.DataFrame,
    aggregates: dict[str, pd.DataFrame],
    metrics: dict[str, Any],
    insights: dict[str, str],
    chart_paths: dict[str, Path],
    preview_path: Path,
    path: Path,
) -> None:
    workbook = Workbook()
    clean_sheet = workbook.active
    clean_sheet.title = "Cleaned_Data"
    clean_sheet.append(list(frame.columns))
    for row in frame.itertuples(index=False, name=None):
        clean_sheet.append([None if pd.isna(value) else value for value in row])
    table = Table(
        displayName="NetflixCleanedData",
        ref=f"A1:{get_column_letter(clean_sheet.max_column)}{clean_sheet.max_row}",
    )
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    clean_sheet.add_table(table)
    style_data_sheet(clean_sheet)

    chart_sheet = workbook.create_sheet("Chart_Data")
    chart_frame = chart_data_rows(aggregates)
    chart_sheet.append(list(chart_frame.columns))
    for row in chart_frame.itertuples(index=False, name=None):
        chart_sheet.append([None if pd.isna(value) else value for value in row])
    style_data_sheet(chart_sheet)

    dashboard = workbook.create_sheet("Dashboard", 0)
    write_dashboard_sheet(dashboard, metrics, insights, chart_paths, preview_path)
    workbook.active = 0
    workbook.save(path)


def write_guide() -> str:
    return f"""# Chart Selection Guide

**Article:** [{ARTICLE_TITLE}]({ARTICLE_URL})

## Choosing a chart

{GUIDE_NOTE}

This project uses a bar chart for country comparisons, a line chart for the year-added trend, a donut chart for the two-part content share, a horizontal bar chart for genre rankings, and a stacked bar chart to compare rating counts by content type.
"""


def write_summary(
    repo_url: str,
    metrics: dict[str, Any],
    insights: dict[str, str],
) -> str:
    chart_insight_lines = [
        f"1. {insights['country']}",
        f"2. {insights['year']}",
        f"3. {insights['type']}",
        f"4. {insights['genre']}",
        f"5. {insights['rating']}",
    ]
    text = (
        f"This Week 3 project visualizes the Netflix titles dataset already cleaned in Week 1. "
        f"It reuses the repository CSV and does not download additional data or create sample "
        f"records. The Python script reads the available cleaned columns, aggregates every chart "
        f"series dynamically, calculates three dashboard KPIs, and writes the same figures to an "
        f"Excel workbook, high-resolution PNG charts, a combined dashboard preview, and a Word "
        f"report. The workbook keeps a complete Cleaned_Data sheet, a compact Chart_Data sheet, "
        f"and one Dashboard sheet with KPI cards and five embedded chart images. The KPI cards "
        f"show {metrics['total_titles']:,} total titles, a {metrics['movie_share']:.1%} Movie "
        f"share, and {metrics['top_added_year']} as the busiest addition year with "
        f"{metrics['top_added_count']:,} titles. The visuals use different forms for different "
        f"comparisons: bars rank countries, a line follows titles added over time, a donut shows "
        f"the Movie/TV Show share, horizontal bars rank primary genres, and stacked bars compare "
        f"ratings across content types. The country view is led by {metrics['top_country']} "
        f"({metrics['top_country_count']:,}); the busiest year is {metrics['top_added_year']} "
        f"({metrics['top_added_count']:,}); and {metrics['top_genre']} leads genres "
        f"({metrics['top_genre_count']:,}). Each chart includes a clear title, labeled axes when "
        f"applicable, and a concise insight based on its actual grouped values. A chart-selection "
        f"guide links to a Datawrapper article and explains when bar, line, and pie-family charts "
        f"are useful. The report includes the repository metadata, guide, all five chart insights, "
        f"and the complete dashboard image. Rerunning the script regenerates every displayed "
        f"number from the checked-in Week 1 CSV at {repo_url}."
    )
    return text


def add_docx_cell(cell: Any, value: str, bold: bool = False) -> None:
    cell.text = value
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for paragraph in cell.paragraphs:
        paragraph.paragraph_format.space_after = Pt(1)
        for run in paragraph.runs:
            run.font.name = "Arial"
            run.font.size = Pt(8)
            run.bold = bold


def add_metadata(doc: Document, repo_url: str) -> None:
    table = doc.add_table(rows=3, cols=2)
    table.style = "Light Shading Accent 1"
    table.columns[0].width = Inches(1.1)
    table.columns[1].width = Inches(6.2)
    values = [
        ("Repository", repo_url),
        ("Google Sheet", SHEET_PLACEHOLDER),
        ("Chart guide", f"{ARTICLE_TITLE} — {ARTICLE_URL}"),
    ]
    for row, (label, value) in zip(table.rows, values):
        add_docx_cell(row.cells[0], label, bold=True)
        add_docx_cell(row.cells[1], value)


def add_docx_title(doc: Document, title_text: str) -> None:
    title = doc.add_heading(title_text, level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(2)
    for run in title.runs:
        run.font.size = Pt(18)
        run.font.color.rgb = RGBColor(23, 54, 93)


def add_chart_section(
    doc: Document,
    chart_path: Path,
    title: str,
    insight: str,
    width: float = 6.0,
) -> None:
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(1)
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run(title)
    run.bold = True
    run.font.size = Pt(9)
    image = doc.add_paragraph()
    image.alignment = WD_ALIGN_PARAGRAPH.CENTER
    image.paragraph_format.space_after = Pt(0)
    image.add_run().add_picture(str(chart_path), width=Inches(width))
    caption = doc.add_paragraph(insight)
    caption.paragraph_format.space_after = Pt(2)
    for run in caption.runs:
        run.italic = True
        run.font.size = Pt(8)


def write_report(
    repo_url: str,
    metrics: dict[str, Any],
    insights: dict[str, str],
    chart_paths: dict[str, Path],
    dashboard_path: Path,
    output_path: Path,
) -> None:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.36)
    section.bottom_margin = Inches(0.36)
    section.left_margin = Inches(0.52)
    section.right_margin = Inches(0.52)
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(8)
    normal.paragraph_format.space_after = Pt(2)

    add_docx_title(doc, "Week 3 — Visualise the Data")
    add_metadata(doc, repo_url)
    doc.add_heading("Chart selection note", level=2)
    note = doc.add_paragraph(GUIDE_NOTE)
    note.paragraph_format.space_after = Pt(1)
    for run in note.runs:
        run.font.size = Pt(8)
    add_chart_section(
        doc,
        chart_paths["country"],
        "1. Top 10 Countries by Title Count",
        insights["country"],
        width=6.0,
    )
    add_chart_section(
        doc,
        chart_paths["year"],
        "2. Titles Added Over Time",
        insights["year"],
        width=6.0,
    )
    doc.add_page_break()

    doc.add_heading("Chart set and insights", level=1)
    add_chart_section(
        doc,
        chart_paths["type"],
        "3. Movie and TV Show Share",
        insights["type"],
        width=3.6,
    )
    add_chart_section(
        doc,
        chart_paths["genre"],
        "4. Top 10 Primary Genres",
        insights["genre"],
        width=5.8,
    )
    doc.add_page_break()

    add_chart_section(
        doc,
        chart_paths["rating"],
        "5. Ratings by Content Type",
        insights["rating"],
        width=5.8,
    )
    doc.add_heading("Complete dashboard", level=2)
    doc.add_paragraph(
        f"The dashboard combines {metrics['total_titles']:,} titles, "
        f"{metrics['movie_share']:.1%} Movie share, and the busiest addition year "
        f"({metrics['top_added_year']}, {metrics['top_added_count']:,} titles) with all five charts."
    )
    image = doc.add_paragraph()
    image.alignment = WD_ALIGN_PARAGRAPH.CENTER
    image.add_run().add_picture(str(dashboard_path), width=Inches(6.5))
    caption = doc.add_paragraph(
        "Dashboard preview — KPI cards and all five charts, computed from the Week 1 cleaned data."
    )
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in caption.runs:
        run.italic = True
        run.font.size = Pt(8)
    doc.save(output_path)


def build_readme(
    repo_url: str,
    metrics: dict[str, Any],
    insights: dict[str, str],
) -> str:
    return f"""# Week 3 — Visualise the Data

**Repository:** [{repo_url}]({repo_url})

## Overview

This project reuses the Week 1 cleaned Netflix titles CSV without downloading or changing the data. A reproducible Python script computes grouped chart data and dashboard KPIs, then builds an Excel dashboard, five high-DPI PNG charts, a combined dashboard preview, a chart-selection guide, and a Word report.

## Chart selection

**Article:** [{ARTICLE_TITLE}]({ARTICLE_URL})

{GUIDE_NOTE}

## Charts and insights

1. **Top 10 Countries by Title Count — bar:** {insights['country']}
2. **Titles Added Over Time — line:** {insights['year']}
3. **Movie and TV Show Share — donut:** {insights['type']}
4. **Top 10 Primary Genres — horizontal bar:** {insights['genre']}
5. **Ratings by Content Type — stacked bar:** {insights['rating']}

## Run

From the repository root:

```bash
python week-03-data-visualisation/src/visualise_data.py
```
"""


def main() -> None:
    if not INPUT_CSV.is_file():
        raise FileNotFoundError(f"Week 1 cleaned CSV is missing: {INPUT_CSV}")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    CHART_DIR.mkdir(parents=True, exist_ok=True)

    # Keep every CSV value as text so the workbook copy preserves the source cells.
    frame = pd.read_csv(INPUT_CSV, dtype="string", keep_default_na=False)
    require_columns(frame)
    aggregates, metrics = build_aggregates(frame)
    insights = insight_lines(metrics)
    chart_paths = create_chart_files(aggregates, insights)
    dashboard_path = DOCS_DIR / "screenshots" / "dashboard_preview.png"
    dashboard_path.parent.mkdir(parents=True, exist_ok=True)
    create_dashboard_preview(aggregates, metrics, insights, dashboard_path)
    repo_url = repository_url()
    workbook_path = OUTPUT_DIR / "netflix_week3_dashboard.xlsx"
    write_workbook(
        frame,
        aggregates,
        metrics,
        insights,
        chart_paths,
        dashboard_path,
        workbook_path,
    )

    (DOCS_DIR / "chart_selection_guide.md").write_text(
        write_guide(), encoding="utf-8"
    )
    summary = write_summary(repo_url, metrics, insights)
    words = len(re.findall(r"\b[\w'-]+\b", summary))
    if not 220 <= words <= 260:
        raise ValueError(f"Submission summary must contain 220–260 words; found {words}.")
    (DOCS_DIR / "submission_description.txt").write_text(summary + "\n", encoding="utf-8")
    (PROJECT / "README.md").write_text(
        build_readme(repo_url, metrics, insights), encoding="utf-8"
    )
    write_report(
        repo_url,
        metrics,
        insights,
        chart_paths,
        dashboard_path,
        DOCS_DIR / "Week3_Data_Visualisation_Report.docx",
    )
    print(
        f"Generated Week 3 dashboard: {metrics['total_titles']:,} titles, "
        f"Movie share={metrics['movie_share']:.1%}, busiest year="
        f"{metrics['top_added_year']} ({metrics['top_added_count']:,})."
    )
    for chart_key in ("country", "year", "type", "genre", "rating"):
        print(f"{chart_key}: {insights[chart_key]}")


if __name__ == "__main__":
    main()
