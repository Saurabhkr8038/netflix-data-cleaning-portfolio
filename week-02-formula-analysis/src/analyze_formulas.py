#!/usr/bin/env python3
"""Build a formula-driven Week 2 analysis from the Week 1 cleaned CSV."""

from __future__ import annotations

import re
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


ROOT = Path(__file__).resolve().parents[2]
PROJECT = ROOT / "week-02-formula-analysis"
INPUT_CSV = ROOT / "week-01-data-cleaning" / "data" / "cleaned" / "netflix_titles_cleaned.csv"
QUESTIONS_PATH = ROOT / "week-01-data-cleaning" / "docs" / "research_questions.md"
OUTPUT_DIR = PROJECT / "data"
DOCS_DIR = PROJECT / "docs"
SCREENSHOTS_DIR = DOCS_DIR / "screenshots"
SHEET_PLACEHOLDER = "<<PASTE_GOOGLE_SHEET_LINK_HERE>>"
TYPE_LABELS = {"Movie": "Film", "TV Show": "Series"}
AVERAGE_YEAR_THRESHOLD = 2015
NAMESPACE = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
MAIN_NS = NAMESPACE["main"]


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


def excel_column(headers: list[str], name: str) -> str:
    if name not in headers:
        raise ValueError(f"Required cleaned-data column is missing: {name}")
    return get_column_letter(headers.index(name) + 1)


def formula_ref(column: str, final_row: int) -> str:
    return f"'Cleaned_Data'!${column}$2:${column}${final_row}"


def display_number(value: Any) -> str:
    if pd.isna(value):
        return "—"
    if isinstance(value, (int, float)) and float(value).is_integer():
        return f"{int(value):,}"
    if isinstance(value, (int, float)):
        return f"{value:,.2f}"
    return str(value)


def calculate_kpis(frame: pd.DataFrame) -> list[dict[str, Any]]:
    types = frame["type"].astype("string")
    release_year = pd.to_numeric(frame["release_year"], errors="coerce")
    duration_value = pd.to_numeric(frame["duration_value"], errors="coerce")
    duration_unit = frame["duration_unit"].astype("string")
    average_year = float(release_year.mean())
    return [
        {
            "metric": "Total titles",
            "formula": None,
            "value": int(frame["show_id"].count()),
            "format": "#,##0",
            "meaning": "Number of title records in the cleaned dataset.",
        },
        {
            "metric": "Movie titles",
            "formula": None,
            "value": int((types == "Movie").sum()),
            "format": "#,##0",
            "meaning": "Count titles whose type is Movie.",
        },
        {
            "metric": "TV Show titles",
            "formula": None,
            "value": int((types == "TV Show").sum()),
            "format": "#,##0",
            "meaning": "Count titles whose type is TV Show.",
        },
        {
            "metric": "Average release year",
            "formula": None,
            "value": average_year,
            "format": "0.00",
            "meaning": "Arithmetic mean of release_year across available records.",
        },
        {
            "metric": "Total duration values",
            "formula": None,
            "value": float(duration_value.sum()),
            "format": "#,##0",
            "meaning": "Sum of all numeric duration_value entries (minutes and seasons).",
        },
        {
            "metric": "Movie runtime (minutes)",
            "formula": None,
            "value": float(duration_value[duration_unit == "minutes"].sum()),
            "format": "#,##0",
            "meaning": "Sum duration_value where duration_unit is minutes.",
        },
        {
            "metric": "Latest release year",
            "formula": None,
            "value": int(release_year.max()),
            "format": "0",
            "meaning": "Maximum non-null release_year.",
        },
        {
            "metric": "Earliest release year",
            "formula": None,
            "value": int(release_year.min()),
            "format": "0",
            "meaning": "Minimum non-null release_year.",
        },
        {
            "metric": "Movie lookup label",
            "formula": None,
            "value": TYPE_LABELS["Movie"],
            "format": "General",
            "meaning": "VLOOKUP maps Movie to its helper-table label.",
        },
        {
            "metric": "Average release-era label",
            "formula": None,
            "value": "Recent" if average_year >= AVERAGE_YEAR_THRESHOLD else "Older",
            "format": "General",
            "meaning": f"IF labels the average as Recent at or above {AVERAGE_YEAR_THRESHOLD}; otherwise Older.",
        },
    ]


def build_formula_specs(
    headers: list[str], final_row: int, kpis: list[dict[str, Any]]
) -> list[dict[str, Any]]:
    type_ref = formula_ref(excel_column(headers, "type"), final_row)
    year_ref = formula_ref(excel_column(headers, "release_year"), final_row)
    duration_ref = formula_ref(excel_column(headers, "duration_value"), final_row)
    unit_ref = formula_ref(excel_column(headers, "duration_unit"), final_row)
    id_ref = formula_ref(excel_column(headers, "show_id"), final_row)
    formulas = [
        f"=COUNTA({id_ref})",
        f'=COUNTIF({type_ref},"Movie")',
        f'=COUNTIF({type_ref},"TV Show")',
        f"=AVERAGE({year_ref})",
        f"=SUM({duration_ref})",
        f'=SUMIF({unit_ref},"minutes",{duration_ref})',
        f"=MAX({year_ref})",
        f"=MIN({year_ref})",
        '=VLOOKUP("Movie",$F$2:$G$3,2,FALSE)',
        f'=IF(AVERAGE({year_ref})>={AVERAGE_YEAR_THRESHOLD},"Recent","Older")',
    ]
    for spec, formula in zip(kpis, formulas):
        spec["formula"] = formula
    return formulas


def formula_audit_entry(
    audit: list[dict[str, Any]],
    sheet: str,
    cell: str,
    formula: str,
    value: Any,
) -> None:
    audit.append(
        {
            "sheet": sheet,
            "cell": cell,
            "formula": formula,
            "value": value,
        }
    )


def write_formula_text(cell: Any, formula: str) -> None:
    cell.value = formula
    cell.data_type = "s"


def style_sheet(sheet: Any) -> None:
    header_fill = PatternFill("solid", fgColor="17365D")
    header_font = Font(color="FFFFFF", bold=True)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[1].height = 30
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for column_cells in sheet.columns:
        width = max(
            (len(str(cell.value)) if cell.value is not None else 0)
            for cell in column_cells
        )
        sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = min(
            max(width + 2, 12), 46
        )
    sheet.sheet_view.showGridLines = False


def write_pivot_table(
    workbook: Workbook,
    sheet_name: str,
    frame: pd.DataFrame,
    category_column: str,
    labels: list[Any],
    audit: list[dict[str, Any]],
    is_year_pivot: bool,
) -> pd.DataFrame:
    sheet = workbook.create_sheet(sheet_name)
    if is_year_pivot:
        headers = ["Year added", "Movie titles", "TV Show titles", "Total titles"]
    else:
        headers = [
            "Primary genre",
            "Movie titles",
            "TV Show titles",
            "Total titles",
            "Movie minutes",
            "TV Show seasons",
        ]
    sheet.append(headers)

    source_headers = list(frame.columns)
    final_row = len(frame) + 1
    type_ref = formula_ref(excel_column(source_headers, "type"), final_row)
    category_ref = formula_ref(excel_column(source_headers, category_column), final_row)
    duration_ref = formula_ref(excel_column(source_headers, "duration_value"), final_row)
    unit_ref = formula_ref(excel_column(source_headers, "duration_unit"), final_row)
    type_col = frame["type"].astype("string")
    category_series = frame[category_column]
    duration = pd.to_numeric(frame["duration_value"], errors="coerce")
    unit_series = frame["duration_unit"].astype("string")
    result_rows = []

    first_data_row = 2
    for label in labels:
        excel_row = sheet.max_row + 1
        sheet.cell(excel_row, 1, label)
        criteria = '""' if label == "Unknown" and is_year_pivot else f"$A{excel_row}"
        category_criterion_range = category_ref
        movie_formula = (
            f'=COUNTIFS({category_criterion_range},{criteria},{type_ref},"Movie")'
        )
        tv_formula = (
            f'=COUNTIFS({category_criterion_range},{criteria},{type_ref},"TV Show")'
        )
        movie_mask = (category_series.isna() | category_series.eq("")) if criteria == '""' else category_series.eq(label)
        movie_count = int((movie_mask & type_col.eq("Movie")).sum())
        tv_count = int((movie_mask & type_col.eq("TV Show")).sum())
        movie_cell = f"B{excel_row}"
        tv_cell = f"C{excel_row}"
        sheet[movie_cell] = movie_formula
        sheet[tv_cell] = tv_formula
        audit.append(
            {
                "sheet": sheet_name,
                "cell": movie_cell,
                "formula": movie_formula,
                "value": movie_count,
            }
        )
        audit.append(
            {
                "sheet": sheet_name,
                "cell": tv_cell,
                "formula": tv_formula,
                "value": tv_count,
            }
        )
        total_formula = f"=SUM(B{excel_row}:C{excel_row})"
        total = movie_count + tv_count
        sheet[f"D{excel_row}"] = total_formula
        audit.append(
            {
                "sheet": sheet_name,
                "cell": f"D{excel_row}",
                "formula": total_formula,
                "value": total,
            }
        )
        values: dict[str, Any] = {
            "category": label,
            "movie_titles": movie_count,
            "tv_show_titles": tv_count,
            "total_titles": total,
        }
        if not is_year_pivot:
            movie_minutes_formula = (
                f'=SUMIFS({duration_ref},{category_ref},{criteria},'
                f'{type_ref},"Movie",{unit_ref},"minutes")'
            )
            tv_seasons_formula = (
                f'=SUMIFS({duration_ref},{category_ref},{criteria},'
                f'{type_ref},"TV Show",{unit_ref},"seasons")'
            )
            movie_minutes = int(
                duration[
                    movie_mask
                    & type_col.eq("Movie")
                    & unit_series.eq("minutes")
                ]
                .sum()
            )
            tv_seasons = int(
                duration[
                    movie_mask
                    & type_col.eq("TV Show")
                    & unit_series.eq("seasons")
                ]
                .sum()
            )
            sheet[f"E{excel_row}"] = movie_minutes_formula
            sheet[f"F{excel_row}"] = tv_seasons_formula
            audit.extend(
                [
                    {
                        "sheet": sheet_name,
                        "cell": f"E{excel_row}",
                        "formula": movie_minutes_formula,
                        "value": movie_minutes,
                    },
                    {
                        "sheet": sheet_name,
                        "cell": f"F{excel_row}",
                        "formula": tv_seasons_formula,
                        "value": tv_seasons,
                    },
                ]
            )
            values["movie_minutes"] = movie_minutes
            values["tv_show_seasons"] = tv_seasons
        result_rows.append(values)

    end_data_row = sheet.max_row
    total_row = end_data_row + 1
    sheet.cell(total_row, 1, "Grand Total")
    total_columns = range(2, 5 if is_year_pivot else 7)
    calculated_frame = pd.DataFrame(result_rows)
    for column_index in total_columns:
        letter = get_column_letter(column_index)
        formula = f"=SUM({letter}{first_data_row}:{letter}{end_data_row})"
        sheet.cell(total_row, column_index, formula)
        result_name = {
            2: "movie_titles",
            3: "tv_show_titles",
            4: "total_titles",
            5: "movie_minutes",
            6: "tv_show_seasons",
        }[column_index]
        result = int(calculated_frame[result_name].sum())
        audit.append(
            {
                "sheet": sheet_name,
                "cell": f"{letter}{total_row}",
                "formula": formula,
                "value": result,
            }
        )

    for cell in sheet[total_row]:
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
        cell.font = Font(bold=True, color="17365D")
    for row in sheet.iter_rows(min_row=2, min_col=2):
        for cell in row:
            cell.number_format = "#,##0"
    style_sheet(sheet)
    # Keep formula-table cell styles after global header styling.
    sheet.freeze_panes = "A2"
    return calculated_frame


def patch_formula_caches(path: Path, audit: list[dict[str, Any]]) -> None:
    """Write cached formula results so non-calculating viewers show evaluated values."""
    sheet_ids = {
        "Formula_Analysis": "xl/worksheets/sheet2.xml",
        "Pivot_Summary_1": "xl/worksheets/sheet3.xml",
        "Pivot_Summary_2": "xl/worksheets/sheet4.xml",
    }
    caches: dict[str, dict[str, Any]] = {}
    for item in audit:
        xml_path = sheet_ids[item["sheet"]]
        caches.setdefault(xml_path, {})[item["cell"]] = item["value"]

    with tempfile.NamedTemporaryFile(suffix=".xlsx", dir=path.parent, delete=False) as temp:
        temp_path = Path(temp.name)
    try:
        with zipfile.ZipFile(path, "r") as source, zipfile.ZipFile(
            temp_path, "w", zipfile.ZIP_DEFLATED
        ) as target:
            for info in source.infolist():
                contents = source.read(info.filename)
                if info.filename in caches:
                    root = ET.fromstring(contents)
                    for cell in root.findall(".//main:c", NAMESPACE):
                        address = cell.attrib.get("r")
                        if address not in caches[info.filename]:
                            continue
                        value = caches[info.filename][address]
                        value_node = cell.find("main:v", NAMESPACE)
                        if value_node is None:
                            value_node = ET.SubElement(cell, f"{{{MAIN_NS}}}v")
                        if isinstance(value, str):
                            cell.attrib["t"] = "str"
                            value_node.text = value
                        else:
                            cell.attrib.pop("t", None)
                            value_node.text = str(int(value) if float(value).is_integer() else value)
                    contents = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                target.writestr(info, contents)
        temp_path.replace(path)
    finally:
        if temp_path.exists():
            temp_path.unlink()


def build_year_summary(frame: pd.DataFrame) -> pd.DataFrame:
    source = frame.copy()
    source["year_added"] = pd.to_numeric(source["year_added"], errors="coerce")
    grouped = (
        source.groupby(["year_added", "type"], dropna=False)
        .size()
        .unstack(fill_value=0)
    )
    years = sorted(source["year_added"].dropna().astype(int).unique().tolist())
    if source["year_added"].isna().any():
        years.append("Unknown")
    return write_pivot_rows(years, grouped, source, "year_added")


def write_pivot_rows(
    labels: list[Any], grouped: pd.DataFrame, source: pd.DataFrame, category_column: str
) -> pd.DataFrame:
    rows = []
    for label in labels:
        if label == "Unknown":
            mask = source[category_column].isna() | source[category_column].eq("")
        else:
            series = pd.to_numeric(source[category_column], errors="coerce") if category_column == "year_added" else source[category_column]
            mask = series.eq(label)
        movie_count = int((mask & source["type"].eq("Movie")).sum())
        tv_count = int((mask & source["type"].eq("TV Show")).sum())
        rows.append(
            {
                "category": label,
                "movie_titles": movie_count,
                "tv_show_titles": tv_count,
                "total_titles": movie_count + tv_count,
            }
        )
    return pd.DataFrame(rows)


def summary_answers(
    frame: pd.DataFrame,
    year_summary: pd.DataFrame,
    genre_summary: pd.DataFrame,
) -> dict[str, Any]:
    known_years = year_summary[year_summary["category"] != "Unknown"]
    peak_year = known_years.loc[known_years["total_titles"].idxmax()]
    top_genre = genre_summary.sort_values(
        ["total_titles", "category"], ascending=[False, True]
    ).iloc[0]
    movie_top = genre_summary.sort_values(
        ["movie_titles", "category"], ascending=[False, True]
    ).iloc[0]
    tv_top = genre_summary.sort_values(
        ["tv_show_titles", "category"], ascending=[False, True]
    ).iloc[0]
    return {
        "peak_year": int(peak_year["category"]),
        "peak_year_total": int(peak_year["total_titles"]),
        "peak_year_movies": int(peak_year["movie_titles"]),
        "peak_year_tv": int(peak_year["tv_show_titles"]),
        "known_year_count": int(len(known_years)),
        "missing_year_count": int(
            frame["year_added"].isna().sum()
        ),
        "top_genre": str(top_genre["category"]),
        "top_genre_total": int(top_genre["total_titles"]),
        "top_genre_movies": int(top_genre["movie_titles"]),
        "top_genre_tv": int(top_genre["tv_show_titles"]),
        "movie_top_genre": str(movie_top["category"]),
        "movie_top_genre_count": int(movie_top["movie_titles"]),
        "tv_top_genre": str(tv_top["category"]),
        "tv_top_genre_count": int(tv_top["tv_show_titles"]),
        "movie_total": int(frame["type"].eq("Movie").sum()),
        "tv_total": int(frame["type"].eq("TV Show").sum()),
        "all_titles": int(len(frame)),
    }


def make_formula_preview(kpis: list[dict[str, Any]], path: Path) -> None:
    display = pd.DataFrame(
        [
            {
                "Metric": item["metric"],
                "Live Excel formula": item["formula"],
                "Calculated value": display_number(item["value"]),
            }
            for item in kpis
        ]
    )
    fig, axis = plt.subplots(figsize=(16, 8))
    fig.patch.set_facecolor("#FFFFFF")
    axis.axis("off")
    axis.set_title(
        "Formula Analysis — live Excel formulas and calculated values",
        loc="left",
        fontsize=17,
        fontweight="bold",
        color="#17365D",
        pad=18,
    )
    table = axis.table(
        cellText=display.values.tolist(),
        colLabels=display.columns.tolist(),
        cellLoc="left",
        colLoc="left",
        loc="upper left",
        bbox=[0, 0.08, 1, 0.82],
        colWidths=[0.24, 0.56, 0.20],
    )
    table.auto_set_font_size(False)
    table.set_fontsize(8)
    for (row, _), cell in table.get_celld().items():
        cell.set_edgecolor("#D5DFE8")
        if row == 0:
            cell.set_facecolor("#17365D")
            cell.set_text_props(color="white", weight="bold")
            cell.set_height(0.10)
        else:
            cell.set_facecolor("#EDF3F8" if row % 2 == 0 else "#FFFFFF")
            cell.set_height(0.082)
    axis.text(
        0,
        0.015,
        "Formula results are computed dynamically from the Week 1 cleaned CSV.",
        transform=axis.transAxes,
        fontsize=9,
        color="#4F5B66",
    )
    fig.savefig(path, dpi=170, bbox_inches="tight")
    plt.close(fig)


def make_pivot_preview(
    year_summary: pd.DataFrame, genre_summary: pd.DataFrame, path: Path
) -> None:
    fig, axes = plt.subplots(
        nrows=2, ncols=1, figsize=(16, 14), gridspec_kw={"height_ratios": [1, 2.2]}
    )
    fig.patch.set_facecolor("#FFFFFF")

    def draw(axis: Any, frame: pd.DataFrame, title: str, columns: list[str]) -> None:
        axis.axis("off")
        axis.set_title(title, loc="left", fontsize=15, fontweight="bold", color="#17365D", pad=10)
        shown = frame[columns].copy()
        for column in shown.columns[1:]:
            shown[column] = shown[column].map(display_number)
        table = axis.table(
            cellText=shown.values.tolist(),
            colLabels=shown.columns.tolist(),
            cellLoc="left",
            colLoc="left",
            loc="upper left",
            bbox=[0, 0, 1, 0.88],
        )
        table.auto_set_font_size(False)
        table.set_fontsize(7 if len(shown) > 18 else 8)
        for (row, _), cell in table.get_celld().items():
            cell.set_edgecolor("#D5DFE8")
            if row == 0:
                cell.set_facecolor("#17365D")
                cell.set_text_props(color="white", weight="bold")
            elif row == len(shown):
                cell.set_facecolor("#D9EAF7")
                cell.set_text_props(weight="bold")
            else:
                cell.set_facecolor("#EDF3F8" if row % 2 == 0 else "#FFFFFF")

    draw(
        axes[0],
        year_summary,
        "Pivot Summary 1 — Titles added by year and type",
        ["category", "movie_titles", "tv_show_titles", "total_titles"],
    )
    draw(
        axes[1],
        genre_summary,
        "Pivot Summary 2 — Primary genre by type and duration",
        [
            "category",
            "movie_titles",
            "tv_show_titles",
            "total_titles",
            "movie_minutes",
            "tv_show_seasons",
        ],
    )
    fig.tight_layout(h_pad=2.2)
    fig.savefig(path, dpi=170, bbox_inches="tight")
    plt.close(fig)


def build_summary_markdown(
    kpis: list[dict[str, Any]],
    audit: list[dict[str, Any]],
    answers: dict[str, Any],
    repo_url: str,
) -> str:
    pivot_audit = [
        item for item in audit if item["sheet"] != "Formula_Analysis"
    ]
    lines = [
        "# Formula and Pivot Summary",
        "",
        f"Repository: [{repo_url}]({repo_url})",
        "",
        "All figures are calculated at runtime from the Week 1 cleaned CSV. The workbook stores live Excel formulas; the values below are computed from the same input columns with Python and are also written as formula caches for non-calculating workbook previews.",
        "",
        "## KPI formulas",
        "",
        "| Metric | Excel formula syntax | Evaluated value |",
        "|---|---|---:|",
    ]
    for item in kpis:
        formula = item["formula"].replace("|", "\\|")
        value = display_number(item["value"]).replace("|", "\\|")
        lines.append(f"| {item['metric']} | `{formula}` | {value} |")
    lines.extend(
        [
            "",
            "## Pivot formula audit",
            "",
            f"The two dynamic summary tabs contain **{len(pivot_audit)}** additional formulas. Every individual cell formula and evaluated result is recorded below.",
            "",
            "| Sheet | Cell | Excel formula syntax | Evaluated value |",
            "|---|---|---|---:|",
        ]
    )
    for item in pivot_audit:
        formula = item["formula"].replace("|", "\\|")
        value = display_number(item["value"]).replace("|", "\\|")
        lines.append(
            f"| `{item['sheet']}` | `{item['cell']}` | `{formula}` | {value} |"
        )
    lines.extend(
               [
            "",
            "## Answers to Week 1 research questions",
            "",
            "### 1. How does the number of titles added change by year, and which years show the largest additions?",
            "",
            f"The largest addition year is **{answers['peak_year']}**, with **{answers['peak_year_total']:,}** titles: **{answers['peak_year_movies']:,} Movies** and **{answers['peak_year_tv']:,} TV Shows**. The workbook compares both types across **{answers['known_year_count']}** years with a known addition year. **{answers['missing_year_count']:,}** titles have no addition year and appear in the Unknown row.",
            "",
            "### 2. Which primary genres appear most often, and how do they vary by type?",
            "",
            f"Overall, **{answers['top_genre']}** is the most common primary genre, with **{answers['top_genre_total']:,}** titles (**{answers['top_genre_movies']:,} Movies** and **{answers['top_genre_tv']:,} TV Shows**). The leading Movie genre is **{answers['movie_top_genre']}** with **{answers['movie_top_genre_count']:,}** Movies; the leading TV Show genre is **{answers['tv_top_genre']}** with **{answers['tv_top_genre_count']:,}** TV Shows.",
            "",
            "Pivot summaries also include duration totals: Movie minutes and TV Show seasons. Formula syntax uses dynamic ranges based on the observed CSV row count and detected column positions.",
        ]
    )
    return "\n".join(lines) + "\n"


def build_submission_description(
    answers: dict[str, Any], kpis: list[dict[str, Any]], repo_url: str
) -> str:
    movie_count = next(item["value"] for item in kpis if item["metric"] == "Movie titles")
    tv_count = next(item["value"] for item in kpis if item["metric"] == "TV Show titles")
    average_year = next(item["value"] for item in kpis if item["metric"] == "Average release year")
    text = (
        f"This Week 2 project analyses the Week 1 cleaned Netflix titles dataset using spreadsheet "
        f"formulas. It reuses the checked-in cleaned CSV and does not download or alter the source. "
        f"The analysis script detects the input columns dynamically, builds a workbook with the "
        f"full cleaned dataset, and inserts live Excel formulas with calculated values. The KPI "
        f"table demonstrates COUNTA, COUNTIF, SUM, SUMIF, AVERAGE, MAX, MIN, VLOOKUP, and IF. "
        f"Formula ranges adjust to the actual record count. Two pivot-style tabs use COUNTIFS "
        f"and SUMIFS to compare title additions "
        f"and genre mix across Movie and TV Show types. Their totals cover the complete dataset "
        f"with missing addition years in an Unknown group. The analysis contains "
        f"{answers['all_titles']:,} titles: {movie_count:,} Movies and {tv_count:,} TV Shows. "
        f"The mean release year is {average_year:.2f}. The highest known title-addition year is "
        f"{answers['peak_year']}, with {answers['peak_year_total']:,} titles. {answers['top_genre']} "
        f"is the most common primary genre overall at {answers['top_genre_total']:,} titles. "
        f"Movies lead in {answers['movie_top_genre']} with {answers['movie_top_genre_count']:,}; "
        f"TV Shows lead in {answers['tv_top_genre']} with {answers['tv_top_genre_count']:,}. "
        f"A formula audit lists every cell formula and calculated value. Visual previews show the KPI formulas and "
        f"both pivot-style tables, while the Word report provides concise answers to the chosen "
        f"research questions. All figures in the documentation, screenshots, and report are "
        f"computed from the same Week 1 CSV at run time. The project is reproducible with the "
        f"repository requirements and script at {repo_url}."
    )
    return text


def add_cell_text(cell: Any, text: str, bold: bool = False) -> None:
    cell.text = str(text)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for paragraph in cell.paragraphs:
        paragraph.paragraph_format.space_after = Pt(1)
        for run in paragraph.runs:
            run.font.name = "Arial"
            run.font.size = Pt(7.5)
            run.bold = bold


def add_metadata_table(doc: Document, repo_url: str) -> None:
    table = doc.add_table(rows=2, cols=2)
    table.style = "Light Shading Accent 1"
    table.columns[0].width = Inches(1.05)
    table.columns[1].width = Inches(6.2)
    for row, values in zip(
        table.rows,
        [
            ("Repository", repo_url),
            ("Google Sheet", SHEET_PLACEHOLDER),
        ],
    ):
        add_cell_text(row.cells[0], values[0], bold=True)
        add_cell_text(row.cells[1], values[1])


def write_report(
    repo_url: str,
    kpis: list[dict[str, Any]],
    answers: dict[str, Any],
    formula_png: Path,
    pivot_png: Path,
    path: Path,
) -> None:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.4)
    section.bottom_margin = Inches(0.4)
    section.left_margin = Inches(0.55)
    section.right_margin = Inches(0.55)
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(8)
    style.paragraph_format.space_after = Pt(2)

    title = doc.add_heading("Week 2 — Analyse with Formulas", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(3)
    for run in title.runs:
        run.font.size = Pt(18)
        run.font.color.rgb = RGBColor(23, 54, 93)
    add_metadata_table(doc, repo_url)
    doc.add_paragraph(
        f"Input: Week 1 cleaned Netflix titles CSV. {answers['all_titles']:,} titles "
        f"({answers['movie_total']:,} Movies; {answers['tv_total']:,} TV Shows). "
        "Excel formulas recalculate the KPIs and category summaries from detected columns."
    )

    doc.add_heading("Formula table", level=2)
    table = doc.add_table(rows=1, cols=3)
    table.style = "Light Shading Accent 1"
    for cell, label in zip(
        table.rows[0].cells, ("KPI / Excel function", "Formula syntax", "Value")
    ):
        add_cell_text(cell, label, bold=True)
    for item in kpis:
        row = table.add_row()
        function = re.search(r"=([A-Z]+)\(", item["formula"])
        label = f"{item['metric']} ({function.group(1) if function else 'formula'})"
        for cell, value in zip(
            row.cells,
            (label, item["formula"], display_number(item["value"])),
        ):
            add_cell_text(cell, value)
    doc.add_paragraph(
        "The workbook also uses COUNTIFS, SUMIFS, and SUM totals in both pivot-style tabs."
    )
    image_para = doc.add_paragraph()
    image_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    image_para.add_run().add_picture(str(formula_png), width=Inches(7.15))
    caption = doc.add_paragraph("Formula preview — live expressions and their evaluated values")
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption.paragraph_format.space_after = Pt(0)
    for run in caption.runs:
        run.italic = True
        run.font.size = Pt(7)

    doc.add_page_break()
    doc.add_heading("Pivot summaries and answers", level=1)
    image_para = doc.add_paragraph()
    image_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    image_para.add_run().add_picture(str(pivot_png), width=Inches(7.25))
    caption = doc.add_paragraph(
        "Pivot preview — additions by year/type and primary genre/type, with duration totals"
    )
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption.paragraph_format.space_after = Pt(3)
    for run in caption.runs:
        run.italic = True
        run.font.size = Pt(7)

    doc.add_heading("Simple-sentence answers", level=2)
    doc.add_paragraph(
        f"1. The most titles were added in {answers['peak_year']}: "
        f"{answers['peak_year_total']:,} total, including {answers['peak_year_movies']:,} "
        f"Movies and {answers['peak_year_tv']:,} TV Shows. There are "
        f"{answers['known_year_count']} years with known dates and "
        f"{answers['missing_year_count']:,} titles with an unknown addition year."
    )
    doc.add_paragraph(
        f"2. {answers['top_genre']} is the most common primary genre overall with "
        f"{answers['top_genre_total']:,} titles. It includes {answers['top_genre_movies']:,} "
        f"Movies and {answers['top_genre_tv']:,} TV Shows. The top Movie genre is "
        f"{answers['movie_top_genre']} ({answers['movie_top_genre_count']:,}); the top TV Show "
        f"genre is {answers['tv_top_genre']} ({answers['tv_top_genre_count']:,})."
    )
    doc.save(path)


def write_workbook(
    frame: pd.DataFrame,
    kpis: list[dict[str, Any]],
    formulas: list[str],
    audit: list[dict[str, Any]],
    year_summary: pd.DataFrame,
    genre_summary: pd.DataFrame,
    output_path: Path,
) -> None:
    workbook = Workbook()
    clean_sheet = workbook.active
    clean_sheet.title = "Cleaned_Data"
    clean_sheet.append(list(frame.columns))
    for row in frame.itertuples(index=False, name=None):
        clean_sheet.append(
            [
                None if pd.isna(value) else value
                for value in row
            ]
        )
    if clean_sheet.max_row > 1:
        table = Table(
            displayName="CleanedNetflixData",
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
    style_sheet(clean_sheet)

    analysis = workbook.create_sheet("Formula_Analysis")
    analysis.append(["Metric", "Excel formula syntax", "Calculated value"])
    for index, (item, formula) in enumerate(zip(kpis, formulas), start=2):
        analysis.cell(index, 1, item["metric"])
        write_formula_text(analysis.cell(index, 2), formula)
        analysis.cell(index, 3, formula)
        analysis.cell(index, 3).number_format = item["format"]
        formula_audit_entry(audit, "Formula_Analysis", f"C{index}", formula, item["value"])
    analysis["F1"] = "Type key"
    analysis["G1"] = "Label"
    for index, (key, value) in enumerate(TYPE_LABELS.items(), start=2):
        analysis.cell(index, 6, key)
        analysis.cell(index, 7, value)
    for cell in analysis[1]:
        cell.fill = PatternFill("solid", fgColor="17365D")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for cell in analysis[1][5:7]:
        cell.fill = PatternFill("solid", fgColor="38709C")
        cell.font = Font(color="FFFFFF", bold=True)
    analysis.freeze_panes = "A2"
    analysis.auto_filter.ref = f"A1:C{len(kpis) + 1}"
    analysis.sheet_view.showGridLines = False
    widths = {"A": 30, "B": 85, "C": 24, "F": 18, "G": 18}
    for column, width in widths.items():
        analysis.column_dimensions[column].width = width

    write_pivot_table(
        workbook,
        "Pivot_Summary_1",
        frame,
        "year_added",
        year_summary["category"].tolist(),
        audit,
        True,
    )
    write_pivot_table(
        workbook,
        "Pivot_Summary_2",
        frame,
        "primary_genre",
        genre_summary["category"].tolist(),
        audit,
        False,
    )
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.calculation.calcMode = "auto"
    workbook.save(output_path)
    patch_formula_caches(output_path, audit)


def build_readme(repo_url: str, answers: dict[str, Any]) -> str:
    return f"""# Week 2 — Analyse with Formulas

**Repository:** [{repo_url}]({repo_url})

## Overview

This project reuses `week-01-data-cleaning/data/cleaned/netflix_titles_cleaned.csv` and the Week 1 research questions. It creates a formula-driven Excel workbook, a per-cell formula audit with dynamically evaluated values, two visual previews, and a Word report. The workbook copies the source CSV data into `Cleaned_Data` and does not download or modify it.

## Formulas used

The KPI table uses `COUNTA`, `COUNTIF`, `SUM`, `SUMIF`, `AVERAGE`, `MAX`, `MIN`, `VLOOKUP`, and `IF`. Both pivot-style sheets use live `COUNTIFS`, `SUMIFS`, and `SUM` formulas with ranges and category rows derived from the source data.

## Week 1 questions answered

1. **How does the number of titles added change by year, and which years show the largest additions?** The peak known year is **{answers['peak_year']}** with **{answers['peak_year_total']:,}** titles.
2. **Which primary genres appear most often, and how do they vary by type?** The leading overall genre is **{answers['top_genre']}** with **{answers['top_genre_total']:,}** titles.

See `docs/formula_and_pivot_summary.md` for exact answers and the full formula audit.

## Run

From the repository root:

```bash
python week-02-formula-analysis/src/analyze_formulas.py
```
"""


def main() -> None:
    if not INPUT_CSV.is_file():
        raise FileNotFoundError(f"Week 1 cleaned CSV is missing: {INPUT_CSV}")
    if not QUESTIONS_PATH.is_file():
        raise FileNotFoundError(f"Week 1 research questions are missing: {QUESTIONS_PATH}")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    SCREENSHOTS_DIR.mkdir(parents=True, exist_ok=True)

    frame = pd.read_csv(INPUT_CSV)
    headers = list(frame.columns)
    required = [
        "show_id",
        "type",
        "release_year",
        "year_added",
        "duration_value",
        "duration_unit",
        "primary_genre",
    ]
    missing = [column for column in required if column not in headers]
    if missing:
        raise ValueError(f"Week 1 cleaned CSV is missing required columns: {missing}")
    if len(frame) == 0:
        raise ValueError("Week 1 cleaned CSV contains no data rows.")

    # Validate that the selected questions are present in the Week 1 question file.
    questions_text = QUESTIONS_PATH.read_text(encoding="utf-8")
    question_one = (
        "How does the number of titles added change by year, and which years show the largest additions?"
    )
    question_two = (
        "Which primary genres appear most often, and how do they vary by type?"
    )
    if question_one not in questions_text or question_two not in questions_text:
        raise ValueError("The chosen Week 1 questions were not found in research_questions.md.")

    kpis = calculate_kpis(frame)
    final_row = len(frame) + 1
    formulas = build_formula_specs(headers, final_row, kpis)
    year_summary = build_year_summary(frame)
    genre_counts = (
        frame.groupby(["primary_genre", "type"], dropna=False)
        .size()
        .unstack(fill_value=0)
    )
    genre_labels = sorted(frame["primary_genre"].dropna().unique().tolist())
    genre_summary = write_pivot_rows(
        genre_labels, genre_counts, frame, "primary_genre"
    )
    genre_summary["movie_minutes"] = 0
    genre_summary["tv_show_seasons"] = 0
    for index, row in genre_summary.iterrows():
        mask = frame["primary_genre"].eq(row["category"])
        durations = pd.to_numeric(frame["duration_value"], errors="coerce")
        genre_summary.loc[index, "movie_minutes"] = int(
            durations[
                mask
                & frame["type"].eq("Movie")
                & frame["duration_unit"].eq("minutes")
            ].sum()
        )
        genre_summary.loc[index, "tv_show_seasons"] = int(
            durations[
                mask
                & frame["type"].eq("TV Show")
                & frame["duration_unit"].eq("seasons")
            ].sum()
        )
    genre_summary = genre_summary.sort_values(
        ["total_titles", "category"], ascending=[False, True]
    ).reset_index(drop=True)
    # Sort year rows chronologically; include an Unknown row for missing year_added.
    year_summary = year_summary.sort_values(
        "category", key=lambda values: values.map(lambda value: 9999 if value == "Unknown" else int(value))
    ).reset_index(drop=True)
    answers = summary_answers(frame, year_summary, genre_summary)
    audit: list[dict[str, Any]] = []
    formula_png = SCREENSHOTS_DIR / "formulas_preview.png"
    pivot_png = SCREENSHOTS_DIR / "pivot_tables_preview.png"
    workbook_path = OUTPUT_DIR / "netflix_week2_analysis.xlsx"
    make_formula_preview(kpis, formula_png)
    make_pivot_preview(year_summary, genre_summary, pivot_png)
    write_workbook(
        frame,
        kpis,
        formulas,
        audit,
        year_summary,
        genre_summary,
        workbook_path,
    )
    repo_url = repository_url()
    summary_markdown = build_summary_markdown(kpis, audit, answers, repo_url)
    (DOCS_DIR / "formula_and_pivot_summary.md").write_text(
        summary_markdown, encoding="utf-8"
    )
    submission = build_submission_description(answers, kpis, repo_url)
    word_count = len(re.findall(r"\b[\w'-]+\b", submission))
    if not 220 <= word_count <= 260:
        raise ValueError(f"Submission summary must contain 220–260 words; found {word_count}.")
    (DOCS_DIR / "submission_description.txt").write_text(
        submission + "\n", encoding="utf-8"
    )
    (PROJECT / "README.md").write_text(build_readme(repo_url, answers), encoding="utf-8")
    write_report(
        repo_url,
        kpis,
        answers,
        formula_png,
        pivot_png,
        DOCS_DIR / "Week2_Formula_Analysis_Report.docx",
    )
    print(
        f"Generated Week 2 analysis: rows={len(frame):,}, columns={len(headers)}, "
        f"formulas={len(audit)}, submission_words={word_count}, "
        f"peak_year={answers['peak_year']} ({answers['peak_year_total']:,}), "
        f"leading_genre={answers['top_genre']} ({answers['top_genre_total']:,})."
    )


if __name__ == "__main__":
    main()
