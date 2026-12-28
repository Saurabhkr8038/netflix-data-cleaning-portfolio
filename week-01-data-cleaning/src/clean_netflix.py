#!/usr/bin/env python3
"""Clean the Netflix titles dataset and generate Week 1 portfolio deliverables."""

from __future__ import annotations

import re
import subprocess
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[2]
PROJECT = ROOT / "week-01-data-cleaning"
RAW_PATH = PROJECT / "data" / "raw" / "netflix_titles.csv"
CLEAN_DIR = PROJECT / "data" / "cleaned"
DOCS_DIR = PROJECT / "docs"
SCREENSHOTS_DIR = DOCS_DIR / "screenshots"
KAGGLE_URL = "https://www.kaggle.com/datasets/shivamb/netflix-shows"
MIRROR_URL = (
    "https://raw.githubusercontent.com/prasertcbs/basic-dataset/"
    "384e197da3c6a623cfee28836872ead4273169ae/netflix_titles.csv"
)
SHEET_PLACEHOLDER = "<<PASTE_GOOGLE_SHEET_LINK_HERE>>"
EXPECTED_COLUMNS = [
    "show_id",
    "type",
    "title",
    "director",
    "cast",
    "country",
    "date_added",
    "release_year",
    "rating",
    "duration",
    "listed_in",
    "description",
]
CATEGORICAL_COLUMNS = [
    "type",
    "title",
    "director",
    "cast",
    "country",
    "rating",
    "listed_in",
    "description",
]
QUESTIONS = [
    (
        "How does the number of titles added change by year, and which years show "
        "the largest additions?",
        "year_added",
    ),
    (
        "How do Movie and TV Show counts compare across release years?",
        "type, release_year",
    ),
    (
        "Which primary genres appear most often, and how do they vary by type?",
        "primary_genre, type",
    ),
    (
        "Which primary countries contribute the most titles?",
        "primary_country",
    ),
    (
        "How do duration values and units differ between Movies and TV Shows?",
        "duration_value, duration_unit, type",
    ),
]


def repository_url() -> str:
    """Return a canonical HTTPS URL derived from the configured origin remote."""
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


def count_true(mask: pd.Series) -> int:
    return int(mask.fillna(False).sum())


def add_log(
    changes: list[dict[str, Any]],
    step: str,
    column: str,
    affected: int,
    before: int | str,
    after: int | str,
    rationale: str,
) -> None:
    changes.append(
        {
            "step": step,
            "column": column,
            "affected_rows": int(affected),
            "before_count": before,
            "after_count": after,
            "rationale": rationale,
        }
    )


def normalized_headers(columns: list[str]) -> list[str]:
    result = []
    for column in columns:
        name = re.sub(r"[^0-9a-zA-Z]+", "_", str(column).strip()).strip("_").lower()
        result.append(name)
    return result


def clean_data(raw: pd.DataFrame) -> tuple[pd.DataFrame, list[dict[str, Any]], dict[str, Any]]:
    changes: list[dict[str, Any]] = []
    frame = raw.copy()
    original_rows, original_columns = frame.shape
    old_headers = list(frame.columns)
    frame.columns = normalized_headers(old_headers)
    if frame.columns.duplicated().any():
        raise ValueError("Header normalization created duplicate column names.")
    if frame.columns.tolist() != EXPECTED_COLUMNS:
        missing = sorted(set(EXPECTED_COLUMNS) - set(frame.columns))
        extra = sorted(set(frame.columns) - set(EXPECTED_COLUMNS))
        raise ValueError(f"Unexpected source schema. Missing={missing}; extra={extra}")
    add_log(
        changes,
        "Normalize headers",
        ", ".join(old_headers),
        sum(a != b for a, b in zip(old_headers, frame.columns)),
        original_columns,
        len(frame.columns),
        "Convert source headers to lowercase snake_case for consistent references.",
    )

    duplicate_titles = count_true(frame["title"].duplicated(keep=False))
    duplicate_show_ids = count_true(frame["show_id"].duplicated(keep=False))
    exact_duplicate_mask = frame.duplicated(keep="first")
    exact_duplicates = int(exact_duplicate_mask.sum())
    before_rows = len(frame)
    frame = frame.loc[~exact_duplicate_mask].copy()
    add_log(
        changes,
        "Drop exact duplicate rows",
        "all columns",
        exact_duplicates,
        before_rows,
        len(frame),
        "Only remove rows identical across every source column; repeated titles and IDs are retained.",
    )
    add_log(
        changes,
        "Review duplicate identifiers",
        "show_id",
        duplicate_show_ids,
        duplicate_show_ids,
        duplicate_show_ids,
        "Count rows participating in repeated IDs for review; do not drop based on ID alone.",
    )
    add_log(
        changes,
        "Review duplicate titles",
        "title",
        duplicate_titles,
        duplicate_titles,
        duplicate_titles,
        "Count rows participating in repeated titles for review; do not drop based on title alone.",
    )

    string_columns = frame.select_dtypes(include=["string", "object"]).columns.tolist()
    for column in string_columns:
        original = frame[column].astype("string")
        standardized = (
            original.str.replace(r"\s+", " ", regex=True)
            .str.strip()
            .replace("", pd.NA)
        )
        changed = count_true(original.ne(standardized))
        frame[column] = standardized
        if changed:
            add_log(
                changes,
                "Trim and normalize whitespace",
                column,
                changed,
                changed,
                0,
                "Strip leading/trailing whitespace, collapse repeated spaces, and treat blank cells as null.",
            )

    type_map = {
        "movie": "Movie",
        "tv show": "TV Show",
        "tv-show": "TV Show",
        "tvshow": "TV Show",
    }
    old_type = frame["type"].copy()
    frame["type"] = frame["type"].map(
        lambda value: type_map.get(str(value).casefold(), value)
        if pd.notna(value)
        else value
    ).astype("string")
    type_changes = count_true(old_type.ne(frame["type"]))
    add_log(
        changes,
        "Standardize type casing",
        "type",
        type_changes,
        type_changes,
        0,
        "Map recognized case and spelling variants to the canonical Movie and TV Show labels.",
    )

    rating_duration = frame["rating"].str.match(
        r"^\d+\s+(?:min|minutes?|seasons?)$", case=False, na=False
    )
    duration_empty = frame["duration"].isna()
    moved = rating_duration & duration_empty
    conflict = rating_duration & ~duration_empty
    if count_true(moved):
        frame.loc[moved, "duration"] = frame.loc[moved, "rating"]
        frame.loc[moved, "rating"] = pd.NA
    add_log(
        changes,
        "Move misplaced duration values",
        "rating → duration",
        count_true(moved),
        count_true(rating_duration),
        count_true(rating_duration & ~moved),
        "Move duration-shaped rating values only when duration is empty; preserve and report conflicts.",
    )
    add_log(
        changes,
        "Preserve duration conflicts",
        "rating, duration",
        count_true(conflict),
        count_true(conflict),
        count_true(conflict),
        "Do not overwrite a populated duration when rating also contains a duration-shaped value.",
    )

    rating_map = {
        "tv ma": "TV-MA",
        "tv 14": "TV-14",
        "tv pg": "TV-PG",
        "tv y7": "TV-Y7",
        "tv y7 fv": "TV-Y7-FV",
        "tv y": "TV-Y",
        "tv g": "TV-G",
        "tv-pg": "TV-PG",
        "tv-ma": "TV-MA",
        "tv-14": "TV-14",
        "tv-y7": "TV-Y7",
        "tv-y7-fv": "TV-Y7-FV",
        "tv-y": "TV-Y",
        "tv-g": "TV-G",
        "pg-13": "PG-13",
        "pg": "PG",
        "r": "R",
        "g": "G",
        "nr": "NR",
        "ur": "UR",
    }
    old_rating = frame["rating"].copy()
    frame["rating"] = frame["rating"].map(
        lambda value: rating_map.get(str(value).casefold(), value)
        if pd.notna(value)
        else value
    ).astype("string")
    rating_changes = count_true(old_rating.ne(frame["rating"]))
    add_log(
        changes,
        "Standardize rating casing",
        "rating",
        rating_changes,
        rating_changes,
        0,
        "Normalize recognized rating label casing and punctuation while preserving unrecognized labels.",
    )

    for column in CATEGORICAL_COLUMNS:
        missing_before = int(frame[column].isna().sum())
        frame[column] = frame[column].fillna("Unknown").astype("string")
        add_log(
            changes,
            "Fill blank categorical values",
            column,
            missing_before,
            missing_before,
            int(frame[column].isna().sum()),
            "Use the explicit Unknown category rather than leaving ambiguous categorical blanks.",
        )

    dates_before = int(frame["date_added"].isna().sum())
    parsed_dates = pd.to_datetime(frame["date_added"], errors="coerce")
    invalid_dates = count_true(frame["date_added"].notna() & parsed_dates.isna())
    date_series = parsed_dates.dt.strftime("%Y-%m-%d").astype("string")
    frame["date_added"] = date_series
    add_log(
        changes,
        "Parse date_added",
        "date_added",
        invalid_dates,
        dates_before,
        int(frame["date_added"].isna().sum()),
        "Format valid dates as YYYY-MM-DD and retain missing or unparseable dates as null.",
    )
    frame["year_added"] = parsed_dates.dt.year.astype("Int64")
    frame["month_added"] = parsed_dates.dt.month.astype("Int64")
    add_log(
        changes,
        "Derive date components",
        "year_added, month_added",
        int(parsed_dates.notna().sum()),
        0,
        int(parsed_dates.notna().sum()),
        "Derive numeric year and month from successfully parsed date_added values.",
    )

    release_before = int(frame["release_year"].isna().sum())
    release_numeric = pd.to_numeric(frame["release_year"], errors="coerce")
    release_invalid = count_true(frame["release_year"].notna() & release_numeric.isna())
    frame["release_year"] = release_numeric.astype("Int64")
    add_log(
        changes,
        "Cast release_year to integer",
        "release_year",
        release_invalid,
        release_before,
        int(frame["release_year"].isna().sum()),
        "Use nullable integer dtype so valid years are integers and invalid/missing years remain explicit nulls.",
    )

    duration_missing = int(frame["duration"].isna().sum())
    frame["duration"] = frame["duration"].fillna("Unknown").astype("string")
    duration_parts = frame["duration"].str.extract(
        r"^\s*(\d+)\s+(min|minutes?|seasons?)\s*$", flags=re.IGNORECASE
    )
    frame["duration_value"] = pd.to_numeric(duration_parts[0], errors="coerce").astype(
        "Int64"
    )
    units = duration_parts[1].str.casefold()
    def normalize_duration_unit(value: Any) -> str:
        if pd.isna(value):
            return "Unknown"
        return "minutes" if value in ("min", "minute", "minutes") else "seasons"

    frame["duration_unit"] = units.map(normalize_duration_unit).astype("string")
    frame.loc[frame["duration_value"].isna(), "duration_unit"] = "Unknown"
    add_log(
        changes,
        "Handle missing duration and split components",
        "duration, duration_value, duration_unit",
        duration_missing,
        duration_missing,
        int(frame["duration"].isna().sum()),
        "Represent missing duration as Unknown; parse numeric amount and standardized unit where possible.",
    )

    for source_column, target_column in (
        ("country", "primary_country"),
        ("listed_in", "primary_genre"),
    ):
        frame[target_column] = (
            frame[source_column]
            .str.split(",", n=1)
            .str[0]
            .str.strip()
            .replace("", pd.NA)
            .fillna("Unknown")
            .astype("string")
        )
        add_log(
            changes,
            "Derive primary category",
            f"{source_column} → {target_column}",
            len(frame),
            0,
            int(frame[target_column].notna().sum()),
            "Use the first comma-delimited source value as a consistent primary analysis category.",
        )

    preferred_order = EXPECTED_COLUMNS + [
        "year_added",
        "month_added",
        "duration_value",
        "duration_unit",
        "primary_country",
        "primary_genre",
    ]
    frame = frame[preferred_order]
    metrics: dict[str, Any] = {
        "raw_rows": original_rows,
        "raw_columns": original_columns,
        "raw_null_cells": int(raw.isna().sum().sum()),
        "raw_null_by_column": raw.isna().sum().astype(int).to_dict(),
        "exact_duplicates_removed": exact_duplicates,
        "duplicate_title_rows_reviewed": duplicate_titles,
        "duplicate_show_id_rows_reviewed": duplicate_show_ids,
        "duration_values_moved": count_true(moved),
        "duration_rating_conflicts": count_true(conflict),
        "invalid_dates": invalid_dates,
        "release_year_invalid": release_invalid,
        "duration_missing_before": duration_missing,
        "clean_rows": len(frame),
        "clean_columns": len(frame.columns),
        "clean_null_cells": int(frame.isna().sum().sum()),
        "clean_null_by_column": frame.isna().sum().astype(int).to_dict(),
    }
    return frame, changes, metrics


def make_questions_frame() -> pd.DataFrame:
    return pd.DataFrame(
        [
            {"question": question, "cleaned_columns": columns}
            for question, columns in QUESTIONS
        ]
    )


def style_workbook(path: Path) -> None:
    from openpyxl import load_workbook

    workbook = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="17365D")
    header_font = Font(color="FFFFFF", bold=True)
    for sheet in workbook.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        sheet.row_dimensions[1].height = 30
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        for column_cells in sheet.columns:
            width = max(
                (len(str(cell.value)) if cell.value is not None else 0)
                for cell in column_cells
            )
            sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = min(
                max(width + 2, 12), 42
            )
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
    workbook["Raw_Data"].freeze_panes = "A2"
    workbook["Cleaned_Data"].freeze_panes = "A2"
    workbook["Cleaned_Data"].auto_filter.ref = workbook["Cleaned_Data"].dimensions
    workbook.save(path)


def write_workbook(
    raw: pd.DataFrame,
    cleaned: pd.DataFrame,
    changes: list[dict[str, Any]],
    metrics: dict[str, Any],
    questions: pd.DataFrame,
    path: Path,
) -> None:
    change_df = pd.DataFrame(changes)
    summary_rows = [
        ("Metric", "Value"),
        ("Raw rows", metrics["raw_rows"]),
        ("Raw columns", metrics["raw_columns"]),
        ("Cleaned rows", metrics["clean_rows"]),
        ("Cleaned columns", metrics["clean_columns"]),
        ("Exact duplicate rows removed", metrics["exact_duplicates_removed"]),
        ("Duplicate title rows reviewed (retained)", metrics["duplicate_title_rows_reviewed"]),
        ("Duplicate show_id rows reviewed (retained)", metrics["duplicate_show_id_rows_reviewed"]),
        ("Raw null cells", metrics["raw_null_cells"]),
        ("Cleaned null cells", metrics["clean_null_cells"]),
    ]
    summary_df = pd.DataFrame(summary_rows[1:], columns=summary_rows[0])
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        raw.to_excel(writer, sheet_name="Raw_Data", index=False)
        cleaned.to_excel(writer, sheet_name="Cleaned_Data", index=False)
        change_df.to_excel(writer, sheet_name="Change_Log", index=False)
        summary_df.to_excel(writer, sheet_name="Summary_and_Questions", index=False)
        questions.to_excel(
            writer,
            sheet_name="Summary_and_Questions",
            index=False,
            startrow=len(summary_df) + 3,
        )
    style_workbook(path)


def _preview_value(value: Any, width: int = 24) -> str:
    if pd.isna(value):
        return "NULL"
    text = re.sub(r"\s+", " ", str(value))
    return text if len(text) <= width else text[: width - 1] + "…"


def create_preview(frame: pd.DataFrame, title: str, path: Path) -> None:
    display_columns = [
        column
        for column in (
            "show_id",
            "type",
            "title",
            "country",
            "date_added",
            "release_year",
            "rating",
            "duration",
        )
        if column in frame.columns
    ]
    sample = frame.loc[:, display_columns].head(6)
    fig, axis = plt.subplots(figsize=(16, 8))
    axis.axis("off")
    axis.set_title(title, fontsize=18, fontweight="bold", loc="left", pad=18)
    table = axis.table(
        cellText=[[_preview_value(value) for value in row] for row in sample.itertuples(index=False, name=None)],
        colLabels=display_columns,
        loc="upper left",
        cellLoc="left",
        colLoc="left",
        bbox=[0, 0.48, 1, 0.4],
    )
    table.auto_set_font_size(False)
    table.set_fontsize(7)
    for (row, _), cell in table.get_celld().items():
        if row == 0:
            cell.set_facecolor("#17365D")
            cell.set_text_props(color="white", weight="bold")
        else:
            cell.set_facecolor("#EDF2F8" if row % 2 == 0 else "#FFFFFF")
    nulls = frame.isna().sum()
    nonzero_nulls = [f"{column}: {int(count)}" for column, count in nulls.items() if count]
    null_text = ", ".join(nonzero_nulls) if nonzero_nulls else "No null cells"
    if len(null_text) > 160:
        null_text = null_text[:157] + "..."
    axis.text(
        0,
        0.36,
        f"Shape: {len(frame):,} rows × {len(frame.columns):,} columns",
        fontsize=12,
        weight="bold",
        transform=axis.transAxes,
    )
    axis.text(
        0,
        0.29,
        f"Null check (nonzero columns): {null_text}",
        fontsize=9,
        wrap=True,
        transform=axis.transAxes,
    )
    axis.text(
        0,
        0.2,
        f"Preview: first {len(sample)} rows; full dataset remains in the CSV / workbook.",
        fontsize=9,
        color="#555555",
        transform=axis.transAxes,
    )
    fig.savefig(path, dpi=150, bbox_inches="tight")
    plt.close(fig)


def build_cleaning_log(changes: list[dict[str, Any]], metrics: dict[str, Any]) -> str:
    lines = [
        "# Data Cleaning Log",
        "",
        "All counts below are computed from the checked-in source CSV at script runtime. "
        "Exact duplicate rows are removed; repeated titles and IDs are diagnosed and retained.",
        "",
        f"- Raw shape: **{metrics['raw_rows']:,} rows × {metrics['raw_columns']} columns**",
        f"- Cleaned shape: **{metrics['clean_rows']:,} rows × {metrics['clean_columns']} columns**",
        f"- Exact duplicate rows removed: **{metrics['exact_duplicates_removed']:,}**",
        f"- Duplicate-title rows reviewed, not blindly dropped: **{metrics['duplicate_title_rows_reviewed']:,}**",
        f"- Duplicate `show_id` rows reviewed, not blindly dropped: **{metrics['duplicate_show_id_rows_reviewed']:,}**",
        "",
        "| Change | Column(s) | Affected rows/cells | Before count | After count | Rationale |",
        "|---|---|---:|---:|---:|---|",
    ]
    for change in changes:
        rationale = str(change["rationale"]).replace("|", "\\|")
        column = str(change["column"]).replace("|", "\\|")
        lines.append(
            f"| {change['step']} | `{column}` | {change['affected_rows']:,} | "
            f"{change['before_count']} | {change['after_count']} | {rationale} |"
        )
    lines.extend(["", "## Null check by source column", "", "| Column | Before | After |", "|---|---:|---:|"])
    clean_nulls = metrics["clean_null_by_column"]
    for column, before in metrics["raw_null_by_column"].items():
        after = clean_nulls.get(column, 0)
        lines.append(f"| `{column}` | {int(before):,} | {int(after):,} |")
    return "\n".join(lines) + "\n"


def build_research_questions() -> str:
    lines = [
        "# Research Questions",
        "",
        "Each question uses fields created or standardized in `netflix_titles_cleaned.csv`.",
        "",
    ]
    for index, (question, columns) in enumerate(QUESTIONS, start=1):
        lines.append(f"{index}. **{question}**")
        lines.append(f"   - Cleaned columns: `{columns}`")
    return "\n".join(lines) + "\n"


def build_submission_description(metrics: dict[str, Any], repo_url: str) -> str:
    text = (
        f"This Week 1 project prepares the Netflix Movies and TV Shows dataset for analysis "
        f"using a repeatable Python cleaning workflow. The source is the public Kaggle dataset "
        f"by Shivam Bansal, retrieved without authentication from a pinned, publicly accessible "
        f"CSV mirror. Kaggle source: {KAGGLE_URL}. Mirror used: {MIRROR_URL}. Repository: "
        f"{repo_url}. The source file is preserved unchanged. The verified source contains "
        f"{metrics['raw_rows']:,} rows and "
        f"{metrics['raw_columns']} columns. The cleaned output contains {metrics['clean_rows']:,} "
        f"rows and {metrics['clean_columns']} columns, with {metrics['exact_duplicates_removed']:,} "
        f"exact duplicate rows removed. Repeated titles and show identifiers are counted and "
        f"documented rather than treated as duplicates without evidence. Text headers are "
        f"standardized to snake_case, whitespace is trimmed, recognized type and rating labels "
        f"are normalized, and duration-shaped values found in the rating field are moved only "
        f"when the duration field is empty. Blank categorical fields receive an explicit Unknown "
        f"value, dates are parsed to ISO format, and release years and duration components are "
        f"typed for analysis. Added fields identify the year and month of addition, the primary "
        f"country, and the primary genre. Missing or invalid dates remain null rather than being "
        f"invented. Deliverables include a four-tab workbook, change log, five research questions, "
        f"and previews with shape and null checks. The Word report summarizes the source, cleaning, "
        f"previews, and questions. "
        f"All counts are calculated from the checked-in CSV each time the script runs; no "
        f"hand-entered sample data or downloaded transformations are used. The result is a "
        f"transparent foundation for studying content mix, release and addition timing, genre, "
        f"country, and duration patterns. Reproduce the deliverables by installing the listed "
        f"requirements and running the project script from the repository root."
    )
    return text


def add_docx_cell(cell: Any, text: str, bold: bool = False) -> None:
    cell.text = str(text)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for paragraph in cell.paragraphs:
        paragraph.paragraph_format.space_after = Pt(1)
        for run in paragraph.runs:
            run.font.name = "Arial"
            run.font.size = Pt(8)
            run.bold = bold


def write_report(
    metrics: dict[str, Any],
    changes: list[dict[str, Any]],
    questions: pd.DataFrame,
    repo_url: str,
    before_png: Path,
    after_png: Path,
    path: Path,
) -> None:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.45)
    section.bottom_margin = Inches(0.45)
    section.left_margin = Inches(0.55)
    section.right_margin = Inches(0.55)
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(8.5)
    normal.paragraph_format.space_after = Pt(3)

    heading = doc.add_heading("Week 1 — Find and Clean the Data", level=0)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    heading.paragraph_format.space_after = Pt(3)
    for run in heading.runs:
        run.font.size = Pt(18)
        run.font.color.rgb = RGBColor(23, 54, 93)

    metadata = doc.add_table(rows=4, cols=2)
    metadata.style = "Light Shading Accent 1"
    metadata.autofit = False
    metadata.columns[0].width = Inches(1.05)
    metadata.columns[1].width = Inches(6.3)
    values = [
        ("Dataset source", KAGGLE_URL),
        ("CSV mirror", MIRROR_URL),
        ("Repository", repo_url),
        ("Google Sheet", SHEET_PLACEHOLDER),
    ]
    for row, (label, value) in zip(metadata.rows, values):
        add_docx_cell(row.cells[0], label, bold=True)
        add_docx_cell(row.cells[1], value)

    doc.add_heading("Overview", level=2)
    overview_lines = [
        "The project cleans a real Netflix Movies and TV Shows catalog for analysis.",
        "The downloaded source CSV remains unchanged for traceability and reproducibility.",
        "Python calculates dataset dimensions, nulls, duplicates, and each change count.",
        "Standardized fields and derived columns make filtering and grouping consistent.",
        "Deliverables include CSV, a four-tab workbook, log, questions, and previews.",
        "The script can regenerate the outputs from the repository root.",
    ]
    doc.add_paragraph("\n".join(overview_lines))
    doc.add_paragraph(
        f"Verified source shape: {metrics['raw_rows']:,} rows × "
        f"{metrics['raw_columns']} columns. Cleaned shape: {metrics['clean_rows']:,} rows × "
        f"{metrics['clean_columns']} columns."
    )

    doc.add_heading("Cleaning summary", level=2)
    def matching(step: str) -> list[dict[str, Any]]:
        return [change for change in changes if change["step"] == step]

    whitespace_changes = matching("Trim and normalize whitespace")
    category_fills = matching("Fill blank categorical values")
    label_changes = matching("Standardize type casing") + matching(
        "Standardize rating casing"
    )
    primary_changes = matching("Derive primary category")
    duration_move = matching("Move misplaced duration values")[0]
    duration_conflict = matching("Preserve duration conflicts")[0]
    date_change = matching("Parse date_added")[0]
    year_change = matching("Cast release_year to integer")[0]
    duration_change = matching("Handle missing duration and split components")[0]
    clean_rows = metrics["clean_rows"]
    cleaning_rows = [
        (
            "Normalize headers",
            "All source headers",
            f"{metrics['raw_columns']} → {metrics['raw_columns']}",
            "Use lowercase snake_case names.",
        ),
        (
            "Remove exact duplicates",
            "All columns",
            f"{metrics['raw_rows']} → {clean_rows}",
            f"Removed {metrics['exact_duplicates_removed']} identical full rows only.",
        ),
        (
            "Review repeats; retain",
            "title, show_id",
            f"{metrics['duplicate_title_rows_reviewed']} title / "
            f"{metrics['duplicate_show_id_rows_reviewed']} ID rows",
            "Repeated titles and IDs are diagnostics, not deletion criteria.",
        ),
        (
            "Trim whitespace",
            ", ".join(change["column"] for change in whitespace_changes) or "Text fields",
            f"{sum(change['affected_rows'] for change in whitespace_changes)} cells → 0",
            "Trim edges, collapse repeated spaces, convert blanks to null.",
        ),
        (
            "Standardize labels",
            "type, rating",
            f"{sum(change['affected_rows'] for change in label_changes)} changes",
            "Normalize recognized casing and rating punctuation.",
        ),
        (
            "Relocate durations",
            "rating → duration",
            f"{duration_move['affected_rows']} moved; "
            f"{duration_conflict['affected_rows']} conflicts retained",
            "Move only if duration is empty; never overwrite a populated duration.",
        ),
        (
            "Fill categorical blanks",
            ", ".join(change["column"] for change in category_fills),
            f"{sum(change['affected_rows'] for change in category_fills)} nulls → 0",
            "Use Unknown while preserving missing dates as null.",
        ),
        (
            "Parse and derive dates",
            "date_added, year_added, month_added",
            f"{date_change['before_count']} missing → "
            f"{date_change['after_count']} missing",
            "Use YYYY-MM-DD; invalid or missing dates stay null.",
        ),
        (
            "Cast release year",
            "release_year",
            f"{year_change['before_count']} missing → "
            f"{year_change['after_count']} invalid/missing",
            "Use nullable integer values for analysis.",
        ),
        (
            "Split duration",
            "duration, duration_value, duration_unit",
            f"{duration_change['before_count']} missing → "
            f"{duration_change['after_count']} missing",
            "Use Unknown for blanks; parse numeric amount and standard unit.",
        ),
        (
            "Add primary categories",
            "primary_country, primary_genre",
            f"0 → {clean_rows} values each",
            "Take the first comma-delimited country and genre.",
        ),
    ]
    table = doc.add_table(rows=1, cols=4)
    table.style = "Light Shading Accent 1"
    headers = ("Change", "Column", "Before → after", "Reason")
    for cell, label in zip(table.rows[0].cells, headers):
        add_docx_cell(cell, label, bold=True)
    for change, column, before_after, reason in cleaning_rows:
        row = table.add_row()
        values = (
            change,
            column,
            before_after,
            reason,
        )
        for cell, value in zip(row.cells, values):
            add_docx_cell(cell, value)
    doc.add_page_break()

    doc.add_heading("Before and after previews", level=1)
    doc.add_paragraph(
        "The images show preview rows, full shape, and per-column null checks computed from the data."
    )
    image_table = doc.add_table(rows=1, cols=2)
    image_table.autofit = False
    image_table.columns[0].width = Inches(3.55)
    image_table.columns[1].width = Inches(3.55)
    labels = ("Before — raw source", "After — cleaned data")
    images = (before_png, after_png)
    for cell, label, image in zip(image_table.rows[0].cells, labels, images):
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run()
        run.add_picture(str(image), width=Inches(3.42))
        caption = cell.add_paragraph(label)
        caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in caption.runs:
            run.bold = True
            run.font.size = Pt(8)

    doc.add_heading("Research questions", level=2)
    for index, question_row in questions.iterrows():
        paragraph = doc.add_paragraph(style="List Number")
        paragraph.paragraph_format.space_after = Pt(1)
        paragraph.add_run(question_row["question"])
        paragraph.add_run(f"  (columns: {question_row['cleaned_columns']})").italic = True
    doc.save(path)


def build_project_readme(metrics: dict[str, Any], repo_url: str) -> str:
    return f"""# Week 1 — Find and Clean the Data

**Dataset:** [{KAGGLE_URL}]({KAGGLE_URL})<br>
**Unauthenticated mirror used:** [{MIRROR_URL}]({MIRROR_URL})<br>
**Repository:** [{repo_url}]({repo_url})

## Overview

This project starts with the real Netflix Movies and TV Shows CSV.
The source file is kept unchanged for reproducibility.
Python computes every row, column, null, and duplicate metric from the CSV.
The cleaning pipeline standardizes fields and derives analysis-ready columns.
Deliverables include CSV, styled Excel, documentation, previews, and a Word report.
The script can be rerun from the repository root with the command below.

**Verified raw shape:** {metrics['raw_rows']:,} rows × {metrics['raw_columns']} columns.<br>
**Cleaned shape:** {metrics['clean_rows']:,} rows × {metrics['clean_columns']} columns.

## Cleaning steps

- Normalize headers to snake_case and trim/collapse whitespace in text cells.
- Remove {metrics['exact_duplicates_removed']:,} exact duplicate row(s); review and retain
  {metrics['duplicate_title_rows_reviewed']:,} rows with repeated titles and
  {metrics['duplicate_show_id_rows_reviewed']:,} rows with repeated `show_id` values.
- Standardize recognized `type` and rating labels; move
  {metrics['duration_values_moved']:,} duration-shaped rating value(s) only when duration is empty.
- Fill blank categorical values with `Unknown`; parse `date_added` to `YYYY-MM-DD` and
  retain unparseable/missing values as null.
- Cast `release_year` to nullable integer and split duration into value and unit.
- Add `year_added`, `month_added`, `primary_country`, and `primary_genre`.

## Research questions

{chr(10).join(f"{i}. {question}" for i, (question, _) in enumerate(QUESTIONS, 1))}

## Run

From the repository root:

```bash
python week-01-data-cleaning/src/clean_netflix.py
```
"""


def main() -> None:
    if not RAW_PATH.is_file():
        raise FileNotFoundError(f"Raw dataset not found: {RAW_PATH}")
    CLEAN_DIR.mkdir(parents=True, exist_ok=True)
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    SCREENSHOTS_DIR.mkdir(parents=True, exist_ok=True)

    raw = pd.read_csv(RAW_PATH, dtype="string", keep_default_na=True)
    if raw.columns.tolist() != EXPECTED_COLUMNS:
        raise ValueError(
            "Raw CSV columns do not match the verified source schema: "
            f"{raw.columns.tolist()}"
        )
    cleaned, changes, metrics = clean_data(raw)
    repo_url = repository_url()
    questions = make_questions_frame()
    csv_path = CLEAN_DIR / "netflix_titles_cleaned.csv"
    xlsx_path = CLEAN_DIR / "netflix_titles_cleaned.xlsx"
    before_png = SCREENSHOTS_DIR / "before_raw_preview.png"
    after_png = SCREENSHOTS_DIR / "after_cleaned_preview.png"
    cleaned.to_csv(csv_path, index=False, date_format="%Y-%m-%d")
    create_preview(raw, "Raw Netflix titles — before cleaning", before_png)
    create_preview(cleaned, "Netflix titles — after cleaning", after_png)
    write_workbook(raw, cleaned, changes, metrics, questions, xlsx_path)

    (DOCS_DIR / "data_cleaning_log.md").write_text(
        build_cleaning_log(changes, metrics), encoding="utf-8"
    )
    (DOCS_DIR / "research_questions.md").write_text(
        build_research_questions(), encoding="utf-8"
    )
    summary = build_submission_description(metrics, repo_url)
    summary_words = len(re.findall(r"\b[\w'-]+\b", summary))
    if not 250 <= summary_words <= 300:
        raise ValueError(
            f"Submission description must contain 250–300 words; found {summary_words}."
        )
    (DOCS_DIR / "submission_description.txt").write_text(summary + "\n", encoding="utf-8")
    (PROJECT / "README.md").write_text(build_project_readme(metrics, repo_url), encoding="utf-8")
    write_report(
        metrics,
        changes,
        questions,
        repo_url,
        before_png,
        after_png,
        DOCS_DIR / "Week1_Data_Cleaning_Report.docx",
    )
    print(
        "Generated Week 1 deliverables successfully. "
        f"Raw shape={metrics['raw_rows']}x{metrics['raw_columns']}; "
        f"cleaned shape={metrics['clean_rows']}x{metrics['clean_columns']}; "
        f"exact duplicates removed={metrics['exact_duplicates_removed']}."
    )


if __name__ == "__main__":
    main()
