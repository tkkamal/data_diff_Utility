from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
from typing import List, Optional, Tuple

import polars as pl
import typer
import xlsxwriter

from rich.console import Console

app = typer.Typer(add_completion=False, help="Compare two CSV files using dynamic key columns.")
console = Console()


def _validate_file(path: Path, label: str) -> None:
    if not path.exists() or not path.is_file():
        raise typer.BadParameter(f"{label} file not found: {path}")


def _parse_delimiter(delimiter: str) -> str:
    if len(delimiter) != 1:
        raise typer.BadParameter("Delimiter must be exactly one character.")
    return delimiter


def _strip_list(values: List[str]) -> List[str]:
    cleaned = [v.strip() for v in values if v and v.strip()]
    if not cleaned:
        raise typer.BadParameter("At least one key column is required.")
    return cleaned


def _parse_comma_keys(raw_keys: str) -> List[str]:
    keys = [k.strip() for k in raw_keys.split(",") if k.strip()]
    if not keys:
        raise typer.BadParameter("Please provide at least one key column.")
    return keys


def _parse_key_map(raw_mapping: str) -> tuple[str, str]:
    if "=" not in raw_mapping:
        raise typer.BadParameter("--key-map must use source=target format, for example company=Comp")
    left_key, right_key = [part.strip() for part in raw_mapping.split("=", 1)]
    if not left_key or not right_key:
        raise typer.BadParameter("--key-map must include both source and target column names")
    return left_key, right_key


def _ensure_unique_mappings(mappings: List[Tuple[str, str]], option_name: str) -> List[Tuple[str, str]]:
    seen_left = set()
    seen_right = set()
    unique_mappings: List[Tuple[str, str]] = []
    for left_col, right_col in mappings:
        if left_col in seen_left:
            raise typer.BadParameter(f"Duplicate source column in {option_name}: {left_col}")
        if right_col in seen_right:
            raise typer.BadParameter(f"Duplicate target column in {option_name}: {right_col}")
        seen_left.add(left_col)
        seen_right.add(right_col)
        unique_mappings.append((left_col, right_col))
    return unique_mappings


def _resolve_column_mappings(
    provided_column_maps: Optional[List[str]],
    left_columns: List[str],
    right_columns: List[str],
) -> List[Tuple[str, str]]:
    if provided_column_maps:
        mappings = [_parse_key_map(raw_mapping) for raw_mapping in provided_column_maps]
        return _ensure_unique_mappings(mappings, "--column-map")

    shared = [c for c in left_columns if c in right_columns]
    return [(c, c) for c in shared]


def _canonicalize_date_like_value(expr: pl.Expr) -> pl.Expr:
    text_expr = expr.cast(pl.Utf8)

    parsed_date = pl.coalesce(
        [
            text_expr.str.strptime(pl.Date, "%Y-%m-%d", strict=False),
            text_expr.str.strptime(pl.Date, "%m/%d/%Y", strict=False),
            text_expr.str.strptime(pl.Date, "%m-%d-%Y", strict=False),
            text_expr.str.strptime(pl.Date, "%Y/%m/%d", strict=False),
        ]
    )

    return pl.when(parsed_date.is_not_null()).then(parsed_date.dt.strftime("%Y-%m-%d")).otherwise(text_expr)


def _normalize(df: pl.DataFrame, strip_whitespace: bool, case_insensitive: bool) -> pl.DataFrame:
    out = df
    if strip_whitespace:
        out = out.with_columns(
            [
                pl.when(pl.col(col).is_null())
                .then(None)
                .otherwise(pl.col(col).cast(pl.Utf8).str.strip_chars())
                .alias(col)
                for col in out.columns
            ]
        )

    out = out.with_columns([_canonicalize_date_like_value(pl.col(col)).alias(col) for col in out.columns])

    if case_insensitive:
        out = out.with_columns(
            [
                pl.when(pl.col(col).is_null())
                .then(None)
                .otherwise(pl.col(col).cast(pl.Utf8).str.to_lowercase())
                .alias(col)
                for col in out.columns
            ]
        )
    return out


def _build_row_key_expr(keys: List[str]) -> pl.Expr:
    return pl.concat_str(
        [
            pl.when(pl.col(k).is_null())
            .then(pl.lit("<NULL>"))
            .otherwise(pl.col(k).cast(pl.Utf8))
            for k in keys
        ],
        separator="\u241f",
    )


def _has_complete_key_expr(keys: List[str]) -> pl.Expr:
    return pl.all_horizontal(
        [pl.col(key).is_not_null() & (pl.col(key).cast(pl.Utf8).str.strip_chars() != "") for key in keys]
    )


def _resolve_key_columns(
    provided_keys: Optional[List[str]],
    provided_key_maps: Optional[List[str]],
    provided_pk_maps: Optional[List[str]],
    interactive_keys: bool,
    left_columns: List[str],
    right_columns: List[str],
) -> tuple[List[str], List[str]]:
    mappings: List[Tuple[str, str]] = []

    if provided_pk_maps:
        mappings.extend(_parse_key_map(raw_mapping) for raw_mapping in provided_pk_maps)

    if provided_key_maps:
        mappings.extend(_parse_key_map(raw_mapping) for raw_mapping in provided_key_maps)

    if provided_keys:
        keys = _strip_list(provided_keys)
        mappings.extend((key, key) for key in keys)

    if mappings:
        unique_mappings = _ensure_unique_mappings(mappings, "key mapping options")
        left_keys = [left_key for left_key, _ in unique_mappings]
        right_keys = [right_key for _, right_key in unique_mappings]
        return _strip_list(left_keys), _strip_list(right_keys)

    if not interactive_keys:
        raise typer.BadParameter(
            "At least one --key or --key-map is required. Use --interactive-keys to pick same-name keys interactively."
        )

    shared = [c for c in left_columns if c in right_columns]
    console.print("\n[bold]Shared columns available for key selection:[/bold]")
    for idx, col in enumerate(shared, start=1):
        console.print(f"  {idx}. {col}")

    raw = typer.prompt("Enter key columns (comma-separated), e.g. id or company,region,account_id")
    keys = _parse_comma_keys(raw)
    return keys, keys


def _apply_duplicate_strategy(
    keyed_df: pl.DataFrame,
    keys: List[str],
    side: str,
    strategy: str,
    outdir: Path,
) -> tuple[pl.DataFrame, pl.DataFrame]:
    duplicate_file = outdir / f"duplicate_keys_{side}.csv"
    keyed_with_values = keyed_df.filter(_has_complete_key_expr(keys))

    dupes = (
        keyed_with_values.group_by("__row_key")
        .len()
        .filter(pl.col("len") > 1)
        .join(keyed_with_values, on="__row_key", how="inner")
    )

    if dupes.height > 0:
        dupes.write_csv(duplicate_file)
    elif duplicate_file.exists():
        duplicate_file.unlink()

    if dupes.height == 0:
        return keyed_df, dupes

    if strategy == "error":
        raise typer.BadParameter(
            f"Duplicate keys found in {side} file. See {duplicate_file} or use --duplicate-strategy first/last."
        )

    keep_mode = "first" if strategy == "first" else "last"
    deduped = keyed_df.unique(subset=["__row_key"], keep=keep_mode, maintain_order=True)
    return deduped, dupes


def _write_sheet(workbook: xlsxwriter.Workbook, name: str, df: pl.DataFrame) -> None:
    sheet = workbook.add_worksheet(name[:31])
    for col_idx, col_name in enumerate(df.columns):
        sheet.write(0, col_idx, col_name)
    for row_idx, row in enumerate(df.iter_rows(), start=1):
        for col_idx, value in enumerate(row):
            sheet.write(row_idx, col_idx, value)


def _prepare_duplicate_records(dupes: pl.DataFrame, keys: List[str], value_columns: List[str]) -> pl.DataFrame:
    if dupes.height == 0:
        return pl.DataFrame(
            {
                "Primary_Key_Value": [],
                "Duplicate_Record_Count": [],
                **{col: [] for col in value_columns},
            }
        )

    return dupes.with_columns(
        pl.concat_str(
            [pl.when(pl.col(key).is_null()).then(pl.lit("<NULL>")).otherwise(pl.col(key).cast(pl.Utf8)) for key in keys],
            separator="|",
        ).alias("Primary_Key_Value"),
        pl.col("len").alias("Duplicate_Record_Count"),
    ).select(["Primary_Key_Value", "Duplicate_Record_Count"] + value_columns)


def _write_count_validation_sheet(
    workbook: xlsxwriter.Workbook,
    left: Path,
    right: Path,
    left_keys: List[str],
    right_keys: List[str],
    generated_at: datetime,
    source_row_count: int,
    target_row_count: int,
    matched_row_count: int,
    changed_row_count: int,
    unchanged_row_count: int,
    source_only_row_count: int,
    target_only_row_count: int,
    columns_compared: int,
    source_duplicate_count: int,
    target_duplicate_count: int,
) -> None:
    sheet = workbook.add_worksheet("Count_Validation")

    title_format = workbook.add_format({"bold": True, "font_size": 14})
    header_format = workbook.add_format(
        {
            "bold": True,
            "font_color": "#FFFFFF",
            "bg_color": "#0B7285",
            "align": "center",
        }
    )
    fail_format = workbook.add_format({"bold": True, "font_color": "#C92A2A"})
    review_format = workbook.add_format({"bold": True, "font_color": "#F08C00"})
    pass_format = workbook.add_format({"bold": True, "font_color": "#2B8A3E"})

    count_match = source_row_count == target_row_count
    count_difference = source_row_count - target_row_count
    overall_match_rate = 100.0 if matched_row_count == 0 else round((unchanged_row_count / matched_row_count) * 100, 2)

    rows = [
        ("ETL DATA COMPARISON - COUNT VALIDATION", "", ""),
        ("", "", ""),
        ("Validation Item", "Value", "Status"),
        ("Source File", left.name, ""),
        ("Target File", right.name, ""),
        ("Source Primary Key", ", ".join(left_keys), ""),
        ("Target Primary Key", ", ".join(right_keys), ""),
        ("Analysis Date", generated_at.strftime("%Y-%m-%d %H:%M:%S"), ""),
        ("", "", ""),
        ("COUNT VALIDATION", "", ""),
        ("Source Record Count", source_row_count, ""),
        ("Target Record Count", target_row_count, ""),
        ("Count Match", "YES" if count_match else "NO", "PASS" if count_match else "FAIL"),
        ("Count Difference", count_difference, "PASS" if count_difference == 0 else "FAIL"),
        ("", "", ""),
        ("PRIMARY KEY VALIDATION", "", ""),
        ("Records Matched by PK", matched_row_count, ""),
        (
            "Source-Only Records (INSERT candidates)",
            source_only_row_count,
            "REVIEW" if source_only_row_count > 0 else "",
        ),
        (
            "Target-Only Records (DELETE candidates)",
            target_only_row_count,
            "REVIEW" if target_only_row_count > 0 else "",
        ),
        ("", "", ""),
        ("DATA COMPARISON SUMMARY", "", ""),
        ("Total Records Compared", matched_row_count, ""),
        ("Records Fully Matched (All Columns)", unchanged_row_count, ""),
        ("Records with Mismatches", changed_row_count, "FAIL" if changed_row_count > 0 else "PASS"),
        ("Overall Match Rate (%)", overall_match_rate, ""),
        ("Columns Compared", columns_compared, ""),
        ("", "", ""),
        ("DUPLICATES", "", ""),
        ("Source Duplicates", source_duplicate_count, "REVIEW" if source_duplicate_count > 0 else "PASS"),
        ("Target Duplicates", target_duplicate_count, "REVIEW" if target_duplicate_count > 0 else "PASS"),
    ]

    sheet.set_column(0, 0, 42)
    sheet.set_column(1, 1, 20)
    sheet.set_column(2, 2, 12)

    for row_idx, row in enumerate(rows):
        for col_idx, value in enumerate(row):
            cell_format = None
            if row_idx == 0 and col_idx == 0:
                cell_format = title_format
            elif row_idx == 2:
                cell_format = header_format
            elif col_idx == 2:
                if value == "FAIL":
                    cell_format = fail_format
                elif value == "REVIEW":
                    cell_format = review_format
                elif value == "PASS":
                    cell_format = pass_format
            sheet.write(row_idx, col_idx, value, cell_format)


def _write_excel_report(
    outdir: Path,
    summary: dict,
    added: pl.DataFrame,
    removed: pl.DataFrame,
    changed: pl.DataFrame,
    unchanged: pl.DataFrame,
    left_dupes: pl.DataFrame,
    right_dupes: pl.DataFrame,
    include_unchanged: bool,
) -> None:
    report_path = outdir / "diff_report.xlsx"
    workbook = xlsxwriter.Workbook(str(report_path))
    try:
        summary_df = pl.DataFrame(
            {
                "metric": list(summary.keys()),
                "value": [str(v) for v in summary.values()],
            }
        )
        _write_sheet(workbook, "summary", summary_df)
        _write_sheet(workbook, "added", added)
        _write_sheet(workbook, "removed", removed)
        _write_sheet(workbook, "changed", changed)
        if include_unchanged:
            _write_sheet(workbook, "unchanged", unchanged)
        if left_dupes.height > 0:
            _write_sheet(workbook, "dupes_left", left_dupes)
        if right_dupes.height > 0:
            _write_sheet(workbook, "dupes_right", right_dupes)
    finally:
        workbook.close()


def _write_etl_style_report(
    outdir: Path,
    left: Path,
    right: Path,
    left_columns: List[str],
    right_columns: List[str],
    source_row_count: int,
    target_row_count: int,
    left_keys: List[str],
    right_keys: List[str],
    column_mappings: List[Tuple[str, str]],
    compare_mappings: List[Tuple[str, str]],
    diff_aliases: List[str],
    with_diffs: pl.DataFrame,
    added: pl.DataFrame,
    removed: pl.DataFrame,
    left_dupes: pl.DataFrame,
    right_dupes: pl.DataFrame,
) -> Path:
    generated_at = datetime.now()
    primary_key_expr = pl.concat_str(
        [
            pl.coalesce([pl.col(f"left__{left_key}"), pl.col(f"right__{right_key}")]).cast(pl.Utf8)
            for left_key, right_key in zip(left_keys, right_keys)
        ],
        separator="|",
    ).alias("Primary_Key")

    matched = with_diffs.filter(pl.col("row_status") == "matched")
    changed_row_count = int(with_diffs.filter((pl.col("row_status") == "matched") & pl.col("is_changed")).height)
    unchanged_row_count = int(with_diffs.filter((pl.col("row_status") == "matched") & ~pl.col("is_changed")).height)

    compare_alias_by_mapping = {mapping: alias for mapping, alias in zip(compare_mappings, diff_aliases)}

    # Column_Mapping
    column_mapping = pl.DataFrame(
        {
            "#": list(range(1, len(column_mappings) + 1)),
            "Source_Column": [left_col for left_col, _ in column_mappings],
            "Target_Column": [right_col for _, right_col in column_mappings],
            "Is_Primary_Key": ["Y" if (left_col, right_col) in set(zip(left_keys, right_keys)) else "N" for left_col, right_col in column_mappings],
        }
    )

    # Column_Level_Validation
    column_level_rows = []
    total_compared = int(matched.height)
    for idx, (left_col, right_col) in enumerate(column_mappings, start=1):
        mapping = (left_col, right_col)
        if mapping in compare_alias_by_mapping:
            mismatch_count = int(matched.select(pl.col(compare_alias_by_mapping[mapping]).fill_null(False).sum()).item())
        else:
            mismatch_count = 0
        match_count = total_compared - mismatch_count
        match_pct = 100.0 if total_compared == 0 else round((match_count / total_compared) * 100, 2)
        status = "PASS" if mismatch_count == 0 else "FAIL"
        column_level_rows.append(
            {
                "#": idx,
                "Source_Column": left_col,
                "Target_Column": right_col,
                "Total_Compared": total_compared,
                "Match_Count": match_count,
                "Mismatch_Count": mismatch_count,
                "Match_Percentage": match_pct,
                "Status": status,
            }
        )
    column_level_validation = pl.DataFrame(column_level_rows)

    # Data_Comparison_Detail (long format)
    detail_parts = []
    for left_col, right_col in column_mappings:
        status_expr = pl.lit("PASS")
        mapping = (left_col, right_col)
        if mapping in compare_alias_by_mapping:
            alias = compare_alias_by_mapping[mapping]
            status_expr = pl.when(pl.col(alias).fill_null(False)).then(pl.lit("FAIL")).otherwise(pl.lit("PASS"))

        detail_parts.append(
            matched.select(
                [
                    primary_key_expr,
                    pl.lit(left_col).alias("Source_Column"),
                    pl.lit(right_col).alias("Target_Column"),
                    pl.col(f"left__{left_col}").cast(pl.Utf8).alias("Source_Value"),
                    pl.col(f"right__{right_col}").cast(pl.Utf8).alias("Target_Value"),
                    status_expr.alias("Validation_Status"),
                ]
            )
        )

    data_comparison_detail = pl.concat(detail_parts, how="vertical") if detail_parts else pl.DataFrame(
        {
            "Primary_Key": [],
            "Source_Column": [],
            "Target_Column": [],
            "Source_Value": [],
            "Target_Value": [],
            "Validation_Status": [],
        }
    )

    mismatch_only = data_comparison_detail.filter(pl.col("Validation_Status") == "FAIL").with_columns(
        pl.col("Source_Value").str.slice(0, 24).alias("Source Value Trunc"),
        pl.col("Target_Value").str.slice(0, 24).alias("Target Value Trunc"),
    ).with_columns(
        (pl.col("Source Value Trunc") == pl.col("Target Value Trunc")).alias("Comp")
    )

    source_only = removed.with_columns(
        pl.concat_str([pl.col(k).cast(pl.Utf8) for k in left_keys], separator="|").alias("Primary_Key_Value")
    ).select(["Primary_Key_Value"] + removed.columns)

    target_only = added.with_columns(
        pl.concat_str([pl.col(k).cast(pl.Utf8) for k in left_keys], separator="|").alias("Primary_Key_Value")
    ).select(["Primary_Key_Value"] + added.columns)

    source_duplicates = _prepare_duplicate_records(left_dupes, left_keys, left_columns)
    target_duplicates = _prepare_duplicate_records(right_dupes, right_keys, right_columns)

    etl_name = f"ETL_Data_Comparison_Results_{generated_at.strftime('%Y%m%d%H%M%S')}.xlsx"
    report_path = outdir / etl_name
    workbook = xlsxwriter.Workbook(str(report_path))
    try:
        _write_count_validation_sheet(
            workbook=workbook,
            left=left,
            right=right,
            left_keys=left_keys,
            right_keys=right_keys,
            generated_at=generated_at,
            source_row_count=source_row_count,
            target_row_count=target_row_count,
            matched_row_count=int(matched.height),
            changed_row_count=changed_row_count,
            unchanged_row_count=unchanged_row_count,
            source_only_row_count=int(removed.height),
            target_only_row_count=int(added.height),
            columns_compared=len(compare_mappings),
            source_duplicate_count=int(left_dupes.height),
            target_duplicate_count=int(right_dupes.height),
        )
        _write_sheet(workbook, "Column_Level_Validation", column_level_validation)
        _write_sheet(workbook, "Data_Comparison_Detail", data_comparison_detail)
        _write_sheet(workbook, "Mismatch_Only", mismatch_only)
        _write_sheet(workbook, "Source_Only_Records", source_only)
        _write_sheet(workbook, "Target_Only_Records", target_only)
        _write_sheet(workbook, "Source_Duplicates", source_duplicates)
        _write_sheet(workbook, "Target_Duplicates", target_duplicates)
        _write_sheet(workbook, "Column_Mapping", column_mapping)
    finally:
        workbook.close()
    return report_path


def _diff_expr(left_col: str, right_col: str, null_equals_empty: bool) -> pl.Expr:
    left_expr = pl.col(left_col)
    right_expr = pl.col(right_col)

    if null_equals_empty:
        left_expr = (
            pl.when(pl.col(left_col).is_null())
            .then(pl.lit(""))
            .otherwise(pl.col(left_col).cast(pl.Utf8))
        )
        right_expr = (
            pl.when(pl.col(right_col).is_null())
            .then(pl.lit(""))
            .otherwise(pl.col(right_col).cast(pl.Utf8))
        )

    return (
        pl.when(left_expr.is_null() & right_expr.is_null())
        .then(False)
        .otherwise(left_expr != right_expr)
    )


@app.command()
def compare(
    left: Path = typer.Option(..., help="Path to left/original CSV."),
    right: Path = typer.Option(..., help="Path to right/new CSV."),
    key: Optional[List[str]] = typer.Option(None, "--key", "-k", help="Key column. Repeat for multiple keys."),
    key_map: Optional[List[str]] = typer.Option(
        None,
        "--key-map",
        help="Map source key to target key as source=target. Repeat for multiple keys.",
    ),
    pk_map: Optional[List[str]] = typer.Option(
        None,
        "--pk-map",
        help="Map primary key columns as source=target. Repeat for multiple keys.",
    ),
    column_map: Optional[List[str]] = typer.Option(
        None,
        "--column-map",
        help="Map source and target columns as source=target. Repeat for all mapped columns.",
    ),
    interactive_keys: bool = typer.Option(False, help="Prompt to select key columns if --key is not provided."),
    outdir: Path = typer.Option(Path("output"), help="Output folder for result files."),
    delimiter: str = typer.Option(",", help="CSV delimiter (single character)."),
    include_unchanged: bool = typer.Option(False, help="Write unchanged.csv output."),
    excel: bool = typer.Option(False, help="Also write an Excel workbook (diff_report.xlsx)."),
    etl_style_report: bool = typer.Option(False, help="Also write ETL style workbook similar to sample format."),
    list_columns: bool = typer.Option(False, help="Print shared/left-only/right-only columns and exit."),
    duplicate_strategy: str = typer.Option(
        "error",
        help="How to handle duplicate keys: error, first, or last.",
        case_sensitive=False,
    ),
    strip_whitespace: bool = typer.Option(True, help="Trim surrounding whitespace before compare."),
    case_insensitive: bool = typer.Option(False, help="Case-insensitive compare for text values."),
    null_equals_empty: bool = typer.Option(False, help="Treat null and empty string as equal."),
) -> None:
    """Compare two CSV files and write added/removed/changed outputs."""

    _validate_file(left, "left")
    _validate_file(right, "right")
    delimiter = _parse_delimiter(delimiter)

    strategy = duplicate_strategy.lower()
    if strategy not in {"error", "first", "last"}:
        raise typer.BadParameter("--duplicate-strategy must be one of: error, first, last")

    outdir.mkdir(parents=True, exist_ok=True)

    console.print("[bold]Reading CSV files...[/bold]")
    left_df = pl.read_csv(left, separator=delimiter, infer_schema_length=10000)
    right_df = pl.read_csv(right, separator=delimiter, infer_schema_length=10000)

    if list_columns:
        left_only = [c for c in left_df.columns if c not in right_df.columns]
        right_only = [c for c in right_df.columns if c not in left_df.columns]
        shared = [c for c in left_df.columns if c in right_df.columns]

        console.print("\n[bold]Shared columns[/bold]")
        for c in shared:
            console.print(f"- {c}")

        if left_only:
            console.print("\n[bold]Left only columns[/bold]")
            for c in left_only:
                console.print(f"- {c}")

        if right_only:
            console.print("\n[bold]Right only columns[/bold]")
            for c in right_only:
                console.print(f"- {c}")
        return

    left_keys, right_keys = _resolve_key_columns(
        key,
        key_map,
        pk_map,
        interactive_keys,
        left_df.columns,
        right_df.columns,
    )

    column_mappings = _resolve_column_mappings(column_map, left_df.columns, right_df.columns)
    key_mappings = list(zip(left_keys, right_keys))
    existing_mappings = set(column_mappings)
    for key_mapping in key_mappings:
        if key_mapping not in existing_mappings:
            column_mappings.append(key_mapping)
            existing_mappings.add(key_mapping)

    missing_left = [k for k in left_keys if k not in left_df.columns]
    missing_right = [k for k in right_keys if k not in right_df.columns]
    if missing_left or missing_right:
        message_parts = []
        if missing_left:
            message_parts.append(f"Missing in left: {missing_left}")
        if missing_right:
            message_parts.append(f"Missing in right: {missing_right}")
        raise typer.BadParameter(" | ".join(message_parts))

    key_mapping_set = set(key_mappings)
    compare_mappings = [mapping for mapping in column_mappings if mapping not in key_mapping_set]

    left_df = _normalize(left_df, strip_whitespace=strip_whitespace, case_insensitive=case_insensitive)
    right_df = _normalize(right_df, strip_whitespace=strip_whitespace, case_insensitive=case_insensitive)

    source_row_count = int(left_df.filter(_has_complete_key_expr(left_keys)).height)
    target_row_count = int(right_df.filter(_has_complete_key_expr(right_keys)).height)

    left_keyed = left_df.with_columns(_build_row_key_expr(left_keys).alias("__row_key")).with_columns(
        pl.lit(True).alias("__left_present")
    )
    right_keyed = right_df.with_columns(_build_row_key_expr(right_keys).alias("__row_key")).with_columns(
        pl.lit(True).alias("__right_present")
    )

    left_keyed, left_dupes = _apply_duplicate_strategy(left_keyed, left_keys, "left", strategy, outdir)
    right_keyed, right_dupes = _apply_duplicate_strategy(right_keyed, right_keys, "right", strategy, outdir)

    left_renamed = left_keyed.rename({c: f"left__{c}" for c in left_keyed.columns if c != "__row_key"})
    right_renamed = right_keyed.rename({c: f"right__{c}" for c in right_keyed.columns if c != "__row_key"})

    joined = left_renamed.join(right_renamed, on="__row_key", how="full")

    left_present = pl.col("left____left_present").is_not_null()
    right_present = pl.col("right____right_present").is_not_null()

    row_status = (
        pl.when(~left_present & right_present)
        .then(pl.lit("added"))
        .when(left_present & ~right_present)
        .then(pl.lit("removed"))
        .otherwise(pl.lit("matched"))
        .alias("row_status")
    )

    compare_with_alias = [(left_col, right_col, f"__diff__{idx}") for idx, (left_col, right_col) in enumerate(compare_mappings)]
    diff_exprs = [
        _diff_expr(f"left__{left_col}", f"right__{right_col}", null_equals_empty).alias(alias)
        for left_col, right_col, alias in compare_with_alias
    ]

    with_diffs = joined.with_columns([row_status] + diff_exprs)

    changed_columns_expr = pl.concat_list(
        [
            pl.when(pl.col(alias))
            .then(pl.lit(left_col if left_col == right_col else f"{left_col}->{right_col}"))
            .otherwise(None)
            for left_col, right_col, alias in compare_with_alias
        ]
    ).list.drop_nulls().list.join(",").alias("changed_columns")

    if compare_with_alias:
        with_diffs = with_diffs.with_columns(
            pl.any_horizontal([pl.col(alias) for _, _, alias in compare_with_alias]).fill_null(False).alias("is_changed"),
            changed_columns_expr,
        )
    else:
        with_diffs = with_diffs.with_columns(
            pl.lit(False).alias("is_changed"),
            pl.lit("").alias("changed_columns"),
        )

    key_select_exprs = [
        pl.coalesce([pl.col(f"left__{left_key}"), pl.col(f"right__{right_key}")]).alias(left_key)
        for left_key, right_key in zip(left_keys, right_keys)
    ]

    added_out = with_diffs.filter(pl.col("row_status") == "added").select(
        key_select_exprs + [pl.col(f"right__{right_col}").alias(left_col) for left_col, right_col in compare_mappings]
    )
    removed_out = with_diffs.filter(pl.col("row_status") == "removed").select(
        key_select_exprs + [pl.col(f"left__{left_col}").alias(left_col) for left_col, _ in compare_mappings]
    )
    changed_out = with_diffs.filter((pl.col("row_status") == "matched") & pl.col("is_changed")).select(
        key_select_exprs
        + [pl.col("changed_columns")]
        + [
            expr
            for left_col, right_col in compare_mappings
            for expr in (
                pl.col(f"left__{left_col}").alias(f"{left_col}__left"),
                pl.col(f"right__{right_col}").alias(f"{left_col}__right"),
            )
        ]
    )

    unchanged_out = with_diffs.filter((pl.col("row_status") == "matched") & ~pl.col("is_changed")).select(
        key_select_exprs + [pl.col(f"left__{left_col}").alias(left_col) for left_col, _ in compare_mappings]
    )

    added_out.write_csv(outdir / "added.csv")
    removed_out.write_csv(outdir / "removed.csv")
    changed_out.write_csv(outdir / "changed.csv")
    if include_unchanged:
        unchanged_out.write_csv(outdir / "unchanged.csv")

    summary = {
        "left_file": str(left),
        "right_file": str(right),
        "keys": left_keys,
        "key_mappings": [f"{left_key}={right_key}" for left_key, right_key in zip(left_keys, right_keys)],
        "duplicate_strategy": strategy,
        "left_rows": left_df.height,
        "right_rows": right_df.height,
        "added": added_out.height,
        "removed": removed_out.height,
        "changed": changed_out.height,
        "unchanged": unchanged_out.height,
        "left_duplicate_key_rows": left_dupes.height,
        "right_duplicate_key_rows": right_dupes.height,
        "source_duplicates": left_dupes.height,
        "target_duplicates": right_dupes.height,
        "compare_columns_count": len(compare_mappings),
        "column_mappings": [f"{left_col}={right_col}" for left_col, right_col in column_mappings],
    }

    (outdir / "summary.json").write_text(json.dumps(summary, indent=2), encoding="utf-8")

    if excel:
        _write_excel_report(
            outdir=outdir,
            summary=summary,
            added=added_out,
            removed=removed_out,
            changed=changed_out,
            unchanged=unchanged_out,
            left_dupes=left_dupes,
            right_dupes=right_dupes,
            include_unchanged=include_unchanged,
        )

    if etl_style_report:
        etl_path = _write_etl_style_report(
            outdir=outdir,
            left=left,
            right=right,
            left_columns=left_df.columns,
            right_columns=right_df.columns,
            source_row_count=source_row_count,
            target_row_count=target_row_count,
            left_keys=left_keys,
            right_keys=right_keys,
            column_mappings=column_mappings,
            compare_mappings=compare_mappings,
            diff_aliases=[alias for _, _, alias in compare_with_alias],
            with_diffs=with_diffs,
            added=added_out,
            removed=removed_out,
            left_dupes=left_dupes,
            right_dupes=right_dupes,
        )
        summary["etl_style_report"] = str(etl_path)
        (outdir / "summary.json").write_text(json.dumps(summary, indent=2), encoding="utf-8")

    console.print("[bold green]Comparison complete.[/bold green]")
    console.print(f"Output folder: {outdir}")
    console.print(json.dumps(summary, indent=2))


if __name__ == "__main__":
    app()
