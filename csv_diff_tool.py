from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
from typing import List, Optional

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


def _resolve_keys(
    provided_keys: Optional[List[str]],
    interactive_keys: bool,
    left_columns: List[str],
    right_columns: List[str],
) -> List[str]:
    if provided_keys:
        return _strip_list(provided_keys)

    if not interactive_keys:
        raise typer.BadParameter("At least one --key is required. Use --interactive-keys to pick keys interactively.")

    shared = [c for c in left_columns if c in right_columns]
    console.print("\n[bold]Shared columns available for key selection:[/bold]")
    for idx, col in enumerate(shared, start=1):
        console.print(f"  {idx}. {col}")

    raw = typer.prompt("Enter key columns (comma-separated), e.g. id or company,region,account_id")
    return _parse_comma_keys(raw)


def _apply_duplicate_strategy(
    keyed_df: pl.DataFrame,
    side: str,
    strategy: str,
    outdir: Path,
) -> tuple[pl.DataFrame, pl.DataFrame]:
    dupes = (
        keyed_df.group_by("__row_key")
        .len()
        .filter(pl.col("len") > 1)
        .join(keyed_df, on="__row_key", how="inner")
    )

    if dupes.height > 0:
        dupes.write_csv(outdir / f"duplicate_keys_{side}.csv")

    if dupes.height == 0:
        return keyed_df, dupes

    if strategy == "error":
        raise typer.BadParameter(
            f"Duplicate keys found in {side} file. See {outdir / f'duplicate_keys_{side}.csv'} or use --duplicate-strategy first/last."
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
    keys: List[str],
    shared_columns: List[str],
    compare_columns: List[str],
    with_diffs: pl.DataFrame,
    added: pl.DataFrame,
    removed: pl.DataFrame,
) -> Path:
    primary_key_expr = pl.concat_str(
        [pl.coalesce([pl.col(f"left__{k}"), pl.col(f"right__{k}")]).cast(pl.Utf8) for k in keys],
        separator="|",
    ).alias("Primary_Key")

    matched = with_diffs.filter(pl.col("row_status") == "matched")

    # Count_Validation
    count_validation = pl.DataFrame(
        {
            "Metric": [
                "ETL DATA COMPARISON - COUNT VALIDATION",
                "Source Row Count",
                "Target Row Count",
                "Matched Row Count",
                "Changed Row Count",
                "Unchanged Row Count",
                "Source Only Row Count",
                "Target Only Row Count",
            ],
            "Value": [
                "",
                str(int(with_diffs.select(pl.col("left____left_present").is_not_null().sum()).item())),
                str(int(with_diffs.select(pl.col("right____right_present").is_not_null().sum()).item())),
                str(int(matched.height)),
                str(int(with_diffs.filter((pl.col("row_status") == "matched") & pl.col("is_changed")).height)),
                str(int(with_diffs.filter((pl.col("row_status") == "matched") & ~pl.col("is_changed")).height)),
                str(int(removed.height)),
                str(int(added.height)),
            ],
            "Status": ["", "", "", "", "", "", "", ""],
        }
    )

    # Column_Mapping
    column_mapping = pl.DataFrame(
        {
            "#": list(range(1, len(shared_columns) + 1)),
            "Source_Column": shared_columns,
            "Target_Column": shared_columns,
        }
    )

    # Column_Level_Validation
    column_level_rows = []
    total_compared = int(matched.height)
    for idx, col in enumerate(shared_columns, start=1):
        if col in compare_columns:
            mismatch_count = int(matched.select(pl.col(f"__diff__{col}").fill_null(False).sum()).item())
        else:
            mismatch_count = 0
        match_count = total_compared - mismatch_count
        match_pct = 100.0 if total_compared == 0 else round((match_count / total_compared) * 100, 2)
        status = "PASS" if mismatch_count == 0 else "FAIL"
        column_level_rows.append(
            {
                "#": idx,
                "Source_Column": col,
                "Target_Column": col,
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
    for col in shared_columns:
        status_expr = pl.lit("PASS")
        if col in compare_columns:
            status_expr = pl.when(pl.col(f"__diff__{col}").fill_null(False)).then(pl.lit("FAIL")).otherwise(pl.lit("PASS"))

        detail_parts.append(
            matched.select(
                [
                    primary_key_expr,
                    pl.lit(col).alias("Source_Column"),
                    pl.lit(col).alias("Target_Column"),
                    pl.col(f"left__{col}").cast(pl.Utf8).alias("Source_Value"),
                    pl.col(f"right__{col}").cast(pl.Utf8).alias("Target_Value"),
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
        pl.concat_str([pl.col(k).cast(pl.Utf8) for k in keys], separator="|").alias("Primary_Key_Value")
    ).select(["Primary_Key_Value"] + removed.columns)

    target_only = added.with_columns(
        pl.concat_str([pl.col(k).cast(pl.Utf8) for k in keys], separator="|").alias("Primary_Key_Value")
    ).select(["Primary_Key_Value"] + added.columns)

    etl_name = f"ETL_Data_Comparison_Results_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx"
    report_path = outdir / etl_name
    workbook = xlsxwriter.Workbook(str(report_path))
    try:
        _write_sheet(workbook, "Count_Validation", count_validation)
        _write_sheet(workbook, "Column_Level_Validation", column_level_validation)
        _write_sheet(workbook, "Data_Comparison_Detail", data_comparison_detail)
        _write_sheet(workbook, "Mismatch_Only", mismatch_only)
        _write_sheet(workbook, "Source_Only_Records", source_only)
        _write_sheet(workbook, "Target_Only_Records", target_only)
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

    keys = _resolve_keys(key, interactive_keys, left_df.columns, right_df.columns)

    missing_left = [k for k in keys if k not in left_df.columns]
    missing_right = [k for k in keys if k not in right_df.columns]
    if missing_left or missing_right:
        message_parts = []
        if missing_left:
            message_parts.append(f"Missing in left: {missing_left}")
        if missing_right:
            message_parts.append(f"Missing in right: {missing_right}")
        raise typer.BadParameter(" | ".join(message_parts))

    shared_columns = [c for c in left_df.columns if c in right_df.columns]
    compare_columns = [c for c in shared_columns if c not in keys]

    left_df = _normalize(left_df, strip_whitespace=strip_whitespace, case_insensitive=case_insensitive)
    right_df = _normalize(right_df, strip_whitespace=strip_whitespace, case_insensitive=case_insensitive)

    left_keyed = left_df.with_columns(_build_row_key_expr(keys).alias("__row_key")).with_columns(
        pl.lit(True).alias("__left_present")
    )
    right_keyed = right_df.with_columns(_build_row_key_expr(keys).alias("__row_key")).with_columns(
        pl.lit(True).alias("__right_present")
    )

    left_keyed, left_dupes = _apply_duplicate_strategy(left_keyed, "left", strategy, outdir)
    right_keyed, right_dupes = _apply_duplicate_strategy(right_keyed, "right", strategy, outdir)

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

    diff_exprs = [
        _diff_expr(f"left__{c}", f"right__{c}", null_equals_empty).alias(f"__diff__{c}") for c in compare_columns
    ]

    with_diffs = joined.with_columns([row_status] + diff_exprs)

    changed_columns_expr = pl.concat_list(
        [
            pl.when(pl.col(f"__diff__{c}")).then(pl.lit(c)).otherwise(None)
            for c in compare_columns
        ]
    ).list.drop_nulls().list.join(",").alias("changed_columns")

    if compare_columns:
        with_diffs = with_diffs.with_columns(
            pl.any_horizontal([pl.col(f"__diff__{c}") for c in compare_columns]).fill_null(False).alias("is_changed"),
            changed_columns_expr,
        )
    else:
        with_diffs = with_diffs.with_columns(
            pl.lit(False).alias("is_changed"),
            pl.lit("").alias("changed_columns"),
        )

    key_select_exprs = [pl.coalesce([pl.col(f"left__{k}"), pl.col(f"right__{k}")]).alias(k) for k in keys]

    added_out = with_diffs.filter(pl.col("row_status") == "added").select(
        key_select_exprs + [pl.col(f"right__{c}").alias(c) for c in compare_columns]
    )
    removed_out = with_diffs.filter(pl.col("row_status") == "removed").select(
        key_select_exprs + [pl.col(f"left__{c}").alias(c) for c in compare_columns]
    )
    changed_out = with_diffs.filter((pl.col("row_status") == "matched") & pl.col("is_changed")).select(
        key_select_exprs
        + [pl.col("changed_columns")]
        + [
            expr
            for c in compare_columns
            for expr in (pl.col(f"left__{c}").alias(f"{c}__left"), pl.col(f"right__{c}").alias(f"{c}__right"))
        ]
    )

    unchanged_out = with_diffs.filter((pl.col("row_status") == "matched") & ~pl.col("is_changed")).select(
        key_select_exprs + [pl.col(f"left__{c}").alias(c) for c in compare_columns]
    )

    added_out.write_csv(outdir / "added.csv")
    removed_out.write_csv(outdir / "removed.csv")
    changed_out.write_csv(outdir / "changed.csv")
    if include_unchanged:
        unchanged_out.write_csv(outdir / "unchanged.csv")

    summary = {
        "left_file": str(left),
        "right_file": str(right),
        "keys": keys,
        "duplicate_strategy": strategy,
        "left_rows": left_df.height,
        "right_rows": right_df.height,
        "added": added_out.height,
        "removed": removed_out.height,
        "changed": changed_out.height,
        "unchanged": unchanged_out.height,
        "left_duplicate_key_rows": left_dupes.height,
        "right_duplicate_key_rows": right_dupes.height,
        "compare_columns_count": len(compare_columns),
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
            keys=keys,
            shared_columns=shared_columns,
            compare_columns=compare_columns,
            with_diffs=with_diffs,
            added=added_out,
            removed=removed_out,
        )
        summary["etl_style_report"] = str(etl_path)
        (outdir / "summary.json").write_text(json.dumps(summary, indent=2), encoding="utf-8")

    console.print("[bold green]Comparison complete.[/bold green]")
    console.print(f"Output folder: {outdir}")
    console.print(json.dumps(summary, indent=2))


if __name__ == "__main__":
    app()
