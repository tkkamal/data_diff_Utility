from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path
import tkinter as tk
from tkinter import filedialog

import polars as pl
import streamlit as st

st.set_page_config(page_title="CSV Diff Utility", page_icon="CSV", layout="wide")
st.title("CSV Diff Utility")
st.caption("Compare two CSV files, pick key columns, and run diff from a simple local UI.")
st.caption(f"Runtime Python: {sys.executable}")

base_dir = Path(__file__).resolve().parent

with st.sidebar:
    st.header("Options")
    delimiter = st.text_input("Delimiter", value=",")
    outdir = st.text_input("Output folder", value="output_ui")
    duplicate_strategy = st.selectbox("Duplicate strategy", options=["error", "first", "last"], index=1)
    st.caption("Use first or last if your files can contain duplicate key combinations.")
    include_unchanged = st.checkbox("Include unchanged", value=False)
    excel = st.checkbox("Generate Excel report", value=True)
    etl_style_report = st.checkbox("Generate ETL style report", value=True)
    strip_whitespace = st.checkbox("Strip whitespace", value=True)
    case_insensitive = st.checkbox("Case insensitive", value=False)
    null_equals_empty = st.checkbox("Treat null and empty as equal", value=False)
    if st.button("Reset All"):
        for state_key in list(st.session_state.keys()):
            del st.session_state[state_key]
        st.rerun()

if "left_path" not in st.session_state:
    st.session_state.left_path = str(base_dir / "data" / "old.csv")
if "right_path" not in st.session_state:
    st.session_state.right_path = str(base_dir / "data" / "new.csv")

col_a, col_b = st.columns(2)


def _load_columns(path: Path, sep: str) -> list[str]:
    return pl.read_csv(path, separator=sep, n_rows=0).columns


def _duplicate_row_count(df: pl.DataFrame, keys: list[str]) -> int:
    if not keys:
        return 0
    dupes = df.group_by(keys).len().filter(pl.col("len") > 1)
    if dupes.height == 0:
        return 0
    return int(dupes["len"].sum())


def _suggest_additional_keys(
    left_file: Path,
    right_file: Path,
    delimiter: str,
    selected_keys: list[str],
    shared_columns: list[str],
) -> list[tuple[str, int]]:
    candidates = [c for c in shared_columns if c not in selected_keys]
    if not candidates:
        return []

    left_df = pl.read_csv(left_file, separator=delimiter, infer_schema_length=2000)
    right_df = pl.read_csv(right_file, separator=delimiter, infer_schema_length=2000)

    ranked: list[tuple[str, int]] = []
    for col in candidates:
        trial_keys = selected_keys + [col]
        score = _duplicate_row_count(left_df, trial_keys) + _duplicate_row_count(right_df, trial_keys)
        ranked.append((col, score))

    ranked.sort(key=lambda x: (x[1], x[0]))
    return ranked[:5]


def _browse_csv_file(initial_dir: Path) -> str:
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    selected = filedialog.askopenfilename(
        title="Select CSV file",
        initialdir=str(initial_dir),
        filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
    )
    root.destroy()
    return selected


if "left_columns" not in st.session_state:
    st.session_state.left_columns = []
if "right_columns" not in st.session_state:
    st.session_state.right_columns = []
if "shared_columns" not in st.session_state:
    st.session_state.shared_columns = []
if "column_mapping_rows" not in st.session_state:
    st.session_state.column_mapping_rows = 1

source_path_col, source_browse_col = st.columns([5, 1])
with source_path_col:
    st.text_input(
        "Source file path (left/original CSV)",
        key="left_path",
    )
with source_browse_col:
    st.write("")
    st.write("")
    if st.button("Browse source"):
        try:
            picked = _browse_csv_file(base_dir)
            if picked:
                st.session_state.left_path = picked
                st.rerun()
        except Exception as exc:
            st.error(f"Could not open file dialog: {exc}")

target_path_col, target_browse_col = st.columns([5, 1])
with target_path_col:
    st.text_input(
        "Target file path (right/new CSV)",
        key="right_path",
    )
with target_browse_col:
    st.write("")
    st.write("")
    if st.button("Browse target"):
        try:
            picked = _browse_csv_file(base_dir)
            if picked:
                st.session_state.right_path = picked
                st.rerun()
        except Exception as exc:
            st.error(f"Could not open file dialog: {exc}")

load_clicked = st.button("Load columns")
if load_clicked:
    try:
        if len(delimiter) != 1:
            raise ValueError("Delimiter must be exactly one character.")

        left_file = Path(st.session_state.left_path)
        right_file = Path(st.session_state.right_path)

        if not left_file.exists():
            raise FileNotFoundError(f"Left file not found: {left_file}")
        if not right_file.exists():
            raise FileNotFoundError(f"Right file not found: {right_file}")

        left_columns = _load_columns(left_file, delimiter)
        right_columns = _load_columns(right_file, delimiter)
        shared_columns = [c for c in left_columns if c in right_columns]

        st.session_state.left_columns = left_columns
        st.session_state.right_columns = right_columns
        st.session_state.shared_columns = shared_columns
        st.session_state.column_mapping_rows = 1

        st.success("Columns loaded successfully.")
    except Exception as exc:
        st.error(str(exc))

with col_a:
    st.subheader("Left file columns")
    if st.session_state.left_columns:
        st.write(st.session_state.left_columns)
    else:
        st.info("Load columns to preview.")

with col_b:
    st.subheader("Right file columns")
    if st.session_state.right_columns:
        st.write(st.session_state.right_columns)
    else:
        st.info("Load columns to preview.")

use_column_mapping = st.checkbox("Map source and target columns", value=False)

selected_keys: list[str] = []
selected_column_maps: list[tuple[str, str]] = []
selected_pk_maps: list[tuple[str, str]] = []

if use_column_mapping:
    st.subheader("Column Mappings")
    st.caption("Map source and target columns, and mark rows that are part of the primary key.")

    control_col_a, control_col_b = st.columns(2)
    with control_col_a:
        if st.button("Add mapping row"):
            st.session_state.column_mapping_rows += 1
            st.rerun()
    with control_col_b:
        if st.button("Remove mapping row") and st.session_state.column_mapping_rows > 1:
            st.session_state.column_mapping_rows -= 1
            st.rerun()

    left_options = [""] + st.session_state.left_columns
    right_options = [""] + st.session_state.right_columns

    for idx in range(st.session_state.column_mapping_rows):
        row_left, row_right, row_pk = st.columns([2, 2, 1])
        with row_left:
            left_col = st.selectbox(
                f"Source column {idx + 1}",
                options=left_options,
                key=f"column_map_left_{idx}",
            )
        with row_right:
            right_col = st.selectbox(
                f"Target column {idx + 1}",
                options=right_options,
                key=f"column_map_right_{idx}",
            )
        with row_pk:
            is_pk = st.checkbox(
                "PK",
                key=f"column_map_pk_{idx}",
            )

        if left_col and right_col:
            selected_column_maps.append((left_col, right_col))
            if is_pk:
                selected_pk_maps.append((left_col, right_col))
else:
    selected_keys = st.multiselect(
        "Select key columns (from shared columns)",
        options=st.session_state.shared_columns,
    )

run_clicked = st.button("Submit and run diff")
if run_clicked:
    try:
        if len(delimiter) != 1:
            raise ValueError("Delimiter must be exactly one character.")
        if use_column_mapping:
            if not selected_column_maps:
                raise ValueError("Add at least one source-to-target column mapping.")
            if not selected_pk_maps:
                raise ValueError("Select at least one mapped row as primary key.")
            if len({left_col for left_col, _ in selected_column_maps}) != len(selected_column_maps):
                raise ValueError("Each source column can only be mapped once.")
            if len({right_col for _, right_col in selected_column_maps}) != len(selected_column_maps):
                raise ValueError("Each target column can only be mapped once.")
            if len({left_col for left_col, _ in selected_pk_maps}) != len(selected_pk_maps):
                raise ValueError("Each source PK column can only be selected once.")
            if len({right_col for _, right_col in selected_pk_maps}) != len(selected_pk_maps):
                raise ValueError("Each target PK column can only be selected once.")
        elif not selected_keys:
            raise ValueError("Select at least one key column.")

        left_file = Path(st.session_state.left_path)
        right_file = Path(st.session_state.right_path)
        if not left_file.exists():
            raise FileNotFoundError(f"Left file not found: {left_file}")
        if not right_file.exists():
            raise FileNotFoundError(f"Right file not found: {right_file}")

        output_dir = Path(outdir)

        cmd = [
            sys.executable,
            str(base_dir / "csv_diff_tool.py"),
            "--left",
            str(left_file),
            "--right",
            str(right_file),
            "--outdir",
            str(output_dir),
            "--delimiter",
            delimiter,
            "--duplicate-strategy",
            duplicate_strategy,
        ]

        if use_column_mapping:
            for left_col, right_col in selected_column_maps:
                cmd.extend(["--column-map", f"{left_col}={right_col}"])
            for left_key, right_key in selected_pk_maps:
                cmd.extend(["--pk-map", f"{left_key}={right_key}"])
        else:
            for key_col in selected_keys:
                cmd.extend(["--key", key_col])

        if include_unchanged:
            cmd.append("--include-unchanged")
        if excel:
            cmd.append("--excel")
        if etl_style_report:
            cmd.append("--etl-style-report")
        if not strip_whitespace:
            cmd.append("--no-strip-whitespace")
        if case_insensitive:
            cmd.append("--case-insensitive")
        if null_equals_empty:
            cmd.append("--null-equals-empty")

        result = subprocess.run(cmd, cwd=str(base_dir), capture_output=True, text=True)

        if result.returncode != 0:
            st.error("Diff run failed.")
            combined_output = (result.stdout or "") + "\n" + (result.stderr or "")
            if "Duplicate keys found" in combined_output:
                st.warning(
                    "Duplicate key combinations were found. In the sidebar, set Duplicate strategy to first or last, "
                    "or choose additional key columns to make keys unique."
                )
                if not use_column_mapping:
                    try:
                        suggestions = _suggest_additional_keys(
                            left_file=left_file,
                            right_file=right_file,
                            delimiter=delimiter,
                            selected_keys=selected_keys,
                            shared_columns=st.session_state.shared_columns,
                        )
                        if suggestions:
                            st.info("Suggested extra key columns (best first):")
                            for col, score in suggestions:
                                if score == 0:
                                    st.write(f"- {col} (makes key unique in both files)")
                                else:
                                    st.write(f"- {col} (remaining duplicate rows after adding: {score})")
                    except Exception as suggest_exc:
                        st.caption(f"Could not compute key suggestions: {suggest_exc}")
            if result.stdout:
                st.code(result.stdout)
            if result.stderr:
                st.code(result.stderr)
        else:
            st.success("Diff completed successfully.")
            summary_path = output_dir / "summary.json"
            if summary_path.exists():
                summary = json.loads(summary_path.read_text(encoding="utf-8"))
                st.subheader("Summary")
                st.json(summary)

            st.subheader("Output files")
            if output_dir.exists():
                files = sorted([p.name for p in output_dir.iterdir() if p.is_file()])
                st.write(files)
            if result.stdout:
                st.subheader("CLI output")
                st.code(result.stdout)
    except Exception as exc:
        st.error(str(exc))
