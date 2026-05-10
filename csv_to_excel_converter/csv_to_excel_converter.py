from __future__ import annotations
import argparse
import logging
import os
import sys
from typing import Dict, Iterable, List, Optional

import pandas as pd


def _ensure_openpyxl_installed() -> None:
    try:
        import openpyxl  # noqa: F401
    except ModuleNotFoundError as exc:
        raise ModuleNotFoundError(
            "openpyxl is required to write .xlsx files. "
            "Install it with: pip install openpyxl"
        ) from exc


def setup_logger(log_path: Optional[str] = None) -> logging.Logger:

    logger = logging.getLogger("csv_to_excel_converter")
    logger.setLevel(logging.INFO)

    if logger.handlers:
        return logger

    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    sh = logging.StreamHandler(stream=sys.stdout)
    sh.setLevel(logging.INFO)
    sh.setFormatter(formatter)
    logger.addHandler(sh)

    if log_path:
        fh = logging.FileHandler(log_path, encoding="utf-8")
        fh.setLevel(logging.INFO)
        fh.setFormatter(formatter)
        logger.addHandler(fh)

    return logger


LOGGER = setup_logger()


def normalize_column_name(name: str) -> str:
    return " ".join((name or "").strip().split())


def parse_kv_list(arg: Optional[str]) -> Dict[str, str]:

    if not arg:
        return {}

    mapping: Dict[str, str] = {}
    parts = [p.strip() for p in arg.split(",") if p.strip()]
    for p in parts:
        if "=" not in p:
            raise ValueError(f"Invalid rename entry: '{p}'. Expected key=value")
        k, v = p.split("=", 1)
        k = normalize_column_name(k)
        v = normalize_column_name(v)
        if not k:
            raise ValueError(f"Invalid rename entry: '{p}'. Empty key")
        mapping[k] = v
    return mapping


def parse_list(arg: Optional[str]) -> List[str]:
    if not arg:
        return []
    return [x.strip() for x in arg.split(",") if x.strip()]


def resolve_output_path(input_path: str, output: Optional[str]) -> str:
    if output:
        return output

    base, _ = os.path.splitext(input_path)
    return f"{base}.xlsx"


def read_csv_normalize(
    input_path: str,
    *,
    na_values: Iterable[str],
) -> pd.DataFrame:
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"Input file not found: {input_path}")
    if not os.path.isfile(input_path):
        raise ValueError(f"Input path is not a file: {input_path}")

    try:
        LOGGER.info(f"Reading CSV: {input_path}")
        df = pd.read_csv(
            input_path,
            na_values=list(na_values),
            dtype=str,  
            keep_default_na=True,
            encoding_errors="replace",
        )
    except Exception as exc:
        raise ValueError(f"Failed to read CSV '{input_path}': {exc}") from exc

    if df.empty:
        raise ValueError(f"CSV is empty (no rows): {input_path}")

    df.columns = [normalize_column_name(c) for c in df.columns]
    return df


def apply_renames(df: pd.DataFrame, rename_map: Dict[str, str]) -> pd.DataFrame:
    if not rename_map:
        return df

    existing = {k: v for k, v in rename_map.items() if k in df.columns}
    missing = [k for k in rename_map.keys() if k not in df.columns]

    if missing:
        LOGGER.warning(f"Rename skipped for missing columns: {missing}")

    if existing:
        LOGGER.info(f"Applying renames for columns: {list(existing.keys())}")
        df = df.rename(columns=existing)

    return df


def parse_dates_in_columns(df: pd.DataFrame, date_columns: Iterable[str]) -> pd.DataFrame:
    for col in date_columns:
        if col not in df.columns:
            LOGGER.warning(f"Date parsing skipped: column not found: {col}")
            continue

        try:
            LOGGER.info(f"Parsing dates in column: {col}")
            df[col] = pd.to_datetime(df[col], errors="coerce")
        except Exception as exc:
            LOGGER.warning(f"Failed date parsing for column '{col}': {exc}")

    return df


def post_process_missing_values(df: pd.DataFrame) -> pd.DataFrame:

    obj_cols = df.columns[df.dtypes == object]
    for col in obj_cols:
        series = df[col]
        df[col] = series.replace({"nan": pd.NA, "NaN": pd.NA, "None": pd.NA})
    return df


def export_to_excel(df: pd.DataFrame, output_path: str, sheet_name: str) -> None:
    try:
        LOGGER.info(f"Writing Excel: {output_path} (sheet: {sheet_name})")
        df.to_excel(output_path, index=False, sheet_name=sheet_name)
    except Exception as exc:
        raise ValueError(f"Failed to write Excel '{output_path}': {exc}") from exc


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="CSV -> Excel converter (pandas/openpyxl)")
    parser.add_argument("--input", "-i", required=True, help="Path to input CSV file")
    parser.add_argument("--output", "-o", default=None, help="Path to output .xlsx (default: input basename.xlsx)")
    parser.add_argument("--sheet-name", default="Sheet1", help="Excel sheet name (default: Sheet1)")
    parser.add_argument(
        "--date-columns",
        default=None,
        help="Comma-separated list of column names to parse as dates (e.g., published,created_at)",
    )
    parser.add_argument(
        "--rename",
        default=None,
        help="Comma-separated renames in key=value format (e.g., Old=New,Old2=New2)",
    )
    parser.add_argument(
        "--na-values",
        default="",
        help=(
            "Comma-separated list of extra tokens to treat as missing values. "
            "Common tokens are already handled by pandas; add yours here. "
            "Example: "
        ),
    )
    parser.add_argument(
        "--log-file",
        default=None,
        help="Optional path to write a log file in addition to stdout",
    )

    args = parser.parse_args(argv)

    if args.log_file:

        global LOGGER
        LOGGER = setup_logger(args.log_file)

    input_path = args.input
    output_path = resolve_output_path(input_path, args.output)

    try:
        na_tokens = parse_list(args.na_values)
        na_tokens = [
            *na_tokens,
            "",
        ]

        df = read_csv_normalize(input_path, na_values=na_tokens)

        rename_map = {}
        if args.rename:
            rename_map = parse_kv_list(args.rename)
        df = apply_renames(df, rename_map)

        date_columns = parse_list(args.date_columns)
        if date_columns:
            df = parse_dates_in_columns(df, date_columns)

        df = post_process_missing_values(df)

        _ensure_openpyxl_installed()
        export_to_excel(df, output_path=output_path, sheet_name=args.sheet_name)


        LOGGER.info("Done.")
        return 0

    except FileNotFoundError as exc:
        LOGGER.error(str(exc))
        return 2
    except ValueError as exc:
        LOGGER.error(str(exc))
        return 3
    except Exception as exc:
        LOGGER.exception(f"Unexpected error: {exc}")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())

