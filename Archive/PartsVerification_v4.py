# -*- coding: utf-8 -*-
"""
Created on Mon Dec 22 15:22:59 2025

@author: ejdiguilio
"""

# file: tools/spend_latest_export.py
from __future__ import annotations

import argparse
import fnmatch
import logging
import sys
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd


# --- Fixed paths per request (can be overridden via CLI) ---
INPUT_DIR = Path(r"C:\Users\ejdiguilio\OneDrive - Vector Security\Desktop\zzzBlank\SpendDatazzzBlank")
OUTPUT_DIR = Path(r"C:\Users\ejdiguilio\OneDrive - Vector Security\Desktop\zzzBlank\SpendDatazzzBlank_output")
DEFAULT_NAME_FILTER = "*zzzBlank*"  # only consider files whose names match this pattern


def setup_logging(level: str = "INFO") -> None:
    logging.basicConfig(
        level=getattr(logging, level.upper(), logging.INFO),
        format="%(asctime)s - %(levelname)s - %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )


def _matches(name: str, pattern: str) -> bool:
    # Case-insensitive fnmatch
    return fnmatch.fnmatchcase(name.lower(), pattern.lower())


def get_latest_file(folder: Path, name_filter: str) -> Optional[Path]:
    """
    Return the most recently modified CSV/XLS/XLSX in 'folder' whose filename matches 'name_filter'.
    Skips Excel temp files (~$).
    """
    if not folder.exists():
        logging.error("Input folder not found: %s", folder)
        return None

    allowed_exts = {".csv", ".xls", ".xlsx"}
    candidates = []
    for p in folder.iterdir():
        if not p.is_file():
            continue
        if p.name.startswith("~$"):  # Excel temp file
            continue
        if p.suffix.lower() not in allowed_exts:
            continue
        if not _matches(p.name, name_filter):
            continue
        candidates.append(p)

    if not candidates:
        logging.error("No files matching pattern '%s' with extensions %s in: %s", name_filter, sorted(allowed_exts), folder)
        return None

    latest = max(candidates, key=lambda q: q.stat().st_mtime)
    return latest


def read_table(path: Path) -> pd.DataFrame:
    """
    Read CSV (auto-detect delimiter with fallbacks) or Excel (first sheet).
    """
    suf = path.suffix.lower()
    if suf == ".csv":
        try:
            return pd.read_csv(path, sep=None, engine="python")
        except Exception:
            for sep in [",", "\t", "|", ";"]:
                try:
                    return pd.read_csv(path, sep=sep)
                except Exception:
                    continue
            return pd.read_csv(path)
    if suf in {".xls", ".xlsx"}:
        xls = pd.ExcelFile(path)
        first_sheet = xls.sheet_names[0] if xls.sheet_names else 0
        return pd.read_excel(path, sheet_name=first_sheet)
    raise ValueError(f"Unsupported file type: {suf}")


def trim_string_cells(df: pd.DataFrame) -> pd.DataFrame:
    """
    Strip leading/trailing whitespace from all object/string columns.
    """
    obj_cols = df.select_dtypes(include=["object", "string"]).columns
    for c in obj_cols:
        df[c] = df[c].map(lambda x: x.strip() if isinstance(x, str) else x)
    return df


def build_out_path(output_dir: Path, source: Path) -> Path:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    stem = source.stem.replace(" ", "_")
    return output_dir / f"{stem}_{ts}.csv"


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="Load the latest matching file from the source folder and export a timestamped CSV to the output folder."
    )
    p.add_argument("--input-dir", type=Path, default=INPUT_DIR, help="Source folder to scan.")
    p.add_argument("--output-dir", type=Path, default=OUTPUT_DIR, help="Destination folder for the CSV.")
    p.add_argument(
        "--name-filter",
        type=str,
        default=DEFAULT_NAME_FILTER,
        help="Filename glob to filter candidates (case-insensitive), e.g. '*zzzBlank*'.",
    )
    p.add_argument("--log-level", type=str, default="INFO", choices=["CRITICAL", "ERROR", "WARNING", "INFO", "DEBUG"])
    return p


def main(argv: Optional[list[str]] = None) -> int:
    args = build_parser().parse_args(argv)
    setup_logging(args.log_level)

    latest = get_latest_file(args.input_dir, args.name_filter)
    if not latest:
        return 2

    logging.info("Latest matching source file: %s", latest)

    try:
        df = read_table(latest)
    except Exception as e:
        logging.error("Failed reading '%s': %s", latest, e)
        return 3

    df = trim_string_cells(df)

    try:
        args.output_dir.mkdir(parents=True, exist_ok=True)
    except Exception as e:
        logging.error("Failed creating output directory '%s': %s", args.output_dir, e)
        return 4

    out_path = build_out_path(args.output_dir, latest)
    try:
        df.to_csv(out_path, index=False)
        logging.info("Wrote: %s (rows=%d, cols=%d)", out_path, len(df), len(df.columns))
    except Exception as e:
        logging.error("Failed writing '%s': %s", out_path, e)
        return 5

    return 0


if __name__ == "__main__":
    sys.exit(main())
