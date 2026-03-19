# -*- coding: utf-8 -*-
"""
Created on Mon Dec 22 14:54:25 2025

@author: ejdiguilio
"""

import argparse
import sys
import time
from pathlib import Path
from hashlib import sha1
from typing import Dict, Tuple, Any, List, Optional

import pandas as pd

# -------------------------------------------------------------------
# CONFIGURATION
# -------------------------------------------------------------------

MIN_BATCH_ROWS = 150
MAX_BATCH_ROWS = 350
TARGET_THROUGHPUT = 1800  # rows/hour target

DEFAULT_CONF_THRESHOLDS = {
    "auto_verify": 0.98,
    "manual_review": 0.90,
}

BRAND_THRESHOLDS = {
    # Example brand-specific overrides if desired:
    # "SIEMENS": {"auto_verify": 0.97, "manual_review": 0.90},
    # "EATON":   {"auto_verify": 0.98, "manual_review": 0.92},
    "_DEFAULT": DEFAULT_CONF_THRESHOLDS,
}

# Column names in your workbook
COL_SUPPLIER = "Supplier"
COL_PN_ORIGINAL = "Original Part Number"
COL_PN_REVISED = "Revised Part Number"
COL_DESCRIPTION = "Description"
COL_MANUFACTURER = "Manufacturer"

# Verification columns we will manage
VERIFICATION_COLUMNS = [
    "VerifiedMPN",
    "VerifiedManufacturer",
    "ConciseDescription",
    "AltSuperseded",
    "Source",
    "Confidence",
    "Status",
    "VerificationNotes",
]

# Duplicate-tracking columns
DUP_COL_NORMKEY = "NormKey"
DUP_COL_DUP_OF = "DuplicateOf"
DUP_COL_DUP_COUNT = "DuplicateCount"

# In-memory cache for deterministic reuse
CacheKey = Tuple[str, str]  # (normalized_brand, normalized_pn)
cache: Dict[CacheKey, Dict[str, Any]] = {}


# -------------------------------------------------------------------
# NORMALIZATION & UTILS
# -------------------------------------------------------------------

def normalize_brand(brand: Any) -> str:
    if not isinstance(brand, str):
        return ""
    return brand.strip().upper()


def normalize_part(pn: Any) -> str:
    if not isinstance(pn, str):
        return ""
    return (
        pn.strip()
        .upper()
        .replace(" ", "")
        .replace("-", "")
    )


def make_normkey(brand: Any, pn: Any) -> str:
    return f"{normalize_brand(brand)}|{normalize_part(pn)}"


def get_brand_thresholds(brand: Any) -> Dict[str, float]:
    b = normalize_brand(brand)
    if b in BRAND_THRESHOLDS:
        return BRAND_THRESHOLDS[b]
    return BRAND_THRESHOLDS["_DEFAULT"]


def compute_spec_sig(specs: Dict[str, Any]) -> str:
    """
    Compute SHA-1 signature over canonical spec fields.
    Expand/correct spec keys as your parsing improves.
    """
    keys = ["voltage", "form", "protocol", "listing", "mount", "temp", "environment"]
    normalized = "|".join(str(specs.get(k, "")).upper().strip() for k in keys)
    return sha1(normalized.encode("utf-8")).hexdigest()


# -------------------------------------------------------------------
# DUPLICATE DETECTION
# -------------------------------------------------------------------

def annotate_duplicates(df: pd.DataFrame) -> None:
    """
    Adds:
      - NormKey: normalized (Brand, PN)
      - DuplicateCount: how many rows share that NormKey
      - DuplicateOf: index of primary row (first occurrence) if this row is a duplicate
    """
    if DUP_COL_NORMKEY not in df.columns:
        df[DUP_COL_NORMKEY] = df.apply(
            lambda r: make_normkey(
                r.get(COL_MANUFACTURER, ""),
                r.get(COL_PN_ORIGINAL, "")
            ),
            axis=1,
        )

    grp = df.groupby(DUP_COL_NORMKEY, dropna=False)
    dup_counts = grp[DUP_COL_NORMKEY].transform("count")
    df[DUP_COL_DUP_COUNT] = dup_counts

    primary_index_map: Dict[str, int] = {}
    for normkey, indices in grp.groups.items():
        idx_list = sorted(indices)
        if not idx_list:
            continue
        primary_index_map[normkey] = idx_list[0]

    def _dup_of(row):
        nk = row[DUP_COL_NORMKEY]
        count = row[DUP_COL_DUP_COUNT]
        idx = row.name
        if pd.isna(nk) or count <= 1:
            return pd.NA
        primary = primary_index_map.get(nk)
        if primary is None or primary == idx:
            return pd.NA
        return primary

    df[DUP_COL_DUP_OF] = df.apply(_dup_of, axis=1)


# -------------------------------------------------------------------
# CACHE ACCESS
# -------------------------------------------------------------------

def cache_lookup(brand: Any, pn: Any) -> Optional[Dict[str, Any]]:
    key = (normalize_brand(brand), normalize_part(pn))
    return cache.get(key)


def cache_store(brand: Any, pn: Any, result: Dict[str, Any]) -> None:
    key = (normalize_brand(brand), normalize_part(pn))
    cache[key] = result


# -------------------------------------------------------------------
# LOOKUP & MATCHING (TODO: Plug real data sources here)
# -------------------------------------------------------------------

def lookup_candidates(brand: Any, pn: Any, description: Any) -> List[Dict[str, Any]]:
    """
    TODO: This is where you connect manufacturer/distributor catalogs.

    Each candidate should ideally include:
      - "mpn": candidate part number
      - "manufacturer": canonical manufacturer name
      - "description": concise/official description
      - "specs": dict of key specs for SpecSig
      - "alt": alternate/superseded PN if known
      - "source": e.g., "SIEMENS CATALOG", "ADI", etc.

    For now, we return an empty list so every row becomes Needs Review.
    """
    return []


def select_best_candidate(brand: Any, pn: Any, description: Any,
                          candidates: List[Dict[str, Any]]) -> Tuple[Optional[Dict[str, Any]], float]:
    """
    Given candidate list, choose best and return (candidate, score_in_0_to_1).

    TODO: Replace this with real fuzzy scoring (e.g. rapidfuzz).
    """
    if not candidates:
        return None, 0.0

    best_cand = candidates[0]
    return best_cand, 0.5  # dummy medium score to force Needs Review


# -------------------------------------------------------------------
# ROW-LEVEL VERIFICATION
# -------------------------------------------------------------------

def build_default_result(note: str) -> Dict[str, Any]:
    return {
        "VerifiedMPN": None,
        "VerifiedManufacturer": None,
        "ConciseDescription": None,
        "AltSuperseded": None,
        "Source": None,
        "Confidence": 0.0,
        "Status": "Needs Review",
        "VerificationNotes": note,
    }


def decide_verification_for_row(df: pd.DataFrame, idx: int) -> Dict[str, Any]:
    row = df.loc[idx]
    brand = row.get(COL_MANUFACTURER, "")
    pn = row.get(COL_PN_ORIGINAL, "")
    desc = row.get(COL_DESCRIPTION, "")

    # 1) Obvious missing data
    if not isinstance(pn, str) or pn.strip() == "":
        return build_default_result("Missing or invalid part number")
    if not isinstance(brand, str) or brand.strip() == "":
        return build_default_result("Missing or invalid manufacturer")

    # 2) Duplicate optimization
    dup_of = row.get(DUP_COL_DUP_OF, pd.NA)
    if pd.notna(dup_of):
        primary_idx = int(dup_of)
        if "Status" in df.columns:
            primary_status = df.at[primary_idx, "Status"]
        else:
            primary_status = None

        if primary_status in ("Verified", "Revised"):
            result = {
                col: df.at[primary_idx, col] if col in df.columns else None
                for col in VERIFICATION_COLUMNS
            }
            if not result:
                return build_default_result("Duplicate of row with no verification yet")
            result["VerificationNotes"] = f"Duplicate of row {primary_idx}"
            return result

    # 3) Deterministic cache
    cached = cache_lookup(brand, pn)
    if cached is not None:
        cached_copy = dict(cached)
        cached_copy.setdefault("VerificationNotes", "Reused cached verification")
        return cached_copy

    # 4) External lookup (stub)
    candidates = lookup_candidates(brand, pn, desc)
    best, score = select_best_candidate(brand, pn, desc, candidates)

    thresholds = get_brand_thresholds(brand)
    auto_thr = thresholds["auto_verify"]
    manual_thr = thresholds["manual_review"]

    if best is None:
        result = build_default_result("No suitable candidates found in catalogs")
        cache_store(brand, pn, result)
        return result

    specs = best.get("specs", {}) or {}
    _specsig = compute_spec_sig(specs) if specs else None  # prepared for future use

    if score >= auto_thr:
        status = "Verified"
        note = "Auto-verified based on high confidence match"
    elif score >= manual_thr:
        status = "Needs Review"
        note = "Medium confidence match; manual review recommended"
    else:
        status = "Needs Review"
        note = "Low confidence match; hold for manual verification"

    result = {
        "VerifiedMPN": best.get("mpn"),
        "VerifiedManufacturer": best.get("manufacturer", brand),
        "ConciseDescription": best.get("description", desc),
        "AltSuperseded": best.get("alt", None),
        "Source": best.get("source", "unknown"),
        "Confidence": float(score),
        "Status": status,
        "VerificationNotes": note,
    }

    cache_store(brand, pn, result)
    return result


# -------------------------------------------------------------------
# BATCH LOOP & METRICS
# -------------------------------------------------------------------

def ensure_verification_columns(df: pd.DataFrame) -> None:
    for col in VERIFICATION_COLUMNS:
        if col not in df.columns:
            df[col] = pd.NA


def get_unverified_indices(df: pd.DataFrame) -> List[int]:
    """
    Unverified = not clearly done.
    We treat Status == 'Verified' or 'Revised' as done.
    """
    if "Status" not in df.columns:
        return list(df.index)

    status = df["Status"].fillna("")
    processed_mask = status.isin(["Verified", "Revised"])
    return df.index[~processed_mask].tolist()


def adjust_batch_size(prev_size: int, prev_throughput: float) -> int:
    size = prev_size
    if prev_throughput < TARGET_THROUGHPUT and prev_size < MAX_BATCH_ROWS:
        size = min(MAX_BATCH_ROWS, prev_size + 50)
    elif prev_throughput > TARGET_THROUGHPUT and prev_size > MIN_BATCH_ROWS:
        size = max(MIN_BATCH_ROWS, prev_size - 50)
    return size


def save_batch_workbook(df: pd.DataFrame,
                        version_log: List[Dict[str, Any]],
                        batch_num: int,
                        output_base: Path) -> None:
    out_name = output_base.with_name(
        f"{output_base.stem} – v2.9.6_Batch{batch_num}.xlsx"
    )
    version_df = pd.DataFrame(version_log)

    status = df["Status"].fillna("")
    metrics = {
        "TotalRows": [len(df)],
        "Verified": [int((status == "Verified").sum())],
        "Revised": [int((status == "Revised").sum())],
        "NeedsReview": [int((status == "Needs Review").sum())],
    }
    metrics_df = pd.DataFrame(metrics)

    with pd.ExcelWriter(out_name, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="MainData", index=False)
        metrics_df.to_excel(writer, sheet_name="BatchMetrics", index=False)
        version_df.to_excel(writer, sheet_name="VersionLog", index=False)
        metrics_df.to_excel(writer, sheet_name="Dashboard", index=False)

    print(f"Saved {out_name}")


def process_batches(df: pd.DataFrame, output_path: Path, initial_batch_size: int = 200) -> None:
    version_log: List[Dict[str, Any]] = []
    batch_num = 1
    batch_size = initial_batch_size

    while True:
        unverified = get_unverified_indices(df)
        if not unverified:
            print("All rows appear to be processed (Verified or Revised).")
            break

        batch_indices = unverified[:batch_size]
        if not batch_indices:
            print("No rows selected for this batch; stopping.")
            break

        start_time = time.perf_counter()

        for idx in batch_indices:
            result = decide_verification_for_row(df, idx)
            for col in VERIFICATION_COLUMNS:
                if col in result:
                    df.at[idx, col] = result[col]

        elapsed = time.perf_counter() - start_time
        rows_processed = len(batch_indices)
        throughput = rows_processed / elapsed * 3600 if elapsed > 0 else 0.0

        status_slice = df.loc[batch_indices, "Status"].fillna("")
        verified_count = int((status_slice == "Verified").sum())
        revised_count = int((status_slice == "Revised").sum())
        needs_review_count = int((status_slice == "Needs Review").sum())

        print(
            f"Batch {batch_num}: {rows_processed} rows in {elapsed:.1f}s "
            f"({throughput:.0f} rows/hour) "
            f"[Verified={verified_count}, Revised={revised_count}, NeedsReview={needs_review_count}]"
        )

        version_log.append({
            "Batch": batch_num,
            "RowsProcessed": rows_processed,
            "ThroughputRowsPerHour": throughput,
            "VerifiedCount": verified_count,
            "RevisedCount": revised_count,
            "NeedsReviewCount": needs_review_count,
            "TimestampUTC": pd.Timestamp.utcnow(),
        })

        save_batch_workbook(df, version_log, batch_num, output_path)

        batch_size = adjust_batch_size(batch_size, throughput)
        batch_num += 1


# -------------------------------------------------------------------
# MAIN ENTRY – JUPYTER-SAFE ARGPARSE
# -------------------------------------------------------------------

def main_jupyter_safe():
    running_in_jupyter = "ipykernel" in sys.modules

    parser = argparse.ArgumentParser(
        description="Part Verification v2.9.6 – batch pipeline for Excel part list."
    )

    # Ignore the auto-added -f flag from IPython/Jupyter
    parser.add_argument(
        "-f", "--file",
        help="Auto-added by IPython; ignored.",
        default=None
    )

    # input_excel: optional in Jupyter, required in normal CLI
    if running_in_jupyter:
        parser.add_argument(
            "input_excel",
            nargs="?",
            default=None,
            help="Path to input Excel file (e.g., 'Parts 1.xlsx')."
        )
    else:
        parser.add_argument(
            "input_excel",
            help="Path to input Excel file (e.g., 'Parts 1.xlsx')."
        )

    parser.add_argument(
        "--batch-size",
        type=int,
        default=200,
        help="Initial batch size (default 200)."
    )

    args = parser.parse_args()

    # In Jupyter, if no Excel file provided, fall back to default name
    if running_in_jupyter and not args.input_excel:
        args.input_excel = "Parts 1.xlsx"
        print(f"[Jupyter detected] Using default input_excel = '{args.input_excel}'")

    input_path = Path(args.input_excel)
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    print(f"Loading workbook: {input_path}")
    df = pd.read_excel(input_path)

    ensure_verification_columns(df)
    annotate_duplicates(df)

    process_batches(df, input_path, initial_batch_size=args.batch_size)

    print("Processing complete.")


if __name__ == "__main__":
    main_ju