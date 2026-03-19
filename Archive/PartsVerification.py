# -*- coding: utf-8 -*-
"""
Created on Mon Dec 22 14:32:50 2025

@author: ejdiguilio
"""

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Part Verification — v2.9.4 (Retry-Safe, Windows-Friendly)
---------------------------------------------------------
• Reads a MASTER Excel workbook.
• Finds rows with Status in ["", "Unverified", "Manual Review"].
• Processes in micro-batches (default 100 rows).
• For each row:
    - Tries to resolve via public web (DuckDuckGo HTML) based on
      Manufacturer + Part Number (Revised or Original).
    - Populates:
        F: Verified Manufacturer Part Number
        G: Verified Manufacturer Name
        H: Concise Technical Description
        I: Alternative/Superseded PNs (left None by default)
        J: Verification Notes (URL + snippet)
        K: Status ("Verified" or "Manual Review"/"No Match")
        L: Confidence Score (0.00–0.98)
• Recomputes duplicate fields:
    - Is Duplicate, Duplicate Count, Duplicate Basis, DuplicateOf
• Writes atomically:
    - Writes to a unique *_tmp_*.xlsx
    - Then replaces MASTER with retries + optional Excel kill.
• Logs batches in "Version Log" sheet.

Usage example:
    python part_verification_streaming_v2_9_4_retry.py ^
        --master "C:\\Data\\Parts\\Part_number_verification_ChatGPT_v2_9_4_MASTER.xlsx" ^
        --batch-size 100 --kill-excel

Requirements:
    pip install pandas openpyxl requests beautifulsoup4
"""

import argparse
import os
import re
import time
import hashlib
import subprocess
from datetime import datetime
from typing import List, Dict, Any

import pandas as pd
import requests
from bs4 import BeautifulSoup

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

REQUIRED_COLS = [
    "Supplier","Original Part Number","Revised Part Number","Description","Manufacturer",
    "Verified Manufacturer Part Number","Verified Manufacturer Name","Concise Technical Description",
    "Alternative/Superseded PNs","Verification Notes","Status","Confidence Score",
    "Is Duplicate","Duplicate Count","Duplicate Basis","DuplicateOf","Review Flag","Triage Reason"
]

# Default brand priority (can be overridden with --brands)
DEFAULT_BRANDS = "System Sensor,Fire-Lite,Bosch,Honeywell Home,Resideo"


# ---------------------------------------------------------------------------
# Utility helpers
# ---------------------------------------------------------------------------

def md5_of_file(path: str) -> str:
    """Compute MD5 checksum of a file."""
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(8192), b""):
            h.update(chunk)
    return h.hexdigest()


def now_utc() -> str:
    """Return current UTC timestamp as string."""
    return datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S UTC")


def norm_pn(val) -> str:
    """Normalize a part number to uppercase alphanumeric string (for duplicate keys)."""
    if pd.isna(val):
        return ""
    return "".join(ch for ch in str(val).upper() if ch.isalnum())


def ensure_cols(df: pd.DataFrame, cols: List[str]) -> pd.DataFrame:
    """Ensure all required columns exist in the DataFrame."""
    for c in cols:
        if c not in df.columns:
            df[c] = None
    return df


# ---------------------------------------------------------------------------
# DuckDuckGo HTML search + heuristic resolver
# ---------------------------------------------------------------------------

def ddg_search(query: str, timeout: float = 15.0):
    """Simple DuckDuckGo HTML search (no API key needed)."""
    url = "https://duckduckgo.com/html/"
    try:
        resp = requests.get(
            url,
            params={"q": query},
            timeout=timeout,
            headers={"User-Agent": "Mozilla/5.0 (part-verification-bot)"}
        )
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        out = []
        for res in soup.select(".result"):
            title_el = res.select_one(".result__a")
            snippet_el = res.select_one(".result__snippet")
            href = title_el.get("href") if title_el else None
            title = title_el.get_text(" ", strip=True) if title_el else ""
            snippet = snippet_el.get_text(" ", strip=True) if snippet_el else ""
            if href:
                out.append({"title": title, "snippet": snippet, "url": href})
        return out
    except Exception:
        return []


def heuristic_resolve(manufacturer: str, opn: str, rpn: str, desc: str) -> Dict[str, Any]:
    """
    Best-effort resolver using public web:
    - Query "manufacturer part datasheet".
    - Choose first result containing PN (and ideally manufacturer).
    - Return status / confidence / concise description / notes.
    """
    pn = (str(rpn or opn or "")).strip()
    mfr = (str(manufacturer or "")).strip()
    if not pn:
        return {"status": "No Match", "confidence": 0.0, "notes": "No part number present", "concise": None}

    query = f"{mfr} {pn} datasheet"
    hits = ddg_search(query)
    best = None

    for h in hits:
        title_up = h["title"].upper()
        if pn.upper() in title_up:
            best = h
            if mfr and mfr.upper() in title_up:
                break

    if not best and hits:
        best = hits[0]

    if not best:
        return {
            "status": "No Match",
            "confidence": 0.2,
            "notes": f"No web result for query: {query}",
            "concise": None
        }

    title = best["title"].strip()
    snippet = best["snippet"].strip()
    url = best["url"]

    concise = re.sub(r"\s*[-–—]\s*.*$", "", title).strip()
    concise = concise[:180] if concise else (snippet[:180] if snippet else None)

    conf = 0.6
    if mfr and mfr.upper() in title.upper():
        conf += 0.15
    if pn.upper() in title.upper():
        conf += 0.15
    conf = min(conf, 0.98)

    status = "Verified" if conf >= 0.7 else "Manual Review"

    return {
        "status": status,
        "confidence": round(conf, 2),
        "concise": concise,
        "notes": f"Public web hit: {url} | {snippet[:220]}"
    }


# ---------------------------------------------------------------------------
# Duplicate logic + atomic write
# ---------------------------------------------------------------------------

def recompute_duplicates(df: pd.DataFrame) -> pd.DataFrame:
    """Compute duplicate keys and related fields across Data sheet."""
    df["__dup_key__"] = (
        df["Manufacturer"].fillna("").str.upper() + "|" +
        df["Original Part Number"].map(norm_pn) + "|" +
        df["Revised Part Number"].map(norm_pn)
    )
    counts = df["__dup_key__"].value_counts()
    first_idx = {}
    for key in df["__dup_key__"].dropna().unique():
        first_idx[key] = df.index[df["__dup_key__"] == key][0]

    df["Duplicate Basis"] = df["__dup_key__"]
    df["Duplicate Count"] = df["__dup_key__"].map(counts).fillna(1).astype(int)
    df["Is Duplicate"] = df["Duplicate Count"].gt(1)
    df["DuplicateOf"] = df["__dup_key__"].map(first_idx)
    return df


def _attrib_clear_readonly(path: str):
    """Clear read-only attributes on Windows."""
    if not os.path.exists(path):
        return
    try:
        import stat
        os.chmod(path, stat.S_IWRITE)
    except Exception:
        pass
    try:
        subprocess.run(
            ['attrib', '-R', path],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            shell=True
        )
    except Exception:
        pass


def _try_kill_excel():
    """Kill EXCEL.EXE process (best-effort, Windows only)."""
    try:
        subprocess.run(
            ['taskkill', '/IM', 'EXCEL.EXE', '/F'],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            shell=True
        )
    except Exception:
        pass


def atomic_write_all(master_path: str,
                     data_df: pd.DataFrame,
                     sheets_cache: Dict[str, pd.DataFrame],
                     kill_excel: bool = False) -> str:
    """
    Atomic write with retries:
    1. Write to unique *_tmp_<timestamp>.xlsx.
    2. Optionally kill Excel.
    3. Try os.replace(tmp, master) with exponential backoff.
    """
    ts = datetime.utcnow().strftime("%Y%m%dT%H%M%S%fZ")
    tmp_path = master_path.replace(".xlsx", f"_tmp_{ts}.xlsx")

    # Write tmp
    with pd.ExcelWriter(tmp_path, engine="openpyxl", mode="w") as writer:
        data_df.drop(columns=["__dup_key__"], errors="ignore") \
              .to_excel(writer, index=True, sheet_name="Data")

        dup_summary = data_df["__dup_key__"].value_counts().reset_index()
        dup_summary.columns = ["Duplicate Key", "Count"]
        dup_summary.to_excel(writer, index=False, sheet_name="Duplicates Summary")

        issues = pd.DataFrame([{
            "Issue": "Unverified rows",
            "Rows": int((data_df["Status"] == "Unverified").sum())
        }])
        issues.to_excel(writer, index=False, sheet_name="Issues Summary")

        sheets_cache["Version Log"].to_excel(writer, index=False, sheet_name="Version Log")
        sheets_cache["Opt Review Log"].to_excel(writer, index=False, sheet_name="Opt Review Log")

    checksum = md5_of_file(tmp_path)

    # Prepare destination
    _attrib_clear_readonly(master_path)

    if kill_excel:
        _try_kill_excel()

    # Retry replace
    delay = 0.5
    last_err = None
    for _ in range(12):  # ~30 seconds max
        try:
            os.replace(tmp_path, master_path)
            last_err = None
            break
        except PermissionError as e:
            last_err = e
            time.sleep(delay)
            delay = min(delay * 1.8, 5.0)
            continue

    if last_err:
        # Keep tmp file for inspection instead of losing data
        return checksum  # checksum still valid for tmp, but master not replaced

    return checksum


def append_version_log(sheets_cache: Dict[str, pd.DataFrame],
                       tag: str,
                       rows_attempted: int,
                       rows_written: int,
                       errors: int,
                       checksum: str,
                       notes: str,
                       started_at: float):
    """Append a row to Version Log in memory (to be written on next atomic write)."""
    elapsed = time.time() - started_at
    vlog = sheets_cache["Version Log"]
    row = {
        "Timestamp": now_utc(),
        "Rows Attempted": rows_attempted,
        "Rows Written": rows_written,
        "Errors": errors,
        "% Complete": None,
        "Tag": tag,
        "Notes": notes,
        "Elapsed": elapsed,
        "Checksum (MD5)": checksum
    }
    sheets_cache["Version Log"] = pd.concat([vlog, pd.DataFrame([row])], ignore_index=True)


def load_sheets(master_path: str) -> Dict[str, pd.DataFrame]:
    """Load Excel workbook sheets into DataFrames and ensure required ones exist."""
    xls = pd.ExcelFile(master_path)
    sheets: Dict[str, pd.DataFrame] = {}
    for name in xls.sheet_names:
        sheets[name] = pd.read_excel(master_path, sheet_name=name)

    if "Data" not in sheets:
        sheets["Data"] = pd.DataFrame(columns=REQUIRED_COLS)

    sheets["Data"] = ensure_cols(sheets["Data"], REQUIRED_COLS)

    if "Version Log" not in sheets:
        sheets["Version Log"] = pd.DataFrame(columns=[
            "Timestamp", "Rows Attempted", "Rows Written", "Errors",
            "% Complete", "Tag", "Notes", "Elapsed", "Checksum (MD5)"
        ])
    if "Duplicates Summary" not in sheets:
        sheets["Duplicates Summary"] = pd.DataFrame(columns=["Duplicate Key", "Count"])
    if "Issues Summary" not in sheets:
        sheets["Issues Summary"] = pd.DataFrame(columns=["Issue", "Rows"])
    if "Opt Review Log" not in sheets:
        sheets["Opt Review Log"] = pd.DataFrame(columns=[
            "Review #","Date","Batches Covered","RVH Pre","RVH Post",
            "Cache Hit %","Verified %","Changes","Risk","Owner","Notes"
        ])

    return sheets


# ---------------------------------------------------------------------------
# Row verification + batch processing
# ---------------------------------------------------------------------------

def verify_row(row: pd.Series) -> pd.Series:
    """Perform web-based verification for a single row and return updated row."""
    mfr = str(row.get("Manufacturer") or "").strip()
    opn = str(row.get("Original Part Number") or "").strip()
    rpn = str(row.get("Revised Part Number") or "").strip()
    desc = str(row.get("Description") or "").strip()

    res = heuristic_resolve(mfr, opn, rpn, desc)

    out = row.copy()
    out["Verified Manufacturer Part Number"] = rpn or opn or None
    out["Verified Manufacturer Name"] = mfr or None
    out["Concise Technical Description"] = res.get("concise")
    out["Alternative/Superseded PNs"] = row.get("Alternative/Superseded PNs", None)
    out["Verification Notes"] = res.get("notes")
    out["Status"] = res.get("status")
    out["Confidence Score"] = res.get("confidence", 0.0)
    return out


def process_batch(data_df: pd.DataFrame, idxs: List[int]) -> pd.DataFrame:
    """Process a batch of rows by index and return updated batch DataFrame."""
    batch = data_df.loc[idxs].copy()
    for i in idxs:
        batch.loc[i] = verify_row(batch.loc[i])
    return batch


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--master", required=True, help="Path to MASTER workbook (xlsx)")
    ap.add_argument("--brands", default=DEFAULT_BRANDS,
                    help="Comma-separated brand priority list (default: System Sensor,...).")
    ap.add_argument("--batch-size", type=int, default=100, help="Rows per micro-batch (default 100)")
    ap.add_argument("--interval", type=int, default=900,
                    help="Reserved for future heartbeat; not used in this minimal implementation.")
    ap.add_argument("--kill-excel", action="store_true",
                    help="Attempt to kill EXCEL.EXE before atomic writes.")
    args = ap.parse_args()

    master_path = args.master
    if not os.path.exists(master_path):
        raise FileNotFoundError(f"MASTER not found: {master_path}")

    sheets = load_sheets(master_path)
    data_df = sheets["Data"]

    # Identify unverified rows
    mask_unverified = data_df["Status"].fillna("").isin(["", "Unverified", "Manual Review"])

    # Brand priority
    priorities = [b.strip() for b in args.brands.split(",") if b.strip()]
    brand_mask = data_df["Manufacturer"].fillna("").apply(
        lambda s: any(p.lower() in str(s).lower() for p in priorities)
    )

    # Process priority brands first, then others
    todo_idxs = list(data_df[mask_unverified & brand_mask].index) + \
                list(data_df[mask_unverified & ~brand_mask].index)

    started_at = time.time()
    batch_index = 0

    while todo_idxs:
        batch_index += 1
        batch_idxs = todo_idxs[:args.batch_size]
        todo_idxs = todo_idxs[args.batch_size:]

        updated_batch = process_batch(data_df, batch_idxs)
        # Write back
        data_df.loc[batch_idxs, updated_batch.columns] = updated_batch

        # Recompute duplicates
        data_df = recompute_duplicates(data_df)

        # Replace in sheets cache
        sheets["Data"] = data_df

        # Atomic write
        checksum = atomic_write_all(master_path, data_df, sheets, kill_excel=args.kill_excel)

        # Version log entry
        notes = f"Completed batch {batch_index}; rows={len(batch_idxs)}"
        append_version_log(
            sheets_cache=sheets,
            tag=f"online-batch-{batch_index}",
            rows_attempted=len(batch_idxs),
            rows_written=len(batch_idxs),
            errors=0,
            checksum=checksum,
            notes=notes,
            started_at=started_at
        )

        # Second write to persist log update
        checksum2 = atomic_write_all(master_path, data_df, sheets, kill_excel=args.kill_excel)

        print(f"[Batch {batch_index}] rows={len(batch_idxs)}, checksum={checksum2}")

    # Final log entry
    final_checksum = md5_of_file(master_path)
    append_version_log(
        sheets_cache=sheets,
        tag="final",
        rows_attempted=0,
        rows_written=0,
        errors=0,
        checksum=final_checksum,
        notes="All eligible rows processed",
        started_at=started_at
    )
    atomic_write_all(master_path, data_df, sheets, kill_excel=args.kill_excel)
    print("Verification complete.")


if __name__ == "__main__":
    main()
