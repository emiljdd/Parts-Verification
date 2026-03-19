# -*- coding: utf-8 -*-
"""
Created on Tue Dec 23 15:48:33 2025

@author: ejdiguilio
"""

from __future__ import annotations

import argparse
import json
import logging
import re
import time
import sys
from datetime import datetime
from pathlib import Path
from typing import Iterable, Optional, Tuple, List
from urllib.parse import urlparse

import pandas as pd

# --- SELENIUM IMPORTS ---
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ============================================================
# 1. SETTINGS (EDIT THESE DIRECTLY)
# ============================================================

# !!! CHECK THIS PATH !!!
# Ensure this folder exists and contains your Excel/CSV file.
SOURCE_FOLDER = r"C:\Users\ejdiguilio\OneDrive - Vector Security\Desktop\zzzBlank\SpendDatazzzBlank"
OUTPUT_FOLDER = r"C:\Users\ejdiguilio\OneDrive - Vector Security\Desktop\zzzBlank\SpendDatazzzBlank_output"

# Allowlist: The script only "clicks" results from these domains
ALLOWLIST = [
    "axis.com",
    "adiglobaldistribution.us",
    "alarmax.com",
    "boschsecurity.com",
    "brivo.com",
    "scansource.com",
    "anixter.com",
]

DOMAIN_TO_MFG = {
    "axis.com": "Axis",
    "adiglobaldistribution.us": "ADI",
    "alarmax.com": "AlarMax",
    "boschsecurity.com": "Bosch",
    "scansource.com": "ScanSource",
    "anixter.com": "Anixter",
    "brivo.com":  "Brivo"
}

EXPECTED_COLUMNS = [
    "Item Number",
    "QTY Ordered",
    "Extended Cost",
    "Average of Unit Cost",
    "Last testDescription",
]

SUPPORTED_EXTS = {".csv", ".xlsx", ".xls", ".tsv", ".txt"}
_money_re = re.compile(r"[^\d\.\-]")
_JSONLD_SCRIPT_RE = re.compile(r'<script[^>]+type=["\']application/ld\+json["\'][^>]*>(.*?)</script>', re.IGNORECASE | re.DOTALL)

# ============================================================
# 2. LOGGING SETUP (FIXED FOR SPYDER)
# ============================================================

def setup_logging():
    # 'force=True' overrides Spyder's default settings so you can actually see the logs
    logging.basicConfig(
        level=logging.INFO, 
        format="%(asctime)s | %(levelname)s | %(message)s",
        force=True,
        handlers=[logging.StreamHandler(sys.stdout)] # Force print to console
    )

# ============================================================
# 3. UTILITIES
# ============================================================

def newest_file(folder: Path) -> Path:
    if not folder.exists() or not folder.is_dir():
        print(f"ERROR: Source folder does not exist: {folder}")
        raise FileNotFoundError(f"Source folder not found: {folder}")
    
    candidates = [p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in SUPPORTED_EXTS]
    if not candidates:
        print(f"ERROR: No files found in {folder}")
        raise FileNotFoundError(f"No supported files in {folder}")
    
    # Return newest file
    return max(candidates, key=lambda p: p.stat().st_mtime)

def read_input(path: Path) -> pd.DataFrame:
    ext = path.suffix.lower()
    print(f"Reading file: {path.name}...")
    if ext == ".csv":
        return pd.read_csv(path, dtype=str, keep_default_na=False)
    if ext in (".xlsx", ".xls"):
        return pd.read_excel(path, dtype=str, keep_default_na=False)
    if ext in (".tsv", ".txt"):
        return pd.read_csv(path, sep="\t", dtype=str, keep_default_na=False)
    raise ValueError(f"Unsupported extension: {ext}")

def ensure_expected_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in EXPECTED_COLUMNS if c not in df.columns]
    if missing:
        print(f"ERROR: Missing columns: {missing}")
        raise ValueError(f"Missing columns: {missing}\nFound: {list(df.columns)}")
    return df[EXPECTED_COLUMNS].copy()

# ============================================================
# 4. CLEANING & SEARCH LOGIC
# ============================================================

def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    # Standardize columns
    df["Item Number"] = df["Item Number"].astype(str).str.strip().replace(r"^\s*NON\s*INV\s*$", "NONINV", regex=True)
    df["QTY Ordered"] = pd.to_numeric(df["QTY Ordered"].str.replace(",", ""), errors="coerce").fillna(0).astype("int64")
    
    # Money cleanup
    for col in ["Extended Cost", "Average of Unit Cost"]:
        df[col] = df[col].astype(str).apply(lambda x: _money_re.sub("", x) if x else x)
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
    
    df["Last testDescription"] = df["Last testDescription"].astype(str).str.strip()
    return df

def build_chrome_driver():
    opts = Options()
    # Comment out the next line to see the browser work!
    # opts.add_argument("--headless=new") 
    
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option('useAutomationExtension', False)
    opts.add_argument("--window-size=1920,1080")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36")
    
    return webdriver.Chrome(options=opts)

def google_search(driver, item: str, desc: str) -> Optional[str]:
    """Search Google, check allowlist, fallback to first result."""
    if not item and not desc: return None
    
    # Query = Item + First 5 words of description
    query = f"{item} {' '.join(desc.split()[:5])}".strip()
    
    try:
        driver.get("https://www.google.com")
        
        # Find search box
        box = WebDriverWait(driver, 5).until(EC.presence_of_element_located((By.NAME, "q")))
        box.clear()
        box.send_keys(query)
        box.send_keys(Keys.RETURN)
        
        # Wait for results
        WebDriverWait(driver, 5).until(EC.presence_of_element_located((By.CSS_SELECTOR, "div.g")))
        results = driver.find_elements(By.CSS_SELECTOR, "div.g")

        # 1. Check strict allowlist
        for res in results[:8]:
            try:
                url = res.find_element(By.TAG_NAME, "a").get_attribute("href")
                domain = urlparse(url).hostname or ""
                if any(allowed in domain for allowed in ALLOWLIST):
                    return url
            except: continue
        
        # 2. Fallback: Take #1 result if strict failed
        if results:
            try:
                return results[0].find_element(By.TAG_NAME, "a").get_attribute("href")
            except: pass
            
    except Exception as e:
        print(f"Search error for {item}: {e}")
        
    return None

def get_manufacturer(driver, url: str) -> str:
    """Extract manufacturer from page title or domain."""
    if not url: return ""
    
    # 1. Check Domain Map (fastest)
    domain = urlparse(url).hostname or ""
    for d, m in DOMAIN_TO_MFG.items():
        if d in domain: return m
        
    # 2. Scrape Page
    try:
        driver.get(url)
        time.sleep(1.0)
        
        # Try finding "Brand" in text
        page_text = driver.find_element(By.TAG_NAME, "body").text
        if "Axis" in page_text: return "Axis"
        if "Bosch" in page_text: return "Bosch"
        
        # Fallback: Capitalize domain (e.g., "www.sony.com" -> "Sony")
        if len(domain.split('.')) > 1:
            return domain.split('.')[-2].capitalize()
            
    except: pass
    
    return ""

# ============================================================
# 5. MAIN EXECUTION
# ============================================================

def main():
    print("--- SCRIPT STARTED ---")
    setup_logging()
    
    # 1. Load File
    src_folder = Path(SOURCE_FOLDER)
    out_folder = Path(OUTPUT_FOLDER)
    
    try:
        src_file = newest_file(src_folder)
        print(f"Found input file: {src_file}")
    except Exception as e:
        print(f"CRITICAL ERROR: {e}")
        return

    raw_df = read_input(src_file)
    df = ensure_expected_columns(raw_df)
    df = clean_data(df)
    
    # LIMIT TO 10
    print(f"Total rows in file: {len(df)}")
    print("Limiting to FIRST 10 rows for testing...")
    df = df.head(10).copy()

    # 2. Run Browser
    print("Launching Chrome...")
    driver = build_chrome_driver()
    
    manufacturers = []
    urls = []
    
    try:
        for i, row in df.iterrows():
            item = row["Item Number"]
            desc = row["Last testDescription"]
            
            print(f"[{i+1}/10] Searching: {item}")
            
            url = google_search(driver, item, desc)
            mfg = get_manufacturer(driver, url)
            
            print(f"    -> Found: {mfg} ({url})")
            
            manufacturers.append(mfg)
            urls.append(url)
            time.sleep(2) # Politeness delay
            
    except Exception as e:
        print(f"Error during loop: {e}")
    finally:
        driver.quit()
        print("Chrome closed.")

    # 3. Save
    df["Manufacturer"] = manufacturers
    df["Source_URL"] = urls
    
    out_folder.mkdir(parents=True, exist_ok=True)
    out_path = out_folder / f"Output_{datetime.now().strftime('%H%M%S')}.csv"
    df.to_csv(out_path, index=False)
    
    print(f"--- DONE ---")
    print(f"File saved to: {out_path}")

if __name__ == "__main__":
    main()