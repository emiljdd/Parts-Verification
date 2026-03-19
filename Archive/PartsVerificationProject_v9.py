# -*- coding: utf-8 -*-
"""
Created on Tue Dec 23 15:46:28 2025

@author: ejdiguilio
"""

from __future__ import annotations

import argparse
import json
import logging
import re
import time
from datetime import datetime
from pathlib import Path
from typing import Iterable, Optional, Tuple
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
# CONFIG
# ============================================================

EXPECTED_COLUMNS = [
    "Item Number",
    "QTY Ordered",
    "Extended Cost",
    "Average of Unit Cost",
    "Last testDescription",
]

SUPPORTED_EXTS = {".csv", ".xlsx", ".xls", ".tsv", ".txt"}

DEFAULT_SOURCE_FOLDER = r"C:\Users\ejdiguilio\OneDrive - Vector Security\Desktop\zzzBlank\SpendDatazzzBlank"
DEFAULT_OUTPUT_FOLDER = r"C:\Users\ejdiguilio\OneDrive - Vector Security\Desktop\zzzBlank\SpendDatazzzBlank_output"

# Allowlist: These domains are PRIORITIZED, but the script will now fallback to others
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

_money_re = re.compile(r"[^\d\.\-]")
_JSONLD_SCRIPT_RE = re.compile(
    r'<script[^>]+type=["\']application/ld\+json["\'][^>]*>(.*?)</script>',
    re.IGNORECASE | re.DOTALL,
)

# ============================================================
# LOGGING
# ============================================================

def setup_logging(verbose: bool) -> None:
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(level=level, format="%(asctime)s | %(levelname)s | %(message)s")

# ============================================================
# FILE UTILITIES
# ============================================================

def newest_file(folder: Path) -> Path:
    if not folder.exists() or not folder.is_dir():
        raise FileNotFoundError(f"Source folder not found: {folder}")
    candidates = [p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in SUPPORTED_EXTS]
    if not candidates:
        raise FileNotFoundError(f"No supported files in {folder}")
    return max(candidates, key=lambda p: p.stat().st_mtime)

def read_input(path: Path) -> pd.DataFrame:
    ext = path.suffix.lower()
    logging.info(f"Reading source file: {path}")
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
        raise ValueError(f"Missing columns: {missing}\nFound: {list(df.columns)}")
    return df[EXPECTED_COLUMNS].copy()

# ============================================================
# CLEANING HELPERS
# ============================================================

def to_int(series: pd.Series) -> pd.Series:
    s = series.astype(str).str.strip().replace({"": None, "nan": None, "None": None})
    s = s.str.replace(",", "", regex=False)
    return pd.to_numeric(s, errors="coerce").fillna(0).astype("int64")

def to_float_money(series: pd.Series) -> pd.Series:
    s = series.astype(str).str.strip().replace({"": None, "nan": None, "None": None})
    s = s.apply(lambda x: None if x is None else _money_re.sub("", str(x)))
    return pd.to_numeric(s, errors="coerce").fillna(0.0).astype("float64")

def clean_item_number(series: pd.Series) -> pd.Series:
    s = series.astype(str).str.strip()
    s = s.str.replace(r"^\s*NON\s*INV\s*$", "NONINV", regex=True)
    s = s.str.replace(r"^\s*NONINV\s*$", "NONINV", regex=True)
    s = s.str.replace(r"\s+", " ", regex=True)
    return s

# ============================================================
# ALLOWLIST HELPERS
# ============================================================

def _host(url: str) -> str:
    try:
        return (urlparse(url).hostname or "").lower()
    except Exception:
        return ""

def is_allowlisted(url: str, allowlist: Iterable[str]) -> bool:
    h = _host(url)
    if not h: return False
    for d in allowlist:
        d = d.lower().strip()
        if not d: continue
        if h == d or h.endswith("." + d):
            return True
    return False

def manufacturer_from_domain(url: str) -> str:
    h = _host(url)
    # Check strict mapping
    for d, m in DOMAIN_TO_MFG.items():
        if h == d or h.endswith("." + d):
            return m
    
    # Fallback: Just return the capitalized domain name (e.g., "sony.com" -> "Sony")
    parts = h.split('.')
    if len(parts) >= 2:
        return parts[-2].capitalize() # rough guess
    return ""

# ============================================================
# CHROME DRIVER
# ============================================================

def build_chrome_driver(headless: bool):
    opts = Options()
    if headless:
        opts.add_argument("--headless=new")
    
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option('useAutomationExtension', False)
    
    opts.add_argument("--disable-gpu")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--window-size=1920,1080")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36")

    driver = webdriver.Chrome(options=opts)
    driver.set_page_load_timeout(30)
    return driver

# ============================================================
# GOOGLE SEARCH (IMPROVED FALLBACK)
# ============================================================

def google_search_item_desc(driver, item: str, desc: str, allowlist: list[str]) -> Optional[str]:
    """
    1. Search Google.
    2. Check if top 10 results match ALLOWLIST.
    3. If YES, return that URL.
    4. If NO, return the #1 result (fallback).
    """
    item = (item or "").strip()
    desc = (desc or "").strip()
    
    if not item and not desc:
        return None

    desc_short = " ".join(desc.split()[:5]) 
    query = f"{item} {desc_short}".strip()

    try:
        driver.get("https://www.google.com")
        box = WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.NAME, "q")))
        box.clear()
        box.send_keys(query)
        box.send_keys(Keys.RETURN)

        WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.CSS_SELECTOR, "div.g")))
        results = driver.find_elements(By.CSS_SELECTOR, "div.g")
        
        # --- PASS 1: Strict Allowlist Check ---
        for res in results[:10]:
            try:
                link_el = res.find_element(By.TAG_NAME, "a")
                url = link_el.get_attribute("href")
                if url and is_allowlisted(url, allowlist):
                    return url
            except Exception:
                continue

        # --- PASS 2: Fallback (Take #1 result) ---
        if results:
            try:
                first_res = results[0]
                link_el = first_res.find_element(By.TAG_NAME, "a")
                return link_el.get_attribute("href")
            except Exception:
                pass

        return None

    except Exception as e:
        logging.warning(f"Google search failed for [{query}]: {e}")
        return None

# ============================================================
# SCRAPING / EXTRACTION
# ============================================================

def extract_brand_from_jsonld(html: str) -> Optional[str]:
    matches = _JSONLD_SCRIPT_RE.findall(html)
    for raw in matches:
        raw = raw.strip()
        if not raw: continue
        try:
            obj = json.loads(raw)
        except Exception:
            continue

        stack = obj if isinstance(obj, list) else [obj]
        while stack:
            item = stack.pop()
            if not isinstance(item, dict): continue

            g = item.get("@graph")
            if isinstance(g, list):
                stack.extend([x for x in g if isinstance(x, dict)])

            t = item.get("@type", "")
            types