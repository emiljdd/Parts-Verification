# -*- coding: utf-8 -*-
"""
Created on Tue Dec 23 15:36:00 2025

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
    for d, m in DOMAIN_TO_MFG.items():
        if h == d or h.endswith("." + d):
            return m
    return ""

# ============================================================
# CHROME DRIVER
# ============================================================

def build_chrome_driver(headless: bool):
    opts = Options()
    if headless:
        opts.add_argument("--headless=new")
    
    # Hide "Chrome is being controlled by automated software" bar
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option('useAutomationExtension', False)
    
    opts.add_argument("--disable-gpu")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--window-size=1920,1080")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    # Generic User Agent to look less like a bot
    opts.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36")

    driver = webdriver.Chrome(options=opts)
    driver.set_page_load_timeout(30)
    return driver

# ============================================================
# GOOGLE SEARCH (UPDATED)
# ============================================================

def google_search_item_desc(driver, item: str, desc: str, allowlist: list[str]) -> Optional[str]:
    """
    Searches Google for "{item} {desc}" and returns the first result 
    that matches a domain in the ALLOWLIST.
    """
    item = (item or "").strip()
    desc = (desc or "").strip()
    
    # Safety check
    if not item and not desc:
        return None

    # Construct clean query: Item Number + First 5 words of description
    desc_short = " ".join(desc.split()[:5]) 
    query = f"{item} {desc_short}".strip()

    try:
        # 1. Navigate
        driver.get("https://www.google.com")

        # 2. Find Search Box (name='q')
        box = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.NAME, "q"))
        )
        box.clear()
        box.send_keys(query)
        box.send_keys(Keys.RETURN)

        # 3. Wait for Results (div.g is the standard result container)
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "div.g"))
        )
        
        # 4. Filter Results
        # We grab the top 10 results and check if they are in our allowlist
        results = driver.find_elements(By.CSS_SELECTOR, "div.g")
        
        for res in results[:10]:
            try:
                # Find the link inside the result
                link_el = res.find_element(By.TAG_NAME, "a")
                url = link_el.get_attribute("href")
                
                if not url: continue
                
                # Check against allowlist
                if is_allowlisted(url, allowlist):
                    return url
            except Exception:
                continue
                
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
            types = [t.lower()] if isinstance(t, str) else [str(x).lower() for x in (t or [])]

            if not any("product" in x for x in types):
                continue

            for key in ("brand", "manufacturer"):
                val = item.get(key)
                if isinstance(val, dict):
                    name = val.get("name")
                    if isinstance(name, str) and name.strip(): return name.strip()
                if isinstance(val, str) and val.strip(): return val.strip()
    return None

def extract_manufacturer_fallback(html: str) -> Optional[str]:
    from bs4 import BeautifulSoup
    soup = BeautifulSoup(html, "lxml")

    for attrs in ({"property": "og:brand"}, {"name": "brand"}, {"name": "manufacturer"}):
        tag = soup.find("meta", attrs)
        if tag and tag.get("content"):
            val = str(tag.get("content")).strip()
            if 2 <= len(val) <= 80: return val

    text = soup.get_text(" ", strip=True)
    for p in (r"Manufacturer\s*[:\-]\s*([A-Za-z0-9&\-\.\s]{2,80})", r"Brand\s*[:\-]\s*([A-Za-z0-9&\-\.\s]{2,80})"):
        m = re.search(p, text, flags=re.IGNORECASE)
        if m:
            val = re.split(r"[|•\n\r\t]", m.group(1).strip())[0].strip()
            val = re.sub(r"\s{2,}", " ", val)
            if 2 <= len(val) <= 80: return val
    return None

def resolve_manufacturer_from_url(driver, url: str) -> str:
    try:
        driver.get(url)
        time.sleep(1.0) # Wait for JS
        html = driver.page_source or ""
        return extract_brand_from_jsonld(html) or extract_manufacturer_fallback(html) or ""
    except Exception:
        return ""

# ============================================================
# MAIN LOOP
# ============================================================

def enrich_manufacturers(df: pd.DataFrame, driver, allowlist: list[str], sleep_sec: float = 2.0) -> pd.DataFrame:
    out = ensure_expected_columns(df)
    
    # Standardization
    out["Item Number"] = clean_item_number(out["Item Number"])
    out["QTY Ordered"] = to_int(out["QTY Ordered"])
    out["Extended Cost"] = to_float_money(out["Extended Cost"])
    out["Average of Unit Cost"] = to_float_money(out["Average of Unit Cost"])
    out["Last testDescription"] = out["Last testDescription"].astype(str).str.strip()

    # Derived unit cost
    qty = out["QTY Ordered"].replace(0, pd.NA)
    derived_unit = (out["Extended Cost"] / qty).fillna(0.0)
    out["Average of Unit Cost"] = out["Average of Unit Cost"].where(out["Average of Unit Cost"] != 0, derived_unit)

    manufacturers: list[str] = []
    urls: list[str] = []
    cache: dict[str, Tuple[str, str]] = {}
    total = len(out)

    for i, row in out.iterrows():
        item = str(row.get("Item Number", "")).strip()
        desc = str(row.get("Last testDescription", "")).strip()
        cache_key = f"{item}||{desc}".lower()

        # Cache check
        if cache_key in cache:
            mfg, link = cache[cache_key]
            manufacturers.append(mfg)
            urls.append(link)
            continue

        # Skip invalid
        if (not item and not desc) or item.upper() == "NONINV":
            cache[cache_key] = ("", "")
            manufacturers.append("")
            urls.append("")
            continue

        logging.info(f"[{i+1}/{total}] Searching Google: {item}")
        
        # --- NEW SEARCH LOGIC (Item + Desc, no site: prefix) ---
        link = google_search_item_desc(driver, item, desc, allowlist) or ""
        mfg = resolve_manufacturer_from_url(driver, link) if link else ""

        if link and not mfg:
            mfg = manufacturer_from_domain(link)

        cache[cache_key] = (mfg, link)
        manufacturers.append(mfg)
        urls.append(link)

        time.sleep(sleep_sec)

    out["Manufacturer"] = manufacturers
    out["Manufacturer_SourceURL"] = urls
    return out

def write_output(df: pd.DataFrame, output_folder: Path, source_file: Path) -> Path:
    output_folder.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = output_folder / f"{source_file.stem}_GOOGLE_TOP10_{ts}.csv"
    df.to_csv(out_path, index=False)
    return out_path

# ============================================================
# CLI
# ============================================================

def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--source-folder", default=DEFAULT_SOURCE_FOLDER)
    parser.add_argument("--output-folder", default=DEFAULT_OUTPUT_FOLDER)
    parser.add_argument("--headless", action="store_true")
    parser.add_argument("--verbose", action="store_true")
    parser.add_argument("--allowlist", default=",".join(ALLOWLIST))
    parser.add_argument("--sleep-sec", type=float, default=2.5) 

    args = parser.parse_args()
    setup_logging(args.verbose)
    
    allowlist = [d.strip().lower() for d in str(args.allowlist).split(",") if d.strip()]
    src = newest_file(Path(args.source_folder))
    
    # 1. READ FILE
    raw = read_input(src)
    
    # 2. LIMIT TO FIRST 10 ITEMS
    logging.info(f"Original Row Count: {len(raw)}")
    logging.info("LIMITING RUN TO FIRST 10 ITEMS ONLY")
    raw = raw.head(10)

    driver = build_chrome_driver(headless=args.headless)
    try:
        out_df = enrich_manufacturers(raw, driver, allowlist, args.sleep_sec)
    finally:
        driver.quit()

    out_path = write_output(out_df, Path(args.output_folder), src)
    logging.info(f"Done. Output: {out_path}")
    return 0

if __name__ == "__main__":
    raise SystemExit(main())