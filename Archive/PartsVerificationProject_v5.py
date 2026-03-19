# -*- coding: utf-8 -*-
"""
Created on Mon Dec 22 18:24:28 2025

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

# ============================================================
# CONFIG (Your required format + your allowlist)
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

# Cleaned allowlist (NO slashes, consistent quoting)
ALLOWLIST = [
    "axis.com",
    "adiglobaldistribution.us",
    "alarmax.com",
    "boschsecurity.com",
    "brivo.com",
    "scansource.com",
    "anixter.com",
]

# Domain -> Manufacturer fallback (fills blanks when page doesn’t expose brand cleanly)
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
        raise FileNotFoundError(f"No supported files in {folder} (supported: {sorted(SUPPORTED_EXTS)})")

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
        raise ValueError(
            "Input file does not match expected format.\n"
            f"Missing columns: {missing}\n"
            f"Found columns: {list(df.columns)}"
        )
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
    if not h:
        return False
    for d in allowlist:
        d = d.lower().strip()
        if not d:
            continue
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
# CHROME DRIVER (Option 1: Selenium Manager)
# ============================================================

def build_chrome_driver(headless: bool):
    """
    Selenium Manager:
    - No chromedriver.exe path required
    - No webdriver-manager
    NOTE: May still fail if your network blocks driver acquisition.
    """
    from selenium import webdriver  # type: ignore
    from selenium.webdriver.chrome.options import Options  # type: ignore

    opts = Options()
    if headless:
        opts.add_argument("--headless=new")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--window-size=1400,900")
    opts.add_argument("--disable-dev-shm-usage")

    driver = webdriver.Chrome(options=opts)
    driver.set_page_load_timeout(30)
    return driver


# ============================================================
# BING SEARCH (Best allowlisted result + allowlist-by-site)
# ============================================================

def bing_search_best_allowlisted(driver, query: str, allowlist: list[str], item_number: str, max_results_to_check: int = 20) -> Optional[str]:
    from selenium.webdriver.common.by import By  # type: ignore
    from selenium.webdriver.support.ui import WebDriverWait  # type: ignore
    from selenium.webdriver.support import expected_conditions as EC  # type: ignore

    try:
        driver.get("https://www.bing.com/")
        box = WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.NAME, "q")))
        box.clear()
        box.send_keys(query)
        box.submit()

        WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.CSS_SELECTOR, "li.b_algo")))
        results = driver.find_elements(By.CSS_SELECTOR, "li.b_algo")[:max_results_to_check]

        item_norm = (item_number or "").strip().lower()
        candidates: list[tuple[int, str]] = []

        for r in results:
            try:
                a = r.find_element(By.CSS_SELECTOR, "h2 a")
            except Exception:
                continue

            href = (a.get_attribute("href") or "").strip()
            title = (a.text or "").strip().lower()

            if not href or not is_allowlisted(href, allowlist):
                continue

            snippet = ""
            try:
                snippet_el = r.find_element(By.CSS_SELECTOR, "div.b_caption p")
                snippet = (snippet_el.text or "").strip().lower()
            except Exception:
                pass

            url_l = href.lower()
            score = 0

            if any(x in url_l for x in ["/product", "/products", "/p/", "/sku", "item=", "part", "model"]):
                score += 3
            if "manufacturer" in title or "brand" in title or "manufacturer" in snippet or "brand" in snippet:
                score += 2
            if item_norm and item_norm in url_l:
                score += 5
            if item_norm and item_norm in title:
                score += 2
            if item_norm and item_norm in snippet:
                score += 1

            candidates.append((score, href))

        if not candidates:
            return None

        candidates.sort(key=lambda x: x[0], reverse=True)
        return candidates[0][1]

    except Exception as e:
        logging.warning(f"Bing search failed for query [{query}]: {e}")
        return None


def bing_search_allowlist_by_site(driver, item: str, desc: str, allowlist: list[str]) -> Optional[str]:
    """
    Forces Bing to search within each allowlisted domain using site:domain.
    This is the single biggest improvement to hit-rate.
    """
    item = (item or "").strip()
    desc = (desc or "").strip()

    # Keep query tight (item number is highest signal)
    desc_short = " ".join(desc.split()[:6])
    base_terms = f"\"{item}\" {desc_short}".strip()

    # Priority order: Axis first, then others
    priority = ["axis.com"] + [d for d in allowlist if d != "axis.com"]

    for domain in priority:
        q = f"site:{domain} {base_terms}"
        url = bing_search_best_allowlisted(driver, q, allowlist, item_number=item, max_results_to_check=10)
        if url:
            return url

    return None


# ============================================================
# MANUFACTURER EXTRACTION
# ============================================================

def extract_brand_from_jsonld(html: str) -> Optional[str]:
    """
    More robust JSON-LD handling:
    - @graph expansion
    - @type can be list
    """
    matches = _JSONLD_SCRIPT_RE.findall(html)
    for raw in matches:
        raw = raw.strip()
        if not raw:
            continue
        try:
            obj = json.loads(raw)
        except Exception:
            continue

        stack = obj if isinstance(obj, list) else [obj]

        while stack:
            item = stack.pop()
            if not isinstance(item, dict):
                continue

            g = item.get("@graph")
            if isinstance(g, list):
                stack.extend([x for x in g if isinstance(x, dict)])

            t = item.get("@type", "")
            types: list[str] = []
            if isinstance(t, str):
                types = [t.lower()]
            elif isinstance(t, list):
                types = [str(x).lower() for x in t]

            if not any("product" in x for x in types):
                continue

            for key in ("brand", "manufacturer"):
                val = item.get(key)
                if isinstance(val, dict):
                    name = val.get("name")
                    if isinstance(name, str) and name.strip():
                        return name.strip()
                if isinstance(val, str) and val.strip():
                    return val.strip()

    return None


def extract_manufacturer_fallback(html: str) -> Optional[str]:
    from bs4 import BeautifulSoup  # type: ignore

    soup = BeautifulSoup(html, "lxml")

    # meta tags (rare but useful)
    for attrs in ({"property": "og:brand"}, {"name": "brand"}, {"name": "manufacturer"}):
        tag = soup.find("meta", attrs)
        if tag and tag.get("content"):
            val = str(tag.get("content")).strip()
            if 2 <= len(val) <= 80:
                return val

    # fallback text scan
    text = soup.get_text(" ", strip=True)
    for p in (
        r"Manufacturer\s*[:\-]\s*([A-Za-z0-9&\-\.\s]{2,80})",
        r"Brand\s*[:\-]\s*([A-Za-z0-9&\-\.\s]{2,80})",
        r"Mfr\.?\s*[:\-]\s*([A-Za-z0-9&\-\.\s]{2,80})",
    ):
        m = re.search(p, text, flags=re.IGNORECASE)
        if m:
            val = re.split(r"[|•\n\r\t]", m.group(1).strip())[0].strip()
            val = re.sub(r"\s{2,}", " ", val)
            if 2 <= len(val) <= 80:
                return val

    return None


def resolve_manufacturer_from_url(driver, url: str) -> str:
    driver.get(url)
    time.sleep(0.8)  # let JS render more content (important for distributor sites)
    html = driver.page_source or ""
    return extract_brand_from_jsonld(html) or extract_manufacturer_fallback(html) or ""


# ============================================================
# MAIN ENRICHMENT
# ============================================================

def enrich_manufacturers(df: pd.DataFrame, driver, allowlist: list[str], sleep_sec: float = 0.8) -> pd.DataFrame:
    out = ensure_expected_columns(df)

    out["Item Number"] = clean_item_number(out["Item Number"])
    out["QTY Ordered"] = to_int(out["QTY Ordered"])
    out["Extended Cost"] = to_float_money(out["Extended Cost"])
    out["Average of Unit Cost"] = to_float_money(out["Average of Unit Cost"])
    out["Last testDescription"] = out["Last testDescription"].astype(str).str.strip()

    # derive unit cost where missing
    qty = out["QTY Ordered"].replace(0, pd.NA)
    derived_unit = (out["Extended Cost"] / qty).fillna(0.0)
    out["Average of Unit Cost"] = out["Average of Unit Cost"].where(out["Average of Unit Cost"] != 0, derived_unit)

    manufacturers: list[str] = []
    urls: list[str] = []
    cache: dict[str, Tuple[str, str]] = {}

    total = len(out)
    for _, row in out.iterrows():
        item = str(row.get("Item Number", "")).strip()
        desc = str(row.get("Last testDescription", "")).strip()
        cache_key = f"{item}||{desc}".lower()

        if cache_key in cache:
            mfg, link = cache[cache_key]
            manufacturers.append(mfg)
            urls.append(link)
            continue

        # Skip empties + NONINV
        if (not item and not desc) or item.upper() == "NONINV":
            cache[cache_key] = ("", "")
            manufacturers.append("")
            urls.append("")
            continue

        link = bing_search_allowlist_by_site(driver, item, desc, allowlist) or ""
        mfg = resolve_manufacturer_from_url(driver, link) if link else ""

        # Domain fallback if extraction fails
        if link and not mfg:
            mfg = manufacturer_from_domain(link)

        cache[cache_key] = (mfg, link)
        manufacturers.append(mfg)
        urls.append(link)

        if (len(manufacturers) % 25) == 0:
            logging.info(f"Lookup progress: {len(manufacturers):,}/{total:,}")

        time.sleep(sleep_sec)

    out["Manufacturer"] = manufacturers
    out["Manufacturer_SourceURL"] = urls
    return out


def write_output(df: pd.DataFrame, output_folder: Path, source_file: Path) -> Path:
    output_folder.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = output_folder / f"{source_file.stem}_output_{ts}.csv"
    df.to_csv(out_path, index=False)
    return out_path


# ============================================================
# CLI
# ============================================================

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="SpendData zzzBlank: Chrome(Bing) search + allowlisted manufacturer enrichment (Selenium Manager)."
    )
    p.add_argument("--source-folder", default=DEFAULT_SOURCE_FOLDER)
    p.add_argument("--output-folder", default=DEFAULT_OUTPUT_FOLDER)
    p.add_argument("--headless", action="store_true", help="Run Chrome headless.")
    p.add_argument("--verbose", action="store_true")
    p.add_argument(
        "--allowlist",
        default=",".join(ALLOWLIST),
        help="Comma-separated allowlisted domains.",
    )
    p.add_argument(
        "--sleep-sec",
        type=float,
        default=0.8,
        help="Delay between lookups to reduce CAPTCHAs/throttling.",
    )
    return p


def main() -> int:
    args = build_parser().parse_args()
    setup_logging(args.verbose)

    allowlist = [d.strip().lower() for d in str(args.allowlist).split(",") if d.strip()]

    src = newest_file(Path(args.source_folder))
    raw = read_input(src)
    logging.info(f"Rows read: {len(raw):,}")

    driver = build_chrome_driver(headless=args.headless)
    try:
        out_df = enrich_manufacturers(raw, driver, allowlist=allowlist, sleep_sec=float(args.sleep_sec))
    finally:
        driver.quit()

    out_path = write_output(out_df, Path(args.output_folder), src)
    logging.info(f"Output written: {out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
