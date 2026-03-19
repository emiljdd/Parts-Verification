# -*- coding: utf-8 -*-
"""
Created on Mon Dec 22 15:56:40 2025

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

# You can edit this list anytime
DEFAULT_ALLOWLIST = [
    "axis.com",
    "adiglobaldistribution.us",
    "alarmax.com",
    "tdsynnex.com",
    "ec.synnex.com",
    "scansource.com",
    "anixter.com",
    "wesco.com",
]


# -----------------------------
# Logging
# -----------------------------

def setup_logging(verbose: bool) -> None:
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(level=level, format="%(asctime)s | %(levelname)s | %(message)s")


# -----------------------------
# File utilities
# -----------------------------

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


# -----------------------------
# Cleaning helpers
# -----------------------------

_money_re = re.compile(r"[^\d\.\-]")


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


# -----------------------------
# Allowlist helpers
# -----------------------------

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


# -----------------------------
# Selenium (Chrome) helpers
# -----------------------------

def build_chrome_driver(headless: bool, chromedriver_path: Optional[str]):
    """
    Uses a locally installed chromedriver.exe.
    This avoids webdriver-manager downloads (your environment blocks those).
    """
    try:
        from selenium import webdriver  # type: ignore
        from selenium.webdriver.chrome.options import Options  # type: ignore
        from selenium.webdriver.chrome.service import Service  # type: ignore
    except Exception as e:
        raise RuntimeError(
            "Missing Selenium dependency. Install:\n"
            "  pip install selenium beautifulsoup4 lxml\n"
            f"Original import error: {e}"
        )

    if not chromedriver_path:
        raise RuntimeError(
            "ChromeDriver path not provided. Install chromedriver.exe and pass --chromedriver-path.\n"
            "Example: --chromedriver-path \"C:\\Tools\\chromedriver.exe\""
        )

    p = Path(chromedriver_path)
    if not p.exists():
        raise FileNotFoundError(f"chromedriver.exe not found at: {p}")

    opts = Options()
    if headless:
        # New headless for modern Chrome
        opts.add_argument("--headless=new")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--window-size=1400,900")
    opts.add_argument("--disable-dev-shm-usage")

    service = Service(str(p))
    driver = webdriver.Chrome(service=service, options=opts)
    driver.set_page_load_timeout(30)
    return driver


# -----------------------------
# Web search in Chrome (Bing)
# -----------------------------

def bing_search_first_allowlisted(driver, query: str, allowlist: list[str], max_results_to_check: int = 8) -> Optional[str]:
    from selenium.webdriver.common.by import By  # type: ignore
    from selenium.webdriver.support.ui import WebDriverWait  # type: ignore
    from selenium.webdriver.support import expected_conditions as EC  # type: ignore

    try:
        driver.get("https://www.bing.com/")
        box = WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.NAME, "q")))
        box.clear()
        box.send_keys(query)
        box.submit()

        WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.CSS_SELECTOR, "li.b_algo h2 a")))
        links = driver.find_elements(By.CSS_SELECTOR, "li.b_algo h2 a")

        for a in links[:max_results_to_check]:
            href = (a.get_attribute("href") or "").strip()
            if href and is_allowlisted(href, allowlist):
                return href

        return None
    except Exception as e:
        logging.warning(f"Bing search failed for query [{query}]: {e}")
        return None


# -----------------------------
# Manufacturer extraction
# -----------------------------

_JSONLD_SCRIPT_RE = re.compile(
    r'<script[^>]+type=["\']application/ld\+json["\'][^>]*>(.*?)</script>',
    re.IGNORECASE | re.DOTALL,
)

def extract_brand_from_jsonld(html: str) -> Optional[str]:
    matches = _JSONLD_SCRIPT_RE.findall(html)
    for raw in matches:
        raw = raw.strip()
        if not raw:
            continue
        try:
            obj = json.loads(raw)
        except Exception:
            continue

        candidates = obj if isinstance(obj, list) else [obj]
        for item in candidates:
            if not isinstance(item, dict):
                continue

            if "@graph" in item and isinstance(item["@graph"], list):
                candidates.extend([x for x in item["@graph"] if isinstance(x, dict)])

            t = str(item.get("@type", "")).lower()
            if "product" not in t:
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
    try:
        from bs4 import BeautifulSoup  # type: ignore
    except Exception as e:
        raise RuntimeError(
            "Missing BeautifulSoup/lxml dependencies. Install:\n"
            "  pip install beautifulsoup4 lxml\n"
            f"Original import error: {e}"
        )

    soup = BeautifulSoup(html, "lxml")

    for attrs in ({"property": "og:brand"}, {"name": "brand"}, {"name": "manufacturer"}):
        tag = soup.find("meta", attrs)
        if tag and tag.get("content"):
            val = str(tag.get("content")).strip()
            if 2 <= len(val) <= 60:
                return val

    text = soup.get_text(" ", strip=True)
    for p in (
        r"Manufacturer\s*[:\-]\s*([A-Za-z0-9&\-\.\s]{2,60})",
        r"Brand\s*[:\-]\s*([A-Za-z0-9&\-\.\s]{2,60})",
    ):
        m = re.search(p, text, flags=re.IGNORECASE)
        if m:
            val = re.split(r"[|•\n\r\t]", m.group(1).strip())[0].strip()
            val = re.sub(r"\s{2,}", " ", val)
            if 2 <= len(val) <= 60:
                return val

    return None


def resolve_manufacturer_from_url(driver, url: str) -> str:
    driver.get(url)
    time.sleep(0.5)
    html = driver.page_source or ""

    brand = extract_brand_from_jsonld(html)
    if brand:
        return brand

    return extract_manufacturer_fallback(html) or ""


# -----------------------------
# Main transform
# -----------------------------

def enrich_manufacturers(df: pd.DataFrame, driver, allowlist: list[str], sleep_sec: float = 0.5) -> pd.DataFrame:
    out = ensure_expected_columns(df)

    out["Item Number"] = clean_item_number(out["Item Number"])
    out["QTY Ordered"] = to_int(out["QTY Ordered"])
    out["Extended Cost"] = to_float_money(out["Extended Cost"])
    out["Average of Unit Cost"] = to_float_money(out["Average of Unit Cost"])
    out["Last testDescription"] = out["Last testDescription"].astype(str).str.strip()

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

        if (not item and not desc) or item.upper() == "NONINV":
            cache[cache_key] = ("", "")
            manufacturers.append("")
            urls.append("")
            continue

        query = f"\"{item}\" {desc} manufacturer OR brand"
        link = bing_search_first_allowlisted(driver, query, allowlist) or ""
        mfg = resolve_manufacturer_from_url(driver, link) if link else ""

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


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="SpendData zzzBlank: Chrome(Bing) search + allowlisted manufacturer enrichment.")
    p.add_argument("--source-folder", default=DEFAULT_SOURCE_FOLDER)
    p.add_argument("--output-folder", default=DEFAULT_OUTPUT_FOLDER)
    p.add_argument("--headless", action="store_true", help="Run Chrome headless.")
    p.add_argument(
        "--allowlist",
        default=",".join(DEFAULT_ALLOWLIST),
        help="Comma-separated allowlisted domains.",
    )
    p.add_argument(
        "--chromedriver-path",
        default=None,
        help="Full path to chromedriver.exe (required). Example: C:\\Tools\\chromedriver.exe",
    )
    p.add_argument("--verbose", action="store_true")
    return p


def main() -> int:
    args = build_parser().parse_args()
    setup_logging(args.verbose)

    source_folder = Path(args.source_folder)
    output_folder = Path(args.output_folder)
    allowlist = [d.strip().lower() for d in str(args.allowlist).split(",") if d.strip()]

    src = newest_file(source_folder)
    raw = read_input(src)
    logging.info(f"Rows read: {len(raw):,}")

    driver = build_chrome_driver(headless=args.headless, chromedriver_path=args.chromedriver_path)
    try:
        out_df = enrich_manufacturers(raw, driver, allowlist=allowlist)
    finally:
        driver.quit()

    out_path = write_output(out_df, output_folder, src)
    logging.info(f"Output written: {out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
