# -*- coding: utf-8 -*-
"""
Created on Mon Dec 22 15:11:39 2025

@author: ejdiguilio
"""

# file: tools/dynamic_verifier.py
from __future__ import annotations

import argparse
import difflib
import hashlib
import json
import logging
import os
import random
import re
import subprocess
import sys
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence

import pandas as pd

# Optional YAML
try:
    import yaml  # type: ignore
except Exception:
    yaml = None

# Optional Selenium stack (only used by ChromeClient)
try:
    from selenium import webdriver
    from selenium.webdriver.chrome.service import Service
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from webdriver_manager.chrome import ChromeDriverManager
except Exception:
    webdriver = None  # type: ignore


DEFAULT_CONFIG: Dict[str, Any] = {
    "columns": {
        "mappings": {
            "supplier": ["Supplier", "Vendor"],
            "orig_pn": ["Original Part Number", "Part Number", "P/N", "SKU"],
            "mfr": ["Manufacturer", "Brand", "Make"],
            "status": ["Status", "Verification Status"],
        },
        "output": [
            "Manufacturer",
            "Original Part Number",
            "Verified Manufacturer Part Number",
            "Verified Manufacturer Name",
            "Concise Technical Description",
            "Verification Notes",
            "Status",
            "Confidence Score",
            "Is Duplicate",
            "Duplicate Count",
        ],
    },
    "search": {
        "engine": "chrome",  # chrome | dummy
        "headless": True,
        "min_delay": 3.0,
        "max_delay": 7.0,
        "max_results": 5,
        "timeout_sec": 8,
        "retries": 2,
        "backoff_factor": 1.7,
        "user_agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        ),
    },
    "priorities": ["System Sensor", "Fire-Lite", "Bosch", "Honeywell"],
}


class Utils:
    @staticmethod
    def now_utc() -> str:
        return datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S UTC")

    @staticmethod
    def md5_of_file(path: str) -> str:
        h = hashlib.md5()
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(8192), b""):
                h.update(chunk)
        return h.hexdigest()

    @staticmethod
    def trim_string_cells(df: pd.DataFrame) -> pd.DataFrame:
        obj_cols = df.select_dtypes(include=["object", "string"]).columns
        for col in obj_cols:
            df[col] = df[col].map(lambda x: x.strip() if isinstance(x, str) else x)
        return df

    @staticmethod
    def norm(s: Any) -> str:
        if pd.isna(s):
            return ""
        return re.sub(r"\s+", " ", str(s).strip())


def load_config(path: Optional[str]) -> Dict[str, Any]:
    cfg = DEFAULT_CONFIG.copy()
    if not path:
        return cfg
    p = Path(path)
    if not p.exists():
        raise SystemExit(f"--config not found: {p}")
    try:
        if p.suffix.lower() in {".yaml", ".yml"}:
            if yaml is None:
                raise SystemExit("PyYAML not installed; use JSON or install pyyaml.")
            loaded = yaml.safe_load(p.read_text(encoding="utf-8")) or {}
        else:
            loaded = json.loads(p.read_text(encoding="utf-8"))
        for k, v in loaded.items():
            if isinstance(v, dict) and isinstance(cfg.get(k), dict):
                cfg[k].update(v)
            else:
                cfg[k] = v
    except Exception as exc:
        raise SystemExit(f"Failed to parse config: {exc}") from exc
    return cfg


def overlay_args(cfg: Dict[str, Any], args: argparse.Namespace) -> Dict[str, Any]:
    sc = cfg.setdefault("search", {})
    if args.engine:
        sc["engine"] = args.engine
    if args.min_delay is not None:
        sc["min_delay"] = float(args.min_delay)
    if args.max_delay is not None:
        sc["max_delay"] = float(args.max_delay)
    if args.max_results is not None:
        sc["max_results"] = int(args.max_results)
    if args.headless is not None:
        sc["headless"] = bool(args.headless)
    return cfg


def resolve_column(
    df: pd.DataFrame,
    keys: Sequence[str],
    synonyms: Dict[str, List[str]],
    fuzzy: bool = True,
) -> Optional[str]:
    cols = list(df.columns)
    lookup = {c.lower(): c for c in cols}
    for k in keys:
        if k.lower() in lookup:
            return lookup[k.lower()]
    for k in keys:
        for cand in synonyms.get(k, []):
            if cand.lower() in lookup:
                return lookup[cand.lower()]
    if not fuzzy:
        return None
    candidates = [c.lower() for c in cols]
    for k in keys:
        match = difflib.get_close_matches(k.lower(), candidates, n=1, cutoff=0.8)
        if match:
            return lookup[match[0]]
    return None


@dataclass
class SearchResult:
    status: str
    confidence: float
    concise: str
    notes: str


class BaseSearchClient:
    def resolve(self, mfr: str, pn: str) -> SearchResult:
        raise NotImplementedError

    def close(self) -> None:
        pass


class DummyClient(BaseSearchClient):
    def resolve(self, mfr: str, pn: str) -> SearchResult:
        if not Utils.norm(pn):
            return SearchResult("No Match", 0.0, "", "Missing PN")
        concise = f"{Utils.norm(mfr)} {Utils.norm(pn)} (no lookup)"
        return SearchResult("Manual Review", 0.2, concise[:180], "Dummy engine")


class ChromeClient(BaseSearchClient):
    def __init__(self, cfg: Dict[str, Any]):
        if webdriver is None:
            raise SystemExit("Selenium not available; install selenium + webdriver-manager.")
        self.cfg = cfg
        self.driver = self._setup_driver()

    def _setup_driver(self):
        opts = Options()
        if self.cfg.get("headless", True):
            opts.add_argument("--headless=new")
        opts.add_argument("--window-size=1920,1080")
        opts.add_argument("--disable-blink-features=AutomationControlled")
        ua = self.cfg.get("user_agent") or DEFAULT_CONFIG["search"]["user_agent"]
        opts.add_argument(f"user-agent={ua}")
        opts.add_argument("--log-level=3")
        service = Service(ChromeDriverManager().install())
        return webdriver.Chrome(service=service, options=opts)

    def _sleep_human(self, attempt: int = 0) -> None:
        jitter = random.uniform(self.cfg["min_delay"], self.cfg["max_delay"])
        if attempt:
            jitter += (self.cfg.get("backoff_factor", 1.5) ** attempt)
        time.sleep(jitter)

    def search_google(self, query: str) -> List[Dict[str, str]]:
        self._sleep_human()
        url = f"https://www.google.com/search?q={query}"
        timeout = int(self.cfg.get("timeout_sec", 8))
        max_results = int(self.cfg.get("max_results", 5))
        try:
            self.driver.get(url)
            WebDriverWait(self.driver, timeout).until(
                EC.presence_of_element_located((By.ID, "search"))
            )
            results: List[Dict[str, str]] = []
            for el in self.driver.find_elements(By.CSS_SELECTOR, "div.g")[:max_results]:
                try:
                    title_el = el.find_element(By.TAG_NAME, "h3")
                    link_el = el.find_element(By.TAG_NAME, "a")
                    snippet = ""
                    try:
                        snippet = el.find_element(By.CSS_SELECTOR, "div.VwiC3b").text
                    except Exception:
                        pass
                    results.append(
                        {
                            "title": title_el.text,
                            "url": link_el.get_attribute("href"),
                            "snippet": snippet,
                        }
                    )
                except Exception:
                    continue
            return results
        except Exception as e:
            logging.warning("Chrome search error: %s", e)
            return []

    def resolve(self, mfr: str, pn: str) -> SearchResult:
        clean_pn = Utils.norm(pn)
        clean_mfr = Utils.norm(mfr)
        if not clean_pn:
            return SearchResult("No Match", 0.0, "", "Missing PN")
        query = f"{clean_mfr} {clean_pn} datasheet".strip()
        attempts = int(self.cfg.get("retries", 1)) + 1
        hits: List[Dict[str, str]] = []
        for attempt in range(attempts):
            hits = self.search_google(query)
            if hits:
                break
            self._sleep_human(attempt + 1)
        if not hits:
            return SearchResult("No Match", 0.1, "", "No web results")
        best = None
        for h in hits:
            title = (h.get("title") or "").upper()
            if clean_pn.upper() in title:
                best = h
                if clean_mfr and clean_mfr.upper() in title:
                    break
        if not best:
            best = hits[0]
        conf = 0.5
        title_upper = (best.get("title") or "").upper()
        if clean_mfr.upper() in title_upper:
            conf += 0.2
        if clean_pn.upper() in title_upper:
            conf += 0.25
        status = "Verified" if conf >= 0.7 else "Manual Review"
        concise = (best.get("title") or "")[:180]
        notes = f"Hit: {best.get('url')}"
        return SearchResult(status, round(min(conf, 0.99), 2), concise, notes)

    def close(self) -> None:
        try:
            if self.driver:
                self.driver.quit()
        except Exception:
            pass


def make_client(cfg: Dict[str, Any]) -> BaseSearchClient:
    engine = str(cfg.get("search", {}).get("engine", "chrome")).lower()
    if engine == "chrome":
        return ChromeClient(cfg["search"])
    if engine == "dummy":
        return DummyClient()
    raise SystemExit(f"Unsupported engine: {engine}")


class ExcelManager:
    def __init__(self, filepath: str, required_cols: Sequence[str], kill_excel: bool = False):
        self.filepath = filepath
        self.kill_excel = kill_excel
        self.sheets: Dict[str, pd.DataFrame] = {}
        self.req_cols = list(required_cols)

    def load(self) -> None:
        if not os.path.exists(self.filepath):
            raise FileNotFoundError(f"Master file not found: {self.filepath}")
        xls = pd.ExcelFile(self.filepath)
        for name in xls.sheet_names:
            self.sheets[name] = pd.read_excel(self.filepath, sheet_name=name)
        if "Data" not in self.sheets:
            self.sheets["Data"] = pd.DataFrame(columns=self.req_cols)
        # Ensure Version Log with new columns
        need_cols = ["Timestamp", "Rows Attempted", "Rows Total", "Output Path", "Notes"]
        if "Version Log" not in self.sheets:
            self.sheets["Version Log"] = pd.DataFrame(columns=need_cols)
        else:
            for c in need_cols:
                if c not in self.sheets["Version Log"].columns:
                    self.sheets["Version Log"][c] = None
        # Ensure required cols in Data
        df = self.sheets["Data"]
        for c in self.req_cols:
            if c not in df.columns:
                df[c] = None
        self.sheets["Data"] = Utils.trim_string_cells(df)

    def atomic_save(self, dest_path: Optional[str] = None) -> tuple[str, str]:
        """
        Write sheets to dest_path (or self.filepath if None) using a temp file then os.replace.
        Returns (final_path, checksum).
        """
        final_path = Path(dest_path or self.filepath)
        if final_path.suffix.lower() != ".xlsx":
            raise SystemExit(f"Output path must end with .xlsx: {final_path}")
        final_path.parent.mkdir(parents=True, exist_ok=True)

        ts = datetime.utcnow().strftime("%Y%m%dT%H%M%S")
        tmp_path = str(final_path).replace(".xlsx", f"_tmp_{ts}.xlsx")

        with pd.ExcelWriter(tmp_path, engine="openpyxl", mode="w") as writer:
            for name, df in self.sheets.items():
                clean_df = df.drop(columns=[c for c in df.columns if str(c).startswith("__")], errors="ignore")
                clean_df = Utils.trim_string_cells(clean_df)
                clean_df.to_excel(writer, index=False, sheet_name=name)

        checksum = Utils.md5_of_file(tmp_path)

        if self.kill_excel and os.name == "nt":
            subprocess.run(
                ["taskkill", "/IM", "EXCEL.EXE", "/F"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                shell=True,
            )

        for _ in range(5):
            try:
                os.replace(tmp_path, final_path)
                return str(final_path), checksum
            except PermissionError:
                time.sleep(1.0)
        # Last resort return even if replace didn't succeed (rare)
        return str(final_path), checksum


def compute_todo_indices(df: pd.DataFrame, status_col: str, resume_verified: bool) -> List[int]:
    statuses_unverified = {"", "unverified", "manual review", "nan", "none"}
    col = df[status_col].fillna("").astype(str).str.strip().str.lower()
    mask = col.isin(statuses_unverified)
    if resume_verified:
        pass
    return df[mask].index.tolist()


def prioritize_indices(df: pd.DataFrame, idxs: List[int], mfr_col: str, priorities: Sequence[str]) -> List[int]:
    if not priorities:
        return idxs
    pri = [p.lower() for p in priorities]
    priority_idxs = [i for i in idxs if str(df.at[i, mfr_col]).strip().lower() in pri]
    rest = [i for i in idxs if i not in priority_idxs]
    return priority_idxs + rest


def update_row(df: pd.DataFrame, idx: int, mfr: str, pn: str, res: SearchResult) -> None:
    df.at[idx, "Verified Manufacturer Part Number"] = pn
    df.at[idx, "Verified Manufacturer Name"] = mfr
    df.at[idx, "Concise Technical Description"] = res.concise
    df.at[idx, "Verification Notes"] = res.notes
    df.at[idx, "Status"] = res.status
    df.at[idx, "Confidence Score"] = res.confidence


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Dynamic part verification with pluggable search and robust column mapping.")
    p.add_argument("--master", required=True, help="Path to Excel master file (.xlsx)")
    p.add_argument("--out", default=None, help="Optional output .xlsx path; if omitted, overwrite --master atomically.")
    p.add_argument("--config", default=None, help="Path to config JSON/YAML.")
    p.add_argument("--engine", choices=["chrome", "dummy"], default=None, help="Search engine backend.")
    p.add_argument("--batch-size", type=int, default=10, help="Rows to process per run.")
    p.add_argument("--resume", action="store_true", help="Skip rows already Verified.")
    p.add_argument("--kill-excel", action="store_true", help="Force-close Excel before save (Windows).")
    p.add_argument("--min-delay", type=float, default=None, help="Min delay between searches.")
    p.add_argument("--max-delay", type=float, default=None, help="Max delay between searches.")
    p.add_argument("--max-results", type=int, default=None, help="Max search results to inspect.")
    p.add_argument("--headless", dest="headless", action="store_true", help="Run headless browser.")
    p.add_argument("--no-headless", dest="headless", action="store_false", help="Run visible browser.")
    p.set_defaults(headless=None)
    p.add_argument("--log-level", default="INFO", choices=["CRITICAL", "ERROR", "WARNING", "INFO", "DEBUG"])
    return p


def setup_logging(level: str) -> None:
    logging.basicConfig(
        level=getattr(logging, level.upper(), logging.INFO),
        format="%(asctime)s - %(levelname)s - %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = build_parser().parse_args(argv)
    setup_logging(args.log_level)

    cfg = overlay_args(load_config(args.config), args)

    excel = ExcelManager(args.master, required_cols=cfg["columns"]["output"], kill_excel=args.kill_excel)

    try:
        client = make_client(cfg)
    except SystemExit as e:
        logging.error(str(e))
        return 2

    try:
        logging.info("Loading workbook...")
        excel.load()
        df = excel.sheets["Data"]

        syn = cfg["columns"]["mappings"]
        col_status = resolve_column(df, ["Status", "Verification Status"], syn) or "Status"
        col_mfr = resolve_column(df, ["Manufacturer", "Brand", "Make"], syn) or "Manufacturer"
        col_opn = resolve_column(df, ["Original Part Number", "Part Number", "P/N", "SKU"], syn) or "Original Part Number"

        if col_status not in df.columns or col_mfr not in df.columns or col_opn not in df.columns:
            missing = [c for c in [col_status, col_mfr, col_opn] if c not in df.columns]
            raise SystemExit(f"Required columns not found or could not be resolved: {missing}")

        todo = compute_todo_indices(df, col_status, resume_verified=args.resume)
        if not todo:
            logging.info("No work to do.")
            return 0

        todo = prioritize_indices(df, todo, col_mfr, cfg.get("priorities", []))
        batch = todo[: max(1, int(args.batch_size))]
        logging.info("Processing %d row(s) via engine=%s ...", len(batch), cfg["search"]["engine"])

        for idx in batch:
            mfr = Utils.norm(df.at[idx, col_mfr])
            pn = Utils.norm(df.at[idx, col_opn])
            if not pn:
                update_row(df, idx, mfr, pn, SearchResult("No Match", 0.0, "", "Missing PN"))
                continue
            logging.info("Resolving: mfr='%s' pn='%s'", mfr, pn)
            try:
                result = client.resolve(mfr, pn)
            except Exception as e:
                logging.warning("Resolve failed (%s). Marking Manual Review.", e)
                result = SearchResult("Manual Review", 0.1, "", f"Error: {e}")
            update_row(df, idx, mfr, pn, result)

        excel.sheets["Data"] = Utils.trim_string_cells(df)

        # Save to desired location (master or --out)
        final_path, checksum = excel.atomic_save(args.out)

        # Version Log entry (output path + row counts)
        vlog_cols = ["Timestamp", "Rows Attempted", "Rows Total", "Output Path", "Notes"]
        vlog = excel.sheets.get("Version Log")
        if vlog is None:
            vlog = pd.DataFrame(columns=vlog_cols)
        for c in vlog_cols:
            if c not in vlog.columns:
                vlog[c] = None
        vlog.loc[len(vlog)] = {
            "Timestamp": Utils.now_utc(),
            "Rows Attempted": len(batch),
            "Rows Total": int(len(df)),
            "Output Path": str(final_path),
            "Notes": f"engine={cfg['search']['engine']}; checksum={checksum}",
        }
        excel.sheets["Version Log"] = vlog

        # Write the log row too (in-place to the same final file)
        final_path, checksum2 = excel.atomic_save(fin
