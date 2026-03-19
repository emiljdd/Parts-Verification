# -*- coding: utf-8 -*-
"""
Created on Mon Dec 22 14:38:57 2025

@author: ejdiguilio
"""

import argparse
import os
import re
import time
import hashlib
import subprocess
import random
import logging
from datetime import datetime
from typing import List, Dict, Any

import pandas as pd

# --- NEW IMPORTS FOR CHROME AUTOMATION ---
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

# ---------------------------------------------------------------------------
# 1. Configuration
# ---------------------------------------------------------------------------

CONFIG = {
    "columns": {
        "mappings": {
            "supplier": ["Supplier", "Vendor"],
            "orig_pn": ["Original Part Number", "Part Number", "P/N", "SKU"],
            "mfr": ["Manufacturer", "Brand", "Make"],
            "status": ["Status", "Verification Status"],
        },
        "output": [
            "Manufacturer", "Original Part Number", "Verified Manufacturer Part Number", 
            "Verified Manufacturer Name", "Concise Technical Description", 
            "Verification Notes", "Status", "Confidence Score", 
            "Is Duplicate", "Duplicate Count"
        ]
    },
    "search": {
        # headless=True runs Chrome in background. Set to False to watch it work.
        "headless": True, 
        "min_delay": 3.0, 
        "max_delay": 7.0,
    },
    "priorities": ["System Sensor", "Fire-Lite", "Bosch", "Honeywell"]
}

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# ---------------------------------------------------------------------------
# 2. Helper Classes
# ---------------------------------------------------------------------------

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
    def normalize_pn(val) -> str:
        if pd.isna(val): return ""
        return "".join(ch for ch in str(val).upper() if ch.isalnum())

    @staticmethod
    def get_column_name(df: pd.DataFrame, key: str) -> str:
        possibilities = CONFIG["columns"]["mappings"].get(key, [])
        for p in possibilities:
            if p in df.columns: return p
        if key in CONFIG["columns"]["output"]: return key
        return possibilities[0] if possibilities else key

# ---------------------------------------------------------------------------
# 3. Chrome Search Client (Selenium)
# ---------------------------------------------------------------------------

class ChromeClient:
    def __init__(self):
        self.driver = self._setup_driver()

    def _setup_driver(self):
        """Initializes a real Chrome browser instance."""
        logging.info("Launching Chrome...")
        chrome_options = Options()
        
        if CONFIG["search"]["headless"]:
            chrome_options.add_argument("--headless") 
            
        # Anti-detection settings (Makes Google think we are human)
        chrome_options.add_argument("--window-size=1920,1080")
        chrome_options.add_argument("--disable-blink-features=AutomationControlled")
        chrome_options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36")
        
        # Suppress logging
        chrome_options.add_argument("--log-level=3")

        service = Service(ChromeDriverManager().install())
        return webdriver.Chrome(service=service, options=chrome_options)

    def search_google(self, query: str) -> List[Dict[str, str]]:
        """Navigates to Google and extracts results."""
        # Random delay to look human
        time.sleep(random.uniform(CONFIG["search"]["min_delay"], CONFIG["search"]["max_delay"]))
        
        url = f"https://www.google.com/search?q={query}"
        try:
            self.driver.get(url)
            
            # Wait for results to load (look for the 'search' id or 'rso' div)
            WebDriverWait(self.driver, 5).until(
                EC.presence_of_element_located((By.ID, "search"))
            )

            results = []
            # Google search results usually sit in div.g
            elements = self.driver.find_elements(By.CSS_SELECTOR, "div.g")
            
            for el in elements[:5]: # Only top 5
                try:
                    title_el = el.find_element(By.TAG_NAME, "h3")
                    link_el = el.find_element(By.TAG_NAME, "a")
                    
                    # Snippets are harder to catch consistently, try common classes
                    snippet = ""
                    try:
                        snippet = el.find_element(By.CSS_SELECTOR, "div.VwiC3b").text
                    except:
                        pass

                    results.append({
                        "title": title_el.text,
                        "url": link_el.get_attribute("href"),
                        "snippet": snippet
                    })
                except:
                    continue # Skip malformed results
            return results

        except Exception as e:
            logging.warning(f"Chrome search error: {e}")
            return []

    def resolve(self, mfr: str, pn: str) -> Dict[str, Any]:
        clean_pn = str(pn).strip()
        clean_mfr = str(mfr).strip()
        
        if not clean_pn:
            return {"status": "No Match", "confidence": 0.0, "notes": "Missing PN"}

        query = f"{clean_mfr} {clean_pn} datasheet"
        hits = self.search_google(query)
        
        best = None
        # Heuristic: Look for PN in title
        for h in hits:
            if clean_pn.upper() in h["title"].upper():
                best = h
                if clean_mfr and clean_mfr.upper() in h["title"].upper():
                    break 
        
        if not best and hits:
            best = hits[0]

        if not best:
            return {"status": "No Match", "confidence": 0.1, "notes": "No web results"}

        # Scoring
        conf = 0.5
        title_upper = best["title"].upper()
        if clean_mfr.upper() in title_upper: conf += 0.2
        if clean_pn.upper() in title_upper: conf += 0.25
        
        return {
            "status": "Verified" if conf >= 0.7 else "Manual Review",
            "confidence": round(min(conf, 0.99), 2),
            "concise": best["title"][:180], # Google titles are usually concise
            "notes": f"Hit: {best['url']}"
        }

    def close(self):
        if self.driver:
            self.driver.quit()

# ---------------------------------------------------------------------------
# 4. Excel Manager (Same as before)
# ---------------------------------------------------------------------------

class ExcelManager:
    def __init__(self, filepath: str, kill_excel: bool = False):
        self.filepath = filepath
        self.kill_excel = kill_excel
        self.sheets = {}
        self.req_cols = CONFIG["columns"]["output"]

    def load(self):
        if not os.path.exists(self.filepath):
            raise FileNotFoundError(f"Master file not found: {self.filepath}")
        xls = pd.ExcelFile(self.filepath)
        for name in xls.sheet_names:
            self.sheets[name] = pd.read_excel(self.filepath, sheet_name=name)
        if "Data" not in self.sheets:
            self.sheets["Data"] = pd.DataFrame(columns=self.req_cols)
        
        # Ensure Version Log
        if "Version Log" not in self.sheets:
            self.sheets["Version Log"] = pd.DataFrame(columns=["Timestamp", "Rows Attempted", "Notes"])

        # Normalize Columns
        df = self.sheets["Data"]
        for c in self.req_cols:
            if c not in df.columns: df[c] = None
        self.sheets["Data"] = df

    def atomic_save(self) -> str:
        ts = datetime.utcnow().strftime("%Y%m%dT%H%M%S")
        tmp_path = self.filepath.replace(".xlsx", f"_tmp_{ts}.xlsx")
        
        with pd.ExcelWriter(tmp_path, engine="openpyxl", mode="w") as writer:
            for name, df in self.sheets.items():
                clean_df = df.drop(columns=[c for c in df.columns if c.startswith("__")], errors="ignore")
                clean_df.to_excel(writer, index=False, sheet_name=name)
        
        checksum = Utils.md5_of_file(tmp_path)
        if self.kill_excel and os.name == 'nt':
            subprocess.run(['taskkill', '/IM', 'EXCEL.EXE', '/F'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, shell=True)
            
        for _ in range(5):
            try:
                os.replace(tmp_path, self.filepath)
                return checksum
            except PermissionError:
                time.sleep(1.0)
        return checksum

# ---------------------------------------------------------------------------
# 5. Main Execution
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--master", required=True, help="Path to Excel file")
    parser.add_argument("--batch-size", type=int, default=10) # Lower batch size for Chrome
    parser.add_argument("--kill-excel", action="store_true")
    args = parser.parse_args()

    excel = ExcelManager(args.master, kill_excel=args.kill_excel)
    client = ChromeClient() # Initializes Chrome

    try:
        logging.info("Loading workbook...")
        excel.load()
        df = excel.sheets["Data"]

        col_status = Utils.get_column_name(df, "status")
        col_mfr = Utils.get_column_name(df, "mfr")
        col_opn = Utils.get_column_name(df, "orig_pn")

        mask_todo = df[col_status].fillna("").astype(str).str.strip().isin(["", "Unverified", "Manual Review", "nan", "None"])
        todo_indices = df[mask_todo].index.tolist()

        if not todo_indices:
            print("No work to do.")
            return

        batch_indices = todo_indices[:args.batch_size]
        logging.info(f"Processing {len(batch_indices)} rows using Chrome...")

        for idx in batch_indices:
            row = df.loc[idx]
            mfr = row[col_mfr]
            pn = row[col_opn]
            
            logging.info(f"Searching Google: {mfr} - {pn}")
            result = client.resolve(mfr, pn)

            df.at[idx, "Verified Manufacturer Part Number"] = pn
            df.at[idx, "Verified Manufacturer Name"] = mfr
            df.at[idx, "Concise Technical Description"] = result.get("concise")
            df.at[idx, "Verification Notes"] = result.get("notes")
            df.at[idx, "Status"] = result.get("status")
            df.at[idx, "Confidence Score"] = result.get("confidence")

        # Save
        excel.sheets["Data"] = df
        checksum = excel.atomic_save()
        logging.info(f"Batch Complete. Saved with Checksum: {checksum}")

    finally:
        # ALWAYS Close Chrome, even if script crashes
        logging.info("Closing Chrome...")
        client.close()

if __name__ == "__main__":
    main()