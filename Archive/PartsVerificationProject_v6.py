# -*- coding: utf-8 -*-
"""
Created on Mon Dec 22 18:41:59 2025

@author: ejdiguilio
"""

import argparse
import json
import logging
import re
import time
import random
import os
from datetime import datetime
from pathlib import Path
from typing import Iterable, Optional, Tuple, List, Dict, Any
from urllib.parse import urlparse

import pandas as pd

# --- SELENIUM & WEBDRIVER MANAGER ---
from selenium import webdriver
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.chrome.options import Options as ChromeOptions
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

# ============================================================
# 1. DYNAMIC CONFIGURATION
# ============================================================

CONFIG = {
    "paths": {
        "input_folder": "Input_Data",
        "output_folder": "Output_Data"
    },
    "columns": {
        "item_id": ["Item Number", "Item #", "Part Number", "Material", "SKU"],
        "description": ["Description", "Item Description", "Product Name", "Desc"],
    },
    "scraping": {
        "domain_allowlist": [
            "axis.com", "adiglobaldistribution.us", "alarmax.com", 
            "ec.synnex.com", "scansource.com", "anixter.com", "bosch.com"
        ],
        "user_agents": [
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36",
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/14.1.1 Safari/605.1.15",
        ],
        "min_delay": 3.0,  # Slower for Google to avoid blocking
        "max_delay": 6.0
    }
}

# ============================================================
# 2. UTILITY CLASSES
# ============================================================

class FileUtils:
    @staticmethod
    def get_column_name(df: pd.DataFrame, key: str) -> str:
        possible_names = CONFIG["columns"].get(key, [])
        for name in possible_names:
            if name in df.columns: return name
            for col in df.columns:
                if col.lower() == name.lower(): return col
        return ""

    @staticmethod
    def newest_file(folder: Path, supported_exts: set) -> Path:
        if not folder.exists():
            folder.mkdir(parents=True)
            raise FileNotFoundError(f"Created folder {folder}. Please place input files there.")
        
        candidates = [p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in supported_exts]
        if not candidates:
            raise FileNotFoundError(f"No files found in {folder}")
        return max(candidates, key=lambda p: p.stat().st_mtime)

class TextUtils:
    @staticmethod
    def normalize_item(val: Any) -> str:
        s = str(val).strip().upper()
        s = re.sub(r"\s+", "", s)
        for char in ["\u2011", "\u2013", "\u2014"]:
            s = s.replace(char, "-")
# %%
        return "NONINV" if "NONINV" in s else s
# %%

# %%

# %%

# %%

# %%

# %%

# %%

# %%

# %%

# %%

# %%

