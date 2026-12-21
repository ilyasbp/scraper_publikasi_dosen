"""
scraper_engine.py
=================
Modul inti mesin ekstraksi Google Scholar, akreditasi SCImagoJR (Scopus Q1-Q4),
dan pencarian akreditasi jurnal nasional (SINTA 1-6).
"""

import csv
import functools
import os
import platform
import random
import re
import subprocess
import threading
import time
import warnings
from datetime import datetime
from difflib import SequenceMatcher
from typing import Any, Dict, List, Optional, Set, Tuple, Union

import openpyxl
import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# Hanya nonaktifkan warning SSL/OpenSSL yang tidak relevan dari urllib3
try:
    import urllib3
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
except Exception:
    pass
warnings.filterwarnings("ignore", category=UserWarning, module="urllib3")

# Direktori default output spreadsheet
OUTPUT_DIR = "hasil_scraping"

# User-Agent standar untuk sesi Selenium dan HTTP
DEFAULT_USER_AGENT = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
)

# ==============================================================================
# POLA REGEX TERKOMPILASI (OPTIMASI PERFORMA)
# ==============================================================================

_RE_AUTHOR_ID = re.compile(r"user=([a-zA-Z0-9_-]+)")
_RE_NON_ALNUM_ID = re.compile(r"[^a-zA-Z0-9_-]")
_RE_NON_ALNUM_SPACE = re.compile(r"[^a-zA-Z0-9\s]")
_RE_MULTI_SPACE = re.compile(r"\s+")
_RE_YEAR_4 = re.compile(r"^(19|20)\d{2}$")
_RE_YEAR_BOUNDARY = re.compile(r"\b(19\d{2}|20\d{2})\b")
_RE_YEAR_20XX = re.compile(r"\b(20\d{2})\b")
_RE_PAREN = re.compile(r"\(.*?\)")
_RE_PAREN_CAPTURE = re.compile(r"\((.*?)\)")
_RE_VOL_TAIL = re.compile(r"\b(vol|volume|no|issue|pp|hal|pages)\b.*", re.IGNORECASE)
_RE_NUM_PAREN = re.compile(r"\d+\s*\([\d\s-]+\).*")
_RE_NUM_COMMA = re.compile(r"\b\d{1,5}\s*,\s*\d+.*")
_RE_NON_ALNUM_LOWER = re.compile(r"[^a-z0-9\s]")

_RE_BIDI = re.compile(r"[\u202a-\u202e]")
_RE_EDGE_NON_WORD = re.compile(r"^[^\w]+|[^\w]+$")
_RE_LEAD_NON_ALNUM = re.compile(r"^([^a-zA-Z0-9]+)")
_RE_TRAIL_NON_ALNUM = re.compile(r"([^a-zA-Z0-9]+)$")
_RE_ALPHA_WORDS = re.compile(r"[a-z]+")

_RE_DOI_PREFIX = re.compile(r"^(https?://(dx\.)?doi\.org/|doi:\s*|doi/)+", re.IGNORECASE)
_RE_DOI_CORE = re.compile(r"(10\.\d{4,9}/[^\s\"'<>]+)")
_RE_DOI_TRAILING = re.compile(r"[\.,;:\)\]>]+$")
_RE_DOI_RAW_HTML = re.compile(r"\b(10\.\d{4,9}/[^\s\"'<>&]+)")

_RE_DD_MM_YYYY = re.compile(r"^\d{2}/\d{2}/\d{4}$")
_RE_YMD = re.compile(r"^(\d{4})[/\-.](0?[1-9]|1[0-2])[/\-.](0?[1-9]|[12]\d|3[01])$")
_RE_DMY = re.compile(r"^(0?[1-9]|[12]\d|3[01])[/\-.](0?[1-9]|1[0-2])[/\-.](\d{4})$")
_RE_YM = re.compile(r"^(\d{4})[/\-.](0?[1-9]|1[0-2])$")
_RE_Y_ONLY = re.compile(r"^(\d{4})$")
_RE_ALPHA_STRIP = re.compile(r"[a-zA-Z]+")
_RE_DAY_CANDIDATE = re.compile(r"\b([0-2]?[0-9]|3[01])\b")

_RE_BOOK_CHAPTER = re.compile(r"^\s*(bab|chapter|bagian)\s+\d+", re.IGNORECASE)
_RE_BOOK_TITLE_PATTERNS = tuple(
    re.compile(p) for p in (
        r"\bbuku\s+ajar\b", r"\bbuku\s+teks\b", r"\bbuku\s+referensi\b",
        r"\bbuku\s+panduan\b", r"\bbuku\s+pedoman\b", r"\bbuku\s+saku\b",
        r"\bmonograf\b", r"\bbook\s+chapter\b", r"\bbunga\s+rampai\b",
        r"\bantologi\b", r"\bkapita\s+selekta\b",
    )
)
_RE_BOOK_DESC_PATTERNS = tuple(
    re.compile(p) for p in (
        r"\bbuku\s+ini\b", r"\bdalam\s+buku\s+ini\b", r"\bhadirnya\s+buku\s+ini\b",
        r"\bpenulisan\s+buku\s+ini\b", r"\bpenerbitan\s+buku\s+ini\b",
        r"\bbuku\s+ajar\s+ini\b", r"\bbuku\s+referensi\s+ini\b",
        r"\bthis\s+book\b", r"\bin\s+this\s+book\b", r"\bthis\s+textbook\b",
        r"\bisbn\s*:\s*[0-9\-]{9,}\b",
    )
)

_RE_PATENT_PATTERNS = tuple(
    re.compile(p) for p in (
        r"\b(paten|patent|patents)\b",
        r"\b(hak cipta|hki|ha-ki)\b",
        r"\b(idp\s*000\d+|ids\s*000\d+)\b",
        r"\b(us\s*patent|ep\s*patent|wo\s*patent)\b",
        r"\b(kemenkumham|kekayaan intelektual|dirjen ki)\b",
    )
)
_RE_PATENT_DESC_PATTERNS = tuple(
    re.compile(p) for p in (r"\b(paten|patent)\b", r"\b(idp\s*000\d+|ids\s*000\d+)\b")
)
_RE_PATENT_TITLE_PATTERNS = tuple(
    re.compile(p) for p in (
        r"\b(paten sederhana|paten granted|us patent|nomor paten)\b",
        r"\b(idp\s*000\d+|ids\s*000\d+)\b",
    )
)

_RE_SINTA_SPLIT = re.compile(r"[:\-–]")
_RE_SINTA_JOURNAL_PREFIX = re.compile(r"^(jurnal|journal)\s+")
_RE_SINTA_STOPWORDS = re.compile(
    r"\b(jurnal|journal|of|the|dan|and|indonesian|indonesia|j|in|for|on)\b"
)
_RE_SINTA_ACRONYM = re.compile(r"^([A-Za-z0-9\s]{2,15})\s*\(")
_RE_SINTA_NON_WORD = re.compile(r"[^\w\s]")
_RE_SINTA_PUNCT = re.compile(r"[\d,\.:-]")
_RE_SINTA_SCORE = re.compile(r"S([1-6])", re.IGNORECASE)
_RE_SINTA_SCORE_FALLBACK = re.compile(r"\b(S[1-6])\b")
_RE_CIT_YEAR = re.compile(r"cit_year=(\d{4})")
_RE_CITES_ID = re.compile(r"[?&]cites=([0-9,]+)")
_RE_END_YEAR = re.compile(r"(\d{4})$")
_RE_HYPERLINK_FORMULA = re.compile(r'=HYPERLINK\([^,]+,\s*"([^"]+)"\)', re.IGNORECASE)
_RE_SITASI_COL = re.compile(r"^Sitasi\s+(\d{4})$")


# ==============================================================================
# 1. UTILITAS SISTEM, BROWSER & SPREADSHEET
# ==============================================================================

def open_output_folder(folder_path: str = OUTPUT_DIR) -> bool:
    """Membuka folder hasil di file manager sistem operasi (Finder di Mac, Explorer di Windows)."""
    abs_path = os.path.abspath(folder_path)
    os.makedirs(abs_path, exist_ok=True)
    sys_name = platform.system()
    try:
        if sys_name == "Darwin":
            subprocess.run(["open", abs_path], check=True)
        elif sys_name == "Windows":
            os.startfile(abs_path)  # type: ignore[attr-defined]
        else:
            subprocess.run(["xdg-open", abs_path], check=True)
        return True
    except Exception as err:
        print(f"Gagal membuka folder: {err}")
        return False


def show_browser_window(driver: Any) -> None:
    """Memunculkan jendela browser ke baris depan (foreground) saat verifikasi robot diperlukan."""
    if not driver:
        return
    try:
        driver.maximize_window()
    except Exception:
        pass
    sys_name = platform.system()
    if sys_name == "Darwin":
        try:
            subprocess.run(
                ["osascript", "-e", 'tell application "Google Chrome" to activate'],
                check=False,
            )
        except Exception:
            pass
    elif sys_name == "Windows":
        try:
            cmd = '(New-Object -ComObject WScript.Shell).AppActivate("Google Chrome")'
            subprocess.run(["powershell", "-Command", cmd], check=False)
        except Exception:
            pass


def hide_browser_window(driver: Any) -> None:
    """Menyembunyikan / me-minimize jendela browser ke latar belakang."""
    if not driver:
        return
    try:
        driver.minimize_window()
    except Exception:
        pass


def create_chrome_driver(headless: bool = False, auto_minimize: bool = False) -> webdriver.Chrome:
    """Factory terpusat untuk membuat instance Selenium Chrome WebDriver."""
    chrome_options = Options()
    if headless:
        chrome_options.add_argument("--headless=new")
        chrome_options.add_argument("--disable-gpu")
    else:
        chrome_options.add_argument("--start-maximized")

    chrome_options.add_argument("--disable-blink-features=AutomationControlled")
    chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    chrome_options.add_experimental_option("useAutomationExtension", False)
    chrome_options.add_argument(f"user-agent={DEFAULT_USER_AGENT}")

    driver = webdriver.Chrome(options=chrome_options)
    if auto_minimize and not headless:
        try:
            time.sleep(0.35)
            hide_browser_window(driver)
        except Exception:
            pass
    return driver


BASE_COLUMN_ORDER = [
    "No",
    "Profil Dosen",
    "Judul Publikasi",
    "Penulis (Authors)",
    "Status Penulis",
    "Nama Jurnal / Prosiding",
    "Publisher",
    "Jenis Jurnal",
    "Terindeks",
    "Kategori Publikasi",
    "Tanggal Terbit",
    "Tahun",
    "Vol/No/Hal",
]


def order_publication_columns(
    df: pd.DataFrame,
    target_years: Optional[List[int]] = None,
    exclude_cols: Optional[Set[str]] = None,
) -> pd.DataFrame:
    """Menyusun urutan kolom standar publikasi secara konsisten untuk ekspor Excel."""
    desired = list(BASE_COLUMN_ORDER)
    if target_years is not None:
        desired.extend(f"Sitasi {yr}" for yr in target_years)
    else:
        sitasi_cols = sorted(
            (c for c in df.columns if _RE_SITASI_COL.match(str(c))),
            key=lambda c: int(_RE_SITASI_COL.match(str(c)).group(1)),  # type: ignore[union-attr]
        )
        desired.extend(sitasi_cols)
    desired.extend(["Total Sitasi Periode", "Total Sitasi (All)", "Link Bukti Sitasi", "Link Artikel", "DOI"])

    excluded = exclude_cols or set()
    desired_set = set(desired)
    ordered = [c for c in desired if c in df.columns and c not in excluded]
    ordered.extend(c for c in df.columns if c not in desired_set and c not in excluded)
    return df[ordered]


def _normalize_excel_url(val: Any) -> Optional[str]:
    """Mengonversi nilai sel Link/DOI menjadi URL valid jika memungkinkan."""
    if not val:
        return None
    s = str(val).strip()
    if s.startswith("http"):
        return s
    if s.startswith("10."):
        return f"https://doi.org/{s}"
    return None


def apply_hyperlinks_to_sheet(ws: Any) -> None:
    """
    Memformat header sheet Excel, menambahkan hyperlink native pada kolom 'Judul Publikasi',
    'Link Artikel', dan 'DOI', serta menyesuaikan lebar kolom agar rapi saat dibuka.
    """
    col_map: Dict[str, int] = {}
    header_fill = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    header_align = Alignment(vertical="center", horizontal="left")

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        if cell.value:
            col_map[str(cell.value).strip()] = col_idx
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align

    ws.freeze_panes = "A2"

    title_col_idx = col_map.get("Judul Publikasi") or col_map.get("Judul") or col_map.get("Judul Artikel")
    link_col_idx = col_map.get("Link Artikel") or col_map.get("Link") or col_map.get("URL")
    cite_proof_col_idx = col_map.get("Link Bukti Sitasi")
    doi_col_idx = col_map.get("DOI") or col_map.get("doi")

    link_font = Font(color="0563C1", underline="single")

    if title_col_idx:
        for row_idx in range(2, ws.max_row + 1):
            title_cell = ws.cell(row=row_idx, column=title_col_idx)
            title_val = title_cell.value
            if not title_val or str(title_val).strip() in ("", "-", "None", "nan"):
                continue

            link_url: Optional[str] = None
            if link_col_idx:
                link_cell = ws.cell(row=row_idx, column=link_col_idx)
                link_url = _normalize_excel_url(link_cell.value)
                if link_url and link_url.startswith("http"):
                    link_cell.hyperlink = link_url
                    link_cell.font = link_font

            if cite_proof_col_idx:
                cite_cell = ws.cell(row=row_idx, column=cite_proof_col_idx)
                cite_url = _normalize_excel_url(cite_cell.value)
                if cite_url and cite_url.startswith("http"):
                    cite_cell.hyperlink = cite_url
                    cite_cell.font = link_font

            doi_url: Optional[str] = None
            if doi_col_idx:
                doi_cell = ws.cell(row=row_idx, column=doi_col_idx)
                doi_url = _normalize_excel_url(doi_cell.value)
                if doi_url:
                    doi_cell.hyperlink = doi_url
                    doi_cell.font = link_font

            target_url = link_url or doi_url
            if target_url:
                title_cell.hyperlink = target_url
                title_cell.font = link_font

    # Auto-fit lebar kolom secara proporsional (batas maks 48 karakter)
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        header_len = len(str(ws.cell(row=1, column=col_idx).value or ""))
        max_len = header_len
        sample_limit = min(ws.max_row, 100)
        for r_idx in range(2, sample_limit + 1):
            val = ws.cell(row=r_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, min(len(str(val)), 48))
        ws.column_dimensions[col_letter].width = max(10, min(max_len + 3, 50))


def update_existing_excel_hyperlinks(folder_path: str = OUTPUT_DIR) -> int:
    """Memperbarui hyperlink & gaya seluruh berkas Excel di folder hasil_scraping."""
    if not os.path.exists(folder_path):
        return 0
    updated_files = 0
    for fname in sorted(os.listdir(folder_path)):
        if fname.lower().endswith(".xlsx") and not fname.startswith("~$"):
            fpath = os.path.join(folder_path, fname)
            try:
                wb = openpyxl.load_workbook(fpath)
                for sname in wb.sheetnames:
                    apply_hyperlinks_to_sheet(wb[sname])
                wb.save(fpath)
                updated_files += 1
            except Exception as e:
                print(f"Gagal memperbarui hyperlink pada {fname}: {e}")
    return updated_files


def extract_author_id(input_str: str) -> str:
    """Mengekstrak Author ID dari teks input mentah atau URL profil Scholar."""
    raw = str(input_str).strip()
    if not raw:
        return "K_X8HzoAAAAJ"
    match = _RE_AUTHOR_ID.search(raw)
    if match:
        return match.group(1)
    if "citations?" in raw and "user=" in raw:
        return raw.split("user=", 1)[1].split("&", 1)[0]
    cleaned = _RE_NON_ALNUM_ID.sub("", raw)
    return cleaned or "K_X8HzoAAAAJ"


def normalize_title_for_matching(text: str) -> str:
    """Normalisasi string judul publikasi untuk perbandingan kemiripan."""
    clean = _RE_NON_ALNUM_SPACE.sub(" ", str(text).lower())
    return " ".join(clean.split())


# ==============================================================================
# 2. DATABASE SCIMAGOJR (OFFLINE SCOPUS QUARTILE ENGINE)
# ==============================================================================

SCIMAGO_CACHE: Dict[str, Dict[str, Any]] = {}
SCIMAGO_LOADED: bool = False
SCIMAGO_ACTIVE_PATH: str = ""
_SCIMAGO_LOCK = threading.Lock()
_VALID_QUARTILES = frozenset({"Q1", "Q2", "Q3", "Q4"})


def get_latest_scimago_csv_path() -> str:
    """Mencari berkas database SCImagoJR terbaru di folder data/ berdasarkan tahun atau modtime."""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    candidates_dirs = (
        os.path.join(base_dir, "data"),
        "data",
        base_dir,
        ".",
    )

    csv_candidates: List[Tuple[int, float, str]] = []
    seen_paths: Set[str] = set()
    for d in candidates_dirs:
        if os.path.isdir(d):
            for fname in os.listdir(d):
                if fname.lower().endswith(".csv") and "scimago" in fname.lower():
                    full_p = os.path.abspath(os.path.join(d, fname))
                    if full_p not in seen_paths and os.path.isfile(full_p):
                        seen_paths.add(full_p)
                        m_year = _RE_YEAR_20XX.search(fname)
                        year = int(m_year.group(1)) if m_year else 0
                        csv_candidates.append((year, os.path.getmtime(full_p), full_p))

    if csv_candidates:
        csv_candidates.sort(key=lambda x: (x[0], x[1]), reverse=True)
        return csv_candidates[0][2]

    default_p = os.path.join(base_dir, "data", "scimagojr 2025.csv")
    return default_p if os.path.exists(default_p) else "data/scimagojr 2025.csv"


def get_active_scimago_name() -> str:
    """Mengembalikan nama berkas database SCImagoJR yang aktif digunakan."""
    global SCIMAGO_ACTIVE_PATH
    if not SCIMAGO_ACTIVE_PATH:
        SCIMAGO_ACTIVE_PATH = get_latest_scimago_csv_path()
    return os.path.basename(SCIMAGO_ACTIVE_PATH)


SCIMAGO_CSV_PATH = get_latest_scimago_csv_path()

_STOPWORDS = frozenset(
    {"on", "of", "and", "the", "in", "for", "a", "an", "to", "with", "at", "by", "part"}
)

_JOURNAL_ABBREVIATIONS = {
    "trans": "transactions", "proc": "proceedings", "j": "journal",
    "int": "international", "conf": "conference", "lett": "letters",
    "sci": "science", "comput": "computer", "res": "research",
    "ann": "annals", "eng": "engineering", "knowl": "knowledge",
    "inf": "information", "sys": "systems", "appl": "applied",
    "electron": "electronic", "commun": "communications", "intell": "intelligence",
    "mag": "magazine", "rev": "review", "bull": "bulletin",
}


def clean_journal_name(name: str) -> str:
    """Membersihkan nama jurnal/prosiding dari nomor volume, nomor terbitan, dan halaman."""
    if not isinstance(name, str) or not name:
        return ""
    cleaned = name.lower().strip()
    if "(" in cleaned:
        cleaned = _RE_PAREN.sub("", cleaned)
    cleaned = _RE_VOL_TAIL.sub("", cleaned)
    cleaned = _RE_NUM_PAREN.sub("", cleaned)
    cleaned = _RE_NUM_COMMA.sub("", cleaned)
    cleaned = _RE_NON_ALNUM_LOWER.sub(" ", cleaned)
    return " ".join(cleaned.split())


def to_token_key(name: str) -> str:
    """Menghasilkan token standar tanpa stopwords & ekspansi singkatan untuk pencocokan jurnal."""
    cleaned = clean_journal_name(name)
    if not cleaned:
        return ""
    return " ".join(
        _JOURNAL_ABBREVIATIONS.get(w, w)
        for w in cleaned.split()
        if w not in _STOPWORDS and _JOURNAL_ABBREVIATIONS.get(w, w) not in _STOPWORDS
    )


def _token_key_from_cleaned(cleaned: str) -> str:
    """Versi cepat to_token_key dari string yang sudah dibersihkan."""
    if not cleaned:
        return ""
    return " ".join(
        mapped
        for w in cleaned.split()
        for mapped in (_JOURNAL_ABBREVIATIONS.get(w, w),)
        if mapped not in _STOPWORDS
    )


def load_scimago_database(csv_path: Optional[str] = None) -> Dict[str, Dict[str, Any]]:
    """Memuat database SCImagoJR ke memori menggunakan csv.DictReader (cepat & hemat memori)."""
    global SCIMAGO_CACHE, SCIMAGO_LOADED, SCIMAGO_ACTIVE_PATH
    if SCIMAGO_LOADED and SCIMAGO_CACHE and csv_path is None:
        return SCIMAGO_CACHE

    with _SCIMAGO_LOCK:
        if SCIMAGO_LOADED and SCIMAGO_CACHE and csv_path is None:
            return SCIMAGO_CACHE

        target_path = csv_path or get_latest_scimago_csv_path()
        if not os.path.exists(target_path):
            return {}

        cache: Dict[str, Dict[str, Any]] = {}
        try:
            with open(target_path, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
                reader = csv.DictReader(f, delimiter=";")
                for row in reader:
                    raw_title = (row.get("Title") or "").strip()
                    if not raw_title:
                        continue

                    q_val = (row.get("SJR Best Quartile") or "").strip().upper()
                    ptype = (row.get("Type") or "").strip().lower()
                    pub = (row.get("Publisher") or "").strip()
                    if not pub or pub.lower() in ("nan", "none"):
                        pub = (row.get("Publisher.1") or "").strip()
                    if pub.lower() in ("nan", "none"):
                        pub = ""

                    has_q = q_val in _VALID_QUARTILES
                    info = {
                        "title": raw_title,
                        "status": f"Scopus {q_val}" if has_q else "Scopus No-Q",
                        "quartile": q_val if has_q else None,
                        "type": ptype,
                        "publisher": pub,
                    }

                    clean_k = clean_journal_name(raw_title)
                    if clean_k and clean_k not in cache:
                        cache[clean_k] = info

                    token_k = _token_key_from_cleaned(clean_k)
                    if token_k and token_k not in cache:
                        cache[token_k] = info

            SCIMAGO_CACHE = cache
            SCIMAGO_LOADED = True
            SCIMAGO_ACTIVE_PATH = target_path
            lookup_scimago.cache_clear()
        except Exception as err:
            print(f"Peringatan saat memuat SCImagoJR database ({target_path}): {err}")

    return SCIMAGO_CACHE


@functools.lru_cache(maxsize=4096)
def lookup_scimago(venue_name: str) -> Optional[Dict[str, Any]]:
    """Mencari akreditasi Scopus jurnal/prosiding di database SCImagoJR (dengan LRU cache)."""
    if not venue_name or str(venue_name).strip() in ("-", ""):
        return None

    if not SCIMAGO_LOADED:
        load_scimago_database()

    if not SCIMAGO_CACHE:
        return None

    c_name = clean_journal_name(venue_name)
    if c_name in SCIMAGO_CACHE:
        return SCIMAGO_CACHE[c_name]

    t_name = _token_key_from_cleaned(c_name)
    if t_name in SCIMAGO_CACHE:
        return SCIMAGO_CACHE[t_name]

    for sep in (":", "-", "–", ","):
        if sep in venue_name:
            part = venue_name.split(sep, 1)[0]
            cp = clean_journal_name(part)
            if cp in SCIMAGO_CACHE:
                return SCIMAGO_CACHE[cp]
            tp = _token_key_from_cleaned(cp)
            if tp in SCIMAGO_CACHE:
                return SCIMAGO_CACHE[tp]

    return None


# ==============================================================================
# 3. FORMATTING TANGGAL, PARSING PENULIS & DOI
# ==============================================================================

MONTH_MAP = {
    "jan": "01", "januari": "01", "january": "01",
    "feb": "02", "februari": "02", "february": "02",
    "mar": "03", "maret": "03", "march": "03",
    "apr": "04", "april": "04",
    "mei": "05", "may": "05",
    "jun": "06", "juni": "06", "june": "06",
    "jul": "07", "juli": "07", "july": "07",
    "agu": "08", "agust": "08", "agustus": "08", "aug": "08", "august": "08",
    "sep": "09", "sept": "09", "september": "09",
    "okt": "10", "oktober": "10", "oct": "10", "october": "10",
    "nov": "11", "november": "11",
    "des": "12", "desember": "12", "dec": "12", "december": "12",
}

_RE_MONTH = re.compile(
    r"\b(" + "|".join(sorted(MONTH_MAP.keys(), key=len, reverse=True)) + r")\b",
    re.IGNORECASE,
)

_FIRST_NAME_TITLES = frozenset({
    "prof", "prof.", "dr", "dr.", "ir", "ir.", "drs", "drs.", "dra", "dra.",
    "h.", "hj.", "mr.", "ms.", "mrs.", "ph.d", "phd", "m.sc", "msc", "st", "st.", "m.kom", "m.ti",
})

_KNOWN_ACADEMIC_TITLES = {
    "dr": "Dr.", "dr.": "Dr.", "prof": "Prof.", "prof.": "Prof.",
    "ir": "Ir.", "ir.": "Ir.", "drs": "Drs.", "drs.": "Drs.",
    "dra": "Dra.", "dra.": "Dra.", "ph.d": "Ph.D.", "phd": "Ph.D.",
    "ph.d.": "Ph.D.", "m.sc": "M.Sc.", "msc": "M.Sc.", "m.sc.": "M.Sc.",
    "b.sc": "B.Sc.", "bsc": "B.Sc.", "m.pd": "M.Pd.", "mpd": "M.Pd.",
    "m.pd.": "M.Pd.", "s.pd": "S.Pd.", "spd": "S.Pd.", "s.pd.": "S.Pd.",
    "m.kom": "M.Kom.", "mkom": "M.Kom.", "m.kom.": "M.Kom.",
    "s.kom": "S.Kom.", "skom": "S.Kom.", "s.kom.": "S.Kom.",
    "m.t": "M.T.", "mt": "M.T.", "m.t.": "M.T.", "s.t": "S.T.",
    "st": "S.T.", "s.t.": "S.T.", "s.si": "S.Si.", "ssi": "S.Si.",
    "s.si.": "S.Si.", "m.si": "M.Si.", "msi": "M.Si.", "m.si.": "M.Si.",
    "s.e": "S.E.", "se": "S.E.", "s.e.": "S.E.", "m.m": "M.M.",
    "mm": "M.M.", "m.m.": "M.M.", "s.h": "S.H.", "sh": "S.H.",
    "s.h.": "S.H.", "m.h": "M.H.", "mh": "M.H.", "m.h.": "M.H.",
    "s.sos": "S.Sos.", "s.sos.": "S.Sos.", "m.sos": "M.Sos.", "m.sos.": "M.Sos.",
    "s.ked": "S.Ked.", "m.kes": "M.Kes.", "h.": "H.", "hj.": "Hj.",
}

_ACADEMIC_TITLE_TOKENS = frozenset({
    "prof", "dr", "ir", "drs", "dra", "phd", "msc", "bsc", "st", "mt",
    "skom", "mkom", "mti", "msi", "ssi", "spd", "mpd", "sked", "drg",
    "apt", "sh", "mh", "se", "me", "dea", "kh", "h", "hj", "mr", "ms", "mrs",
})


def format_to_dd_mm_yyyy(raw_date: Any, fallback_year: Optional[Any] = None) -> str:
    """Mengubah format tanggal publikasi menjadi format konsisten DD/MM/YYYY."""
    s = "" if (raw_date is None or pd.isna(raw_date)) else str(raw_date).strip()

    if not s or s in ("-", "nan", "None"):
        fb = str(fallback_year).strip() if fallback_year else ""
        return f"01/01/{fb}" if _RE_YEAR_4.match(fb) else "-"

    if _RE_DD_MM_YYYY.match(s):
        return s

    m_ymd = _RE_YMD.match(s)
    if m_ymd:
        y, m, d = m_ymd.groups()
        return f"{int(d):02d}/{int(m):02d}/{y}"

    m_dmy = _RE_DMY.match(s)
    if m_dmy:
        d, m, y = m_dmy.groups()
        return f"{int(d):02d}/{int(m):02d}/{y}"

    m_ym = _RE_YM.match(s)
    if m_ym:
        y, m = m_ym.groups()
        return f"01/{int(m):02d}/{y}"

    m_y = _RE_Y_ONLY.match(s)
    if m_y:
        return f"01/01/{m_y.group(1)}"

    m_yr = _RE_YEAR_BOUNDARY.search(s)
    y = m_yr.group(1) if m_yr else (str(fallback_year).strip() if fallback_year else None)

    m_month = _RE_MONTH.search(s)
    found_m = MONTH_MAP[m_month.group(1).lower()] if m_month else None

    found_d = "01"
    if found_m:
        rem = re.sub(rf"\b({re.escape(y)})\b", " ", s) if y else s
        rem = _RE_ALPHA_STRIP.sub(" ", rem)
        valid_days = [c for c in _RE_DAY_CANDIDATE.findall(rem) if c not in ("0", "00")]
        if valid_days:
            found_d = f"{int(valid_days[0]):02d}"

    if y and found_m:
        return f"{found_d}/{found_m}/{y}"
    if y and _RE_YEAR_4.match(str(y)):
        return f"01/01/{y}"
    return s


def extract_first_name(full_name: str) -> str:
    """Mengekstrak nama depan penulis tanpa gelar akademik."""
    if not full_name:
        return ""
    cleaned = _RE_BIDI.sub("", str(full_name)).strip()
    cleaned = _RE_EDGE_NON_WORD.sub("", cleaned)
    words = cleaned.split()
    for w in words:
        clean_w = _RE_NON_ALNUM_ID.sub("", w).replace("-", "").replace("_", "")
        if clean_w and clean_w.lower() not in _FIRST_NAME_TITLES:
            return clean_w
    return words[0] if words else ""


def standardize_author_name(name: str) -> str:
    """Standarisasi penulisan nama profil author/dosen menjadi Title Case yang rapi."""
    if not name or not str(name).strip():
        return "-"
    raw = _RE_MULTI_SPACE.sub(" ", _RE_BIDI.sub("", str(name)).strip())
    if not raw:
        return "-"

    standardized_words: List[str] = []
    for w in raw.split(" "):
        if not w:
            continue
        prefix, suffix = "", ""
        m_start = _RE_LEAD_NON_ALNUM.match(w)
        if m_start:
            prefix = m_start.group(1)
            w = w[len(prefix):]
        m_end = _RE_TRAIL_NON_ALNUM.search(w)
        if m_end:
            suffix = m_end.group(1)
            w = w[:-len(suffix)]

        if not w:
            standardized_words.append(prefix + suffix)
            continue

        w_lower = w.lower()
        if w_lower in _KNOWN_ACADEMIC_TITLES:
            title_formatted = _KNOWN_ACADEMIC_TITLES[w_lower]
            if title_formatted.endswith(".") and suffix.startswith("."):
                suffix = suffix[1:]
            standardized_words.append(prefix + title_formatted + suffix)
            continue

        for sep in (".", "-", "'"):
            if sep in w:
                clean_w = sep.join(p.capitalize() for p in w.split(sep))
                break
        else:
            clean_w = w.capitalize()

        standardized_words.append(prefix + clean_w + suffix)

    result = " ".join(standardized_words).strip()
    return result or "-"


_RE_LEADING_HONORIFIC = re.compile(
    r"^(?:prof|dr|drs|dra|ir|k\.?h|hj|h|drg|ns|apt|tgk|ust|rm|mr|mrs|ms)\.?\s+",
    re.IGNORECASE,
)
_RE_TRAILING_DEGREE_TOKEN = re.compile(
    r"(?:^|\s)(?:"
    r"[smdb]\.[a-z]{1,5}(?:\.[a-z]{1,4})*|"
    r"ph\.?d\.?|ed\.?d\.?|sp\.?[a-z]{1,4}|"
    r"m\.?(?:pd|akt|ak|kom|si|sc|eng|ag|kes|kep|kn|th|hum|psi|sos|fil|farm|med|arch|ba|pa|tr)\.?|"
    r"s\.?(?:pd|ak|akt|kom|si|sc|ag|kes|kep|psi|sos|hum|th|fil|farm|ked|gz|tp|pt|pi|ik|hut|st|tr)\.?|"
    r"se|mm|sh|mh|mt|st|ma|ms|msc|med|meng|mba|mpa|mph|lc|ak|akt|ca|cpa|bkp|cpma|cfa|apt|ns"
    r")\.?$",
    re.IGNORECASE,
)


def clean_author_name_for_search(raw_name: str) -> str:
    """
    Membersihkan nama dosen dari gelar depan (Prof., Dr., H., Ir., dsb.),
    gelar belakang (, M.AKT, , M.Pd, S.Pd.I., Ph.D., dsb.), dan baris baru/spasi ganda
    agar optimal untuk pencarian profil di Google Scholar.
    """
    if not raw_name:
        return ""
    s = _RE_BIDI.sub("", str(raw_name))
    # Rapikan baris baru (sering muncul dari sel Excel yang di-wrap) & spasi sebelum koma
    s = _RE_MULTI_SPACE.sub(" ", s).strip()
    s = re.sub(r"\s+,", ",", s)

    # Hapus gelar belakang setelah koma pertama (pola standar penulisan nama dosen Indonesia)
    if "," in s:
        before_comma, after_comma = s.split(",", 1)
        after_clean = after_comma.strip()
        # Pastikan bagian setelah koma memang gelar (mengandung titik, huruf kapital pendek, atau akhiran gelar)
        after_tokens = [t.strip(".,; ") for t in re.split(r"[\s,]+", after_clean) if t.strip(".,; ")]
        looks_like_degree = (
            not after_tokens
            or "." in after_clean
            or all(len(t) <= 5 for t in after_tokens)
            or bool(_RE_TRAILING_DEGREE_TOKEN.search(after_clean))
        )
        if before_comma.strip() and looks_like_degree:
            s = before_comma.strip()

    # Hapus gelar depan berulang (misal: "Prof. Dr. H. ...")
    while True:
        new_s = _RE_LEADING_HONORIFIC.sub("", s, count=1).strip()
        if new_s == s or not new_s:
            break
        s = new_s

    # Hapus gelar belakang tanpa koma berulang (misal: "Hilya Tsabita M.Pd")
    while True:
        new_s = _RE_TRAILING_DEGREE_TOKEN.sub("", s).strip(" ,.;-")
        if new_s == s or len(new_s) < 3:
            break
        s = new_s

    return _RE_MULTI_SPACE.sub(" ", s).strip(" ,.;-")


def clean_doi(doi_str: str) -> str:
    """Membersihkan format DOI dan memastikan representasi standar URL https://doi.org/10.xxxx/..."""
    if not doi_str:
        return "-"
    cleaned = _RE_DOI_PREFIX.sub("", str(doi_str).strip())
    m = _RE_DOI_CORE.search(cleaned)
    if m:
        doi = _RE_DOI_TRAILING.sub("", m.group(1))
        return f"https://doi.org/{doi}"
    return "-"


def calculate_title_similarity(title_a: str, title_b: str) -> float:
    """Menghitung rasio kemiripan (0.0 s.d 1.0) antara dua judul publikasi."""
    na = normalize_title_for_matching(title_a)
    nb = normalize_title_for_matching(title_b)
    if not na or not nb:
        return 0.0
    return SequenceMatcher(None, na, nb).ratio()


_crossref_session = requests.Session()
_crossref_session.headers.update({
    "User-Agent": "PublikasiDosenScraper/1.0 (mailto:scholar_scraper@dosen.ac.id)"
})
CROSSREF_DOI_CACHE: Dict[str, str] = {}


def lookup_crossref_doi(title: str, min_similarity: float = 0.95, timeout: float = 5.0) -> str:
    """
    Mencari DOI resmi artikel ilmiah via Crossref REST API (dengan connection pooling & cache).
    Hanya mengembalikan DOI jika kemiripan judul >= min_similarity.
    """
    title_clean = str(title or "").strip()
    if len(title_clean) < 5:
        return "-"

    cache_key = normalize_title_for_matching(title_clean)
    if cache_key in CROSSREF_DOI_CACHE:
        return CROSSREF_DOI_CACHE[cache_key]

    result = "-"
    try:
        url = f"https://api.crossref.org/works?query.title={requests.utils.quote(title_clean)}&rows=3"
        resp = _crossref_session.get(url, timeout=timeout)
        if resp.status_code == 200:
            items = resp.json().get("message", {}).get("items", [])
            for item in items:
                cr_titles = item.get("title") or []
                if not cr_titles:
                    continue
                if calculate_title_similarity(title_clean, cr_titles[0]) >= min_similarity:
                    cleaned = clean_doi(item.get("DOI", ""))
                    if cleaned != "-":
                        result = cleaned
                        break
    except Exception:
        pass

    CROSSREF_DOI_CACHE[cache_key] = result
    return result


def extract_doi(
    fields_dict: Optional[Dict[str, str]] = None,
    soup: Any = None,
    raw_html: str = "",
    title: str = "",
) -> str:
    """Mengekstrak nomor DOI artikel dari metadata Google Scholar atau via Crossref REST API."""
    if fields_dict:
        for k, v in fields_dict.items():
            if "doi" in k.lower():
                cleaned = clean_doi(v)
                if cleaned != "-":
                    return cleaned
        for v in fields_dict.values():
            if v and "10." in v:
                cleaned = clean_doi(v)
                if cleaned != "-":
                    return cleaned

    if soup:
        for a_tag in soup.find_all("a", href=True):
            href = a_tag["href"]
            if "doi.org/10." in href or "dx.doi.org/10." in href or "/doi/10." in href:
                cleaned = clean_doi(href)
                if cleaned != "-":
                    return cleaned

    if raw_html and "10." in raw_html:
        m = _RE_DOI_RAW_HTML.search(raw_html)
        if m:
            cleaned = clean_doi(m.group(1))
            if cleaned != "-":
                return cleaned

    if title:
        return lookup_crossref_doi(title=title, min_similarity=0.95)

    return "-"


def extract_name_tokens(text: str) -> List[str]:
    """Ekstrak token alfabet nama tanpa gelar akademis umum."""
    normalized = _RE_PAREN.sub("", text.lower())
    return [w for w in _RE_ALPHA_WORDS.findall(normalized) if w not in _ACADEMIC_TITLE_TOKENS]


def is_same_author(candidate_str: str, profile_name_str: str) -> bool:
    """Mengecek apakah nama kandidat di artikel merujuk pada pemilik profil."""
    if not candidate_str or not profile_name_str:
        return False

    cand_tokens = extract_name_tokens(candidate_str)
    prof_tokens = extract_name_tokens(profile_name_str)

    if not cand_tokens or not prof_tokens:
        return False

    if cand_tokens == prof_tokens or sorted(cand_tokens) == sorted(prof_tokens):
        return True

    if len(prof_tokens) == 1:
        return prof_tokens[0] in cand_tokens

    prof_first, prof_last = prof_tokens[0], prof_tokens[-1]
    prof_initials_str = "".join(t[0] for t in prof_tokens)
    valid_initials = {
        prof_initials_str,
        prof_initials_str[:2],
        prof_first[0] + prof_last[0],
        prof_first[0],
        prof_last[0] + prof_first[0],
        prof_last[0],
    }

    has_last = prof_last in cand_tokens
    has_first = prof_first in cand_tokens

    if has_first and has_last:
        return True

    if has_last:
        others = [t for t in cand_tokens if t != prof_last]
        if not others or prof_first in others:
            return True
        combined = "".join(t[0] for t in others)
        if combined in valid_initials or any(t in valid_initials for t in others):
            return True

    if has_first:
        others = [t for t in cand_tokens if t != prof_first]
        if not others:
            return True
        combined = "".join(t[0] for t in others)
        if combined in valid_initials or any(t in valid_initials for t in others):
            return True

    return False


def determine_author_status(profile_author_name: str, authors_str: str) -> str:
    """Menentukan apakah profil author berperan sebagai Penulis Pertama atau Penulis Anggota."""
    if not authors_str or authors_str.strip() in ("-", ""):
        return "Penulis Pertama"
    first_author = next((a.strip() for a in authors_str.split(",") if a.strip()), "")
    if not first_author or is_same_author(first_author, profile_author_name):
        return "Penulis Pertama"
    return "Penulis Anggota"


# ==============================================================================
# 4. KLASIFIKASI JENIS JURNAL & AKREDITASI
# ==============================================================================

_INTL_PUBLISHERS = (
    "ieee", "institute of electrical and electronics engineers",
    "elsevier", "springer", "acm", "wiley", "nature publishing",
    "taylor & francis", "sage", "hindawi", "mdpi", "emerald", "oxford university",
    "cambridge university", "frontiers", "aip", "iop", "sciencedirect", "plos",
    "world scientific", "degruyter", "inderscience", "bentham", "aaas",
)

_JOURNAL_INDICATORS = (
    "jurnal", "journal", "berkala", "bulletin", "buletin", "warta",
    "conference", "proceedings", "prosiding", "symposium", "seminar",
    "workshop", "trans.", "transactions", "letters",
)

_BOOK_VENUE_KEYWORDS = ("buku ajar", "buku referensi", "buku teks", "monograf")

_BOOK_PUBLISHER_KEYWORDS = (
    "cv.", "cv ", "pt.", "pt ", "ud.", "penerbit", "pustaka", "percetakan", "deepublish",
    "erlangga", "gramedia", "getpress", "cendekia muslim", "imtiyaz",
    "mediakita", "mizan", "prenada", "prenadamedia", "rajawali pers",
    "rajagrafindo", "raja grafindo", "salemba", "bumi aksara", "sinar grafika",
    "alumni", "rekayasa sains", "kanisius", "andi offset", "widina",
    "lakeisha", "tahta media", "bintang surya madani", "media akademia",
    "ahlimedia", "eureka media", "literasi nusantara", "insan cendekia",
    "samudra biru", "kencana", "alfabeta", "graha ilmu", "zahir publishing",
    "kita menulis", "bintang pustaka",
)

_INTL_VENUE_KEYWORDS = (
    "international", "ieee", "acm", "springer", "elsevier", "wiley", "nature",
    "taylor & francis", "sage", "hindawi", "mdpi", "emerald",
    "conference", "proceedings", "symposium", "trans.", "transactions",
    "letters", "journal of", "bulletin of", "annals of", "advances in",
    "frontiers in", "applied", "computational", "electronic", "communications",
    "sensors", "materials",
)

_NASIONAL_VENUE_KEYWORDS = (
    "jurnal", "berkala", "warta", "prosiding seminar nasional", "seminar nasional",
    "indonesia", "ilmiah", "teknik", "pendidikan", "rekayasa", "komputasi",
    "saintek", "teknologi", "informatika", "penelitian", "masyarakat", "kemendikbud",
)

_ENGLISH_HINT_WORDS = frozenset(
    {"the", "and", "for", "in", "on", "with", "systems", "research", "studies"}
)

_NON_JOURNAL_INDICATORS = (
    "buku", "book", "monograf", "skripsi", "tesis", "disertasi", "thesis",
    "dissertation", "prosiding", "proceeding", "conference", "seminar",
    "symposium", "workshop", "repository", "laporan penelitian",
)

_CONF_KEYWORDS = (
    "conference", "proceedings", "prosiding", "symposium", "seminar",
    "workshop", "kongres", "kolokium", "annual meeting", "icts", "isitia",
    "snati", "semnas", "sntki", "semnastek", "pertemuan ilmiah",
)

_PROCEEDINGS_SCOPUS_KWS = (
    "ieee", "acm", "springer", "iop", "aip", "scopus", "icts", "isitia", "elsevier"
)


def is_international_publisher(publisher: str) -> bool:
    """Mengecek apakah penerbit adalah publisher internasional bereputasi."""
    if not publisher or str(publisher).strip() in ("-", ""):
        return False
    p_lower = str(publisher).lower().strip()
    return any(p in p_lower for p in _INTL_PUBLISHERS)


def detect_is_book(
    title: str = "",
    venue_name: str = "",
    publisher: str = "",
    fields_dict: Optional[Dict[str, str]] = None,
) -> bool:
    """Mendeteksi secara cerdas apakah sebuah publikasi bertipe Buku atau Bab Buku."""
    fields = fields_dict or {}
    if any(k in fields for k in ("book", "buku", "isbn")):
        return True

    t = str(title or "").strip()
    if _RE_BOOK_CHAPTER.search(t):
        return True

    v_lower = str(venue_name or "").strip().lower()
    if (
        "journal" in fields
        or "jurnal" in fields
        or "conference" in fields
        or "konferensi" in fields
        or any(ji in v_lower for ji in _JOURNAL_INDICATORS)
    ):
        return False

    t_lower = t.lower()
    if any(pat.search(t_lower) for pat in _RE_BOOK_TITLE_PATTERNS):
        return True

    if any(bk in v_lower for bk in _BOOK_VENUE_KEYWORDS):
        return True

    desc = str(fields.get("description") or fields.get("deskripsi") or "").strip().lower()
    if desc and any(pat.search(desc) for pat in _RE_BOOK_DESC_PATTERNS):
        return True

    p_lower = str(publisher or "").strip().lower()
    return any(k in p_lower for k in _BOOK_PUBLISHER_KEYWORDS) or any(
        k in v_lower for k in _BOOK_PUBLISHER_KEYWORDS
    )


def determine_journal_type(
    venue_name: str,
    publisher: str = "",
    indexation: str = "",
    is_book: bool = False,
    title: str = "",
) -> str:
    """Menentukan jenis publikasi (Internasional vs Nasional vs Buku)."""
    if is_book or indexation == "Buku" or detect_is_book(title=title, venue_name=venue_name, publisher=publisher):
        return "Buku"

    if is_international_publisher(publisher):
        return "Internasional"

    if venue_name and lookup_scimago(venue_name):
        return "Internasional"

    if indexation:
        idx_lower = str(indexation).lower()
        if any(sc in idx_lower for sc in ("scopus", "wos", "web of science", "prosiding internasional")):
            return "Internasional"
        if "sinta" in idx_lower:
            return "Nasional"

    if not venue_name or venue_name.strip() in ("-", ""):
        return "Nasional"

    v = str(venue_name).lower()
    has_intl = any(k in v for k in _INTL_VENUE_KEYWORDS)
    has_nas = any(k in v for k in _NASIONAL_VENUE_KEYWORDS)
    if has_intl and not has_nas:
        return "Internasional"
    if has_nas:
        return "Nasional"
    if any(w in _ENGLISH_HINT_WORDS for w in v.split()):
        return "Internasional"
    return "Nasional"


SINTA_CACHE: Dict[str, Optional[str]] = {}
_sinta_session = requests.Session()
_sinta_session.headers.update({"User-Agent": DEFAULT_USER_AGENT})


def _extract_sinta_candidates(text: str) -> List[str]:
    parts_paren = _RE_PAREN_CAPTURE.findall(text)
    outside_paren = _RE_PAREN.sub("", text).strip()
    parts_colon = [p.strip() for p in _RE_SINTA_SPLIT.split(text) if p.strip()]
    return [text, outside_paren] + parts_paren + parts_colon


def is_sinta_journal_match(venue_name: str, sinta_title: str) -> bool:
    """Memverifikasi secara ketat apakah nama jurnal di portal SINTA cocok dengan venue artikel."""
    if not venue_name or not sinta_title:
        return False

    v_norm = normalize_title_for_matching(venue_name)
    s_norm = normalize_title_for_matching(sinta_title)
    if not v_norm or not s_norm:
        return False
    if v_norm == s_norm:
        return True

    candidates_s = [
        sn for sc in _extract_sinta_candidates(sinta_title)
        for sn in (normalize_title_for_matching(sc),)
        if len(sn) >= 3
    ]
    candidates_v = [
        vn for vc in _extract_sinta_candidates(venue_name)
        for vn in (normalize_title_for_matching(vc),)
        if len(vn) >= 3
    ]

    for vn in candidates_v:
        v_no_j = _RE_SINTA_JOURNAL_PREFIX.sub("", vn)
        for sn in candidates_s:
            if vn == sn:
                return True
            s_no_j = _RE_SINTA_JOURNAL_PREFIX.sub("", sn)
            if v_no_j and s_no_j and v_no_j == s_no_j:
                return True

    def clean_tokens(text: str) -> List[str]:
        clean = _RE_SINTA_STOPWORDS.sub(" ", _RE_NON_ALNUM_SPACE.sub(" ", text.lower()))
        return [w for w in clean.split() if len(w) >= 2]

    v_toks = clean_tokens(venue_name)
    s_toks = clean_tokens(sinta_title)

    if len(v_toks) >= 2 and len(s_toks) >= 2:
        def token_match(vt: str, st: str) -> bool:
            return vt == st or (len(vt) >= 3 and len(st) >= 3 and (vt.startswith(st) or st.startswith(vt)))

        matched_v = sum(1 for vt in v_toks if any(token_match(vt, st) for st in s_toks))
        matched_s = sum(1 for st in s_toks if any(token_match(st, vt) for vt in v_toks))
        if (matched_v / len(v_toks)) >= 0.75 and (matched_s / len(s_toks)) >= 0.60:
            return True

    return False


def lookup_sinta_accreditation(venue_name: str, title: str = "") -> Optional[str]:
    """Melakukan pencarian akreditasi jurnal nasional resmi (SINTA 1-6) di portal SINTA."""
    if not venue_name or venue_name.strip() in ("-", ""):
        return None

    v_lower = venue_name.lower().strip()
    if detect_is_book(title=title, venue_name=venue_name):
        return None
    if any(ind in v_lower for ind in _NON_JOURNAL_INDICATORS):
        return None

    if v_lower in SINTA_CACHE:
        return SINTA_CACHE[v_lower]

    candidates: List[str] = []

    if ":" in venue_name:
        col_clean = _RE_SINTA_NON_WORD.sub("", venue_name.split(":", 1)[0].strip()).strip()
        if len(col_clean) >= 3 and col_clean.lower() not in ("jurnal", "journal"):
            candidates.append(col_clean)

    m_paren = _RE_SINTA_ACRONYM.match(venue_name)
    if m_paren:
        acr = m_paren.group(1).strip()
        if len(acr) >= 3 and acr.lower() not in ("jurnal", "journal"):
            candidates.append(acr)

    no_par = _RE_VOL_TAIL.sub("", _RE_PAREN.sub("", venue_name))
    full_clean = " ".join(_RE_SINTA_PUNCT.sub(" ", no_par).split())
    if full_clean and full_clean not in candidates:
        candidates.append(full_clean)

    for ip in _RE_PAREN_CAPTURE.findall(venue_name):
        ip_clean = " ".join(_RE_SINTA_NON_WORD.sub("", ip).split())
        if len(ip_clean) >= 4 and ip_clean not in candidates and ip_clean.lower() not in ("jurnal", "journal"):
            candidates.append(ip_clean)

    words = full_clean.split()
    if (
        words
        and len(words[0]) >= 4
        and words[0].lower() not in ("jurnal", "journal", "berkala", "warta", "the", "indonesian", "international")
        and words[0] not in candidates
    ):
        candidates.append(words[0])

    skip_queries = frozenset({"jurnal", "journal", "indonesian journal", "jurnal pendidikan"})
    for q in candidates:
        q_norm = q.lower().strip()
        if len(q_norm) < 3 or q_norm in skip_queries:
            continue
        try:
            url = f"https://sinta.kemdiktisaintek.go.id/journals?q={requests.utils.quote(q)}"
            resp = _sinta_session.get(url, timeout=5)
            if resp.status_code != 200:
                continue
            soup = BeautifulSoup(resp.text, "html.parser")
            links = soup.find_all("a", href=lambda h: h and "/journals/profile/" in h)
            for link in links[:5]:
                if not is_sinta_journal_match(venue_name, link.text.strip()):
                    continue
                card = link.find_parent("div", class_="col-md") or link.find_parent("div", class_="row")
                if not card:
                    continue
                accred = card.find("span", class_=lambda c: c and "accredited" in c)
                if accred:
                    m = _RE_SINTA_SCORE.search(accred.text)
                    if m:
                        res = f"SINTA {m.group(1)}"
                        SINTA_CACHE[v_lower] = res
                        return res
                m2 = _RE_SINTA_SCORE_FALLBACK.search(card.text)
                if m2:
                    res = f"SINTA {m2.group(1)[1]}"
                    SINTA_CACHE[v_lower] = res
                    return res
        except Exception:
            pass

    SINTA_CACHE[v_lower] = None
    return None


def determine_indexation(
    venue_name: str,
    journal_type: str = "",
    publisher: str = "",
    title: str = "",
    is_book: bool = False,
) -> str:
    """Menentukan tingkat indeksasi artikel (Scopus Q1-Q4, SINTA 1-6, Prosiding, Buku, atau Nasional)."""
    if is_book or journal_type == "Buku" or detect_is_book(title=title, venue_name=venue_name, publisher=publisher):
        return "Buku"

    sjr_match = lookup_scimago(venue_name)
    if sjr_match and sjr_match.get("status"):
        return sjr_match["status"]

    v = str(venue_name or "").lower()
    p = str(publisher or "").lower()

    is_intl = is_international_publisher(publisher) or any(sc in v for sc in ("ieee", "acm", "springer", "elsevier"))
    is_proceedings = any(
        pr in v
        for pr in ("conference", "proceedings", "symposium", "seminar", "prosiding", "workshop", "icts", "isitia", "ieee", "acm")
    )

    if is_intl:
        return "Scopus No-Q" if is_proceedings else "Scopus / WoS"

    if is_proceedings:
        if any(sc in v or sc in p for sc in _PROCEEDINGS_SCOPUS_KWS):
            return "Scopus No-Q"
        return "Prosiding Internasional" if journal_type == "Internasional" else "-"

    if venue_name and str(venue_name).strip() not in ("-", ""):
        sinta_status = lookup_sinta_accreditation(venue_name, title=title)
        if sinta_status:
            return sinta_status

    return "Internasional" if journal_type == "Internasional" else "-"


def detect_is_patent(
    title: str = "",
    venue_name: str = "",
    publisher: str = "",
    fields_dict: Optional[Dict[str, str]] = None,
) -> bool:
    """Mendeteksi apakah artikel merupakan Paten atau Hak Kekayaan Intelektual."""
    fields = fields_dict or {}
    if any(k in fields for k in ("patent", "paten", "patent office", "nomor paten", "patent number")):
        return True

    v = str(venue_name or "").lower()
    p = str(publisher or "").lower()
    if any(pat.search(v) or pat.search(p) for pat in _RE_PATENT_PATTERNS):
        return True

    desc = str(fields.get("description") or fields.get("deskripsi") or "").lower()
    if desc and any(pat.search(desc) for pat in _RE_PATENT_DESC_PATTERNS):
        return True

    t = str(title or "").lower()
    return any(pat.search(t) for pat in _RE_PATENT_TITLE_PATTERNS)


PUBLICATION_CATEGORIES = [
    "Jurnal Nasional",
    "Jurnal Nasional Terakreditasi (Sinta)",
    "Jurnal Internasional",
    "Jurnal Internasional Bereputasi (Scopus)",
    "Seminar Nasional",
    "Seminar Internasional",
    "Buku",
    "Paten",
]


def classify_publication_category(row: Dict[str, Any]) -> str:
    """Mengklasifikasikan artikel/publikasi ke dalam 8 kategori baku standar akreditasi."""
    title = str(row.get("Judul Publikasi") or row.get("Judul") or "").strip()
    venue = str(row.get("Nama Jurnal / Prosiding") or row.get("Venue") or "").strip()
    j_type = str(row.get("Jenis Jurnal") or "").strip()
    idx = str(row.get("Terindeks") or "").strip()
    pub = str(row.get("Publisher") or "").strip()

    v_lower = venue.lower()
    i_lower = idx.lower()

    if detect_is_patent(title=title, venue_name=venue, publisher=pub):
        return "Paten"

    if j_type == "Buku" or idx == "Buku" or "buku" in i_lower:
        return "Buku"
    if detect_is_book(title=title, venue_name=venue, publisher=pub):
        return "Buku"

    is_conf = (
        any(k in v_lower for k in _CONF_KEYWORDS)
        or "prosiding" in i_lower
        or "no-q" in i_lower
        or "no-q" in v_lower
    )

    if is_conf:
        is_intl_conf = (
            "internasional" in i_lower
            or "scopus" in i_lower
            or j_type == "Internasional"
            or any(k in v_lower for k in ("international", "ieee", "acm", "springer", "iop", "aip", "elsevier"))
            or is_international_publisher(pub)
        )
        is_explicit_national = (
            "seminar nasional" in v_lower
            or "prosiding nasional" in v_lower
            or "semnas" in v_lower
            or "nasional" in i_lower
        )
        return "Seminar Internasional" if (is_intl_conf and not is_explicit_national) else "Seminar Nasional"

    if "sinta" in i_lower:
        return "Jurnal Nasional Terakreditasi (Sinta)"

    if any(q in i_lower for q in ("scopus", "q1", "q2", "q3", "q4", "wos", "web of science")):
        return "Jurnal Internasional Bereputasi (Scopus)"

    if j_type == "Internasional" or "internasional" in i_lower:
        return "Jurnal Internasional"

    return "Jurnal Nasional"


# ==============================================================================
# 5. MESIN SCRAPER UTAMA (SELENIUM CORE)
# ==============================================================================

def extract_cites_id(href: str = "", soup: Any = None) -> str:
    """Mengekstrak parameter cluster ID sitasi ('cites=...') dari tautan atau halaman detail Google Scholar."""
    if href:
        m = _RE_CITES_ID.search(href)
        if m:
            return m.group(1)
    if soup is not None:
        for a_tag in soup.find_all("a", href=True):
            m = _RE_CITES_ID.search(a_tag["href"])
            if m:
                return m.group(1)
    return ""


def build_citation_proof_url(cites_id: str, start_year: int, end_year: int) -> str:
    """Menyusun URL bukti sitasi Google Scholar sesuai rentang tahun (as_ylo - as_yhi)."""
    if not cites_id:
        return "-"
    return (
        f"https://scholar.google.com/scholar?hl=id&as_sdt=2005"
        f"&cites={cites_id}&scipsc=&as_ylo={int(start_year)}&as_yhi={int(end_year)}"
    )


def _parse_profile_rows_html(html_text: str) -> List[Dict[str, Any]]:
    """Mengekstrak daftar publikasi dari HTML tabel profil Google Scholar dengan BeautifulSoup (sangat cepat)."""
    soup = BeautifulSoup(html_text, "html.parser")
    items: List[Dict[str, Any]] = []
    for r in soup.select("tr.gsc_a_tr"):
        title_elem = r.select_one("a.gsc_a_at")
        if not title_elem:
            continue
        title = title_elem.get_text(strip=True)
        href = title_elem.get("href") or title_elem.get("data-href") or ""
        if href.startswith("/"):
            href = "https://scholar.google.com" + href

        gray_divs = r.select("div.gs_gray")
        row_authors = gray_divs[0].get_text(strip=True) if len(gray_divs) > 0 else ""
        row_venue = gray_divs[1].get_text(strip=True) if len(gray_divs) > 1 else ""

        year_elem = r.select_one("span.gsc_a_h")
        pub_year = (year_elem.get_text(strip=True) or "-") if year_elem else "-"

        cites_elem = r.select_one("a.gsc_a_ac")
        cites_text = cites_elem.get_text(strip=True) if cites_elem else ""
        total_cites = int(cites_text) if cites_text.isdigit() else 0
        cites_href = cites_elem.get("href", "") if cites_elem else ""
        cites_id = extract_cites_id(cites_href)

        items.append({
            "title": title,
            "url": href,
            "year": pub_year,
            "total_cites": total_cites,
            "cites_id": cites_id,
            "row_authors": row_authors,
            "row_venue": row_venue,
        })
    return items


class GoogleScholarScraper:
    """Kelas otomasi browser Selenium untuk scraping profil & publikasi Google Scholar."""

    SAVE_INTERVAL = 5  # Tulis berkas Excel ke disk setiap N artikel (UI tetap real-time setiap artikel)

    def __init__(
        self,
        author_id: str,
        start_year: int = 2023,
        end_year: int = 2026,
        headless: bool = False,
        browser_mode: str = "auto",
        auto_minimize: Optional[bool] = None,
        min_delay: float = 1.5,
        max_delay: float = 3.0,
        max_pubs: Optional[int] = None,
        on_log=None,
        on_progress=None,
        on_status=None,
        on_captcha=None,
        on_data_updated=None,
        on_author_found=None,
        stop_check=None,
        pause_check=None,
        shared_driver: Optional[webdriver.Chrome] = None,
    ):
        self.author_id = extract_author_id(author_id)
        self.start_year = int(start_year)
        self.end_year = int(end_year)
        self.target_years = list(range(self.start_year, self.end_year + 1))
        self.browser_mode = browser_mode

        if browser_mode == "headless":
            self.headless = True
            self.auto_minimize = False
        elif browser_mode == "tampak":
            self.headless = False
            self.auto_minimize = False
        else:  # "auto"
            self.headless = bool(headless)
            self.auto_minimize = True if auto_minimize is None else bool(auto_minimize)

        self.min_delay = float(min_delay)
        self.max_delay = float(max_delay)
        self.max_pubs = int(max_pubs) if (max_pubs and int(max_pubs) > 0) else None

        self.on_log = on_log or (lambda msg: print(f"[LOG] {msg}"))
        self.on_progress = on_progress or (lambda cur, tot, title: None)
        self.on_status = on_status or (lambda status: None)
        self.on_captcha = on_captcha or (lambda active: None)
        self.on_data_updated = on_data_updated or (lambda recs: None)
        self.on_author_found = on_author_found or (lambda full, first, path: None)
        self.stop_check = stop_check or (lambda: False)
        self.pause_check = pause_check or (lambda: False)

        self.output_dir = OUTPUT_DIR
        os.makedirs(self.output_dir, exist_ok=True)

        self.author_name = self.author_id
        self.clean_first_name = self.author_id.lower()
        self.filename = f"{self.clean_first_name}_{self.start_year}_{self.end_year}.xlsx".lower()
        self.xlsx_file = os.path.join(self.output_dir, self.filename)

        self._owns_driver = shared_driver is None
        self.driver: Optional[webdriver.Chrome] = shared_driver
        self.records: List[Dict[str, Any]] = []
        self.processed_titles: Set[str] = set()
        self._dirty_records: bool = False

    def log(self, msg: str) -> None:
        self.on_log(msg)

    def is_stopped(self) -> bool:
        return bool(self.stop_check and self.stop_check())

    def is_paused(self) -> bool:
        return bool(self.pause_check and self.pause_check())

    def _wait_if_paused(self) -> bool:
        """Menahan eksekusi sementara jika pengguna menekan Jeda (Pause), mengembalikan False jika dihentikan."""
        if not self.is_paused():
            return not self.is_stopped()
        if self._dirty_records and self.records:
            self.save_data(force_disk=True)
        self.log("Proses dijeda (Pause). Progres sementara telah disimpan.")
        self.on_status("Dijeda (Pause) — klik Lanjutkan untuk meneruskan...")
        while self.is_paused():
            if self.is_stopped():
                return False
            time.sleep(0.2)
        if self.is_stopped():
            return False
        self.log("Proses dilanjutkan kembali...")
        self.on_status("Melanjutkan proses scraping...")
        return True

    def _interruptible_sleep(self, duration: float) -> bool:
        """Tidur dengan pengecekan status stop berkala setiap 0.1 detik agar responsif."""
        end_time = time.monotonic() + duration
        while True:
            if self.is_stopped():
                return False
            remaining = end_time - time.monotonic()
            if remaining <= 0:
                return True
            time.sleep(min(0.1, remaining))

    def save_data(self, force_disk: bool = True) -> None:
        """Menyimpan data ke berkas Excel (dan selalu menyinkronkan ke UI secara real-time)."""
        if not self.records:
            return
        if self.on_data_updated:
            self.on_data_updated(list(self.records))
        if not force_disk:
            self._dirty_records = True
            return
        try:
            os.makedirs(self.output_dir, exist_ok=True)
            df = order_publication_columns(pd.DataFrame(self.records), target_years=self.target_years)
            with pd.ExcelWriter(self.xlsx_file, engine="openpyxl") as writer:
                df.to_excel(writer, sheet_name="Sheet1", index=False)
                apply_hyperlinks_to_sheet(writer.sheets["Sheet1"])
            self._dirty_records = False
        except Exception as err:
            self.log(f"Peringatan: Gagal menyimpan berkas Excel: {err}")

    def load_checkpoint(self) -> None:
        """Mengecek berkas progres sebelumnya agar proses scraping bisa dilanjutkan (resume)."""
        candidates = (
            self.xlsx_file,
            os.path.join(self.output_dir, f"{self.clean_first_name}_{self.start_year}_{self.end_year}.xlsx".lower()),
            os.path.join(self.output_dir, f"{self.author_id}_{self.start_year}_{self.end_year}.xlsx".lower()),
            os.path.join(self.output_dir, f"scholar_{self.clean_first_name}_{self.start_year}_{self.end_year}.xlsx"),
            os.path.join(self.output_dir, f"scholar_{self.author_id}_{self.start_year}_{self.end_year}.xlsx"),
        )
        target_path = next((p for p in candidates if os.path.exists(p)), None)
        if not target_path:
            return

        try:
            existing_df = pd.read_excel(target_path)
            if "Publisher" not in existing_df.columns:
                existing_df["Publisher"] = "-"
            if "Profil Dosen" not in existing_df.columns:
                existing_df["Profil Dosen"] = self.author_name
            else:
                existing_df["Profil Dosen"] = existing_df["Profil Dosen"].apply(
                    lambda x: standardize_author_name(str(x)) if pd.notna(x) else self.author_name
                )
            if "DOI" not in existing_df.columns:
                existing_df["DOI"] = "-"
            if "Link Bukti Sitasi" not in existing_df.columns:
                existing_df["Link Bukti Sitasi"] = "-"

            self.records = existing_df.to_dict("records")
            for r in self.records:
                title_val = r.get("Judul Publikasi") or r.get("Judul")
                if title_val and pd.notna(title_val):
                    t_str = str(title_val).strip()
                    m_hl = _RE_HYPERLINK_FORMULA.match(t_str)
                    if m_hl:
                        t_str = m_hl.group(1).strip()
                    self.processed_titles.add(t_str.lower())
            self.log(f"Checkpoint aktif: {len(self.records)} publikasi termuat dari {os.path.basename(target_path)}.")
            if self.on_data_updated:
                self.on_data_updated(list(self.records))
        except Exception as err:
            self.log(f"Gagal membaca checkpoint ({err}). Memulai data baru.")

    def init_driver(self) -> None:
        """Menginisialisasi browser Chrome jika belum tersedia."""
        if self.driver is not None:
            return
        if self.headless:
            mode_str = "Headless (Tanpa Jendela)"
        elif self.auto_minimize:
            mode_str = "Latar Belakang (Muncul Otomatis Jika CAPTCHA)"
        else:
            mode_str = "Tampak"
        self.log(f"Mempersiapkan Chrome (Mode: {mode_str})...")
        self.driver = create_chrome_driver(headless=self.headless, auto_minimize=self.auto_minimize)
        self._owns_driver = True

    def wait_for_captcha_if_needed(self) -> None:
        """Mendeteksi apakah halaman Google Scholar menampilkan verifikasi robot CAPTCHA."""
        if not self.driver:
            return

        cur_url = self.driver.current_url.lower()
        src = self.driver.page_source.lower()
        is_captcha = (
            "sorry/index" in cur_url
            or "recaptcha" in cur_url
            or ("recaptcha" in src and "google.com" in cur_url)
        )

        if not is_captcha:
            self.on_captcha(False)
            return

        self.log("CAPTCHA terdeteksi di Google Scholar! Memunculkan jendela Chrome untuk verifikasi...")
        self.on_captcha(True)
        self.on_status("Verifikasi robot diperlukan! Silakan selesaikan di jendela Chrome yang muncul...")
        show_browser_window(self.driver)

        while not self.is_stopped():
            if not self._interruptible_sleep(2.0):
                break
            cur_url = self.driver.current_url.lower()
            src = self.driver.page_source.lower()
            if "sorry/index" not in cur_url and not ("recaptcha" in src and "google.com/sorry" in cur_url):
                self.log("CAPTCHA berhasil diverifikasi! Menyembunyikan kembali browser dan melanjutkan...")
                self.on_captcha(False)
                self.on_status("Melanjutkan proses...")
                if self.auto_minimize and not self.headless:
                    hide_browser_window(self.driver)
                self._interruptible_sleep(1.0)
                break

    def _build_article_record(
        self,
        title: str,
        authors_str: str,
        venue_name: str,
        publisher_name: str,
        pub_year: str,
        pub_date: str,
        vol_no_hal: str,
        pub_url: str,
        total_cites: int,
        cites_per_year: Dict[int, int],
        fields_dict: Optional[Dict[str, str]] = None,
        doi: str = "-",
        citation_proof_url: str = "-",
    ) -> Dict[str, Any]:
        """Menyusun dictionary baris metadata artikel secara konsisten."""
        author_status = determine_author_status(self.author_name, authors_str)
        is_book = detect_is_book(
            title=title,
            venue_name=venue_name,
            publisher=publisher_name,
            fields_dict=fields_dict,
        )

        if publisher_name in ("-", "") and not is_book:
            scimago_info = lookup_scimago(venue_name)
            if scimago_info and scimago_info.get("publisher"):
                publisher_name = scimago_info["publisher"]

        if is_book:
            journal_type = "Buku"
            indexation = "Buku"
        else:
            indexation = determine_indexation(
                venue_name, journal_type="", publisher=publisher_name, title=title, is_book=False
            )
            journal_type = determine_journal_type(
                venue_name, publisher=publisher_name, indexation=indexation, is_book=False, title=title
            )
            if journal_type == "Internasional" and indexation == "-":
                indexation = determine_indexation(
                    venue_name, journal_type="Internasional", publisher=publisher_name, title=title, is_book=False
                )

        total_range = sum(cites_per_year.get(yr, 0) for yr in self.target_years)

        pub_category = classify_publication_category({
            "Judul Publikasi": title,
            "Nama Jurnal / Prosiding": venue_name,
            "Jenis Jurnal": journal_type,
            "Terindeks": indexation,
            "Publisher": publisher_name,
        })

        record: Dict[str, Any] = {
            "No": len(self.records) + 1,
            "Profil Dosen": self.author_name,
            "Judul Publikasi": title,
            "Penulis (Authors)": authors_str,
            "Status Penulis": author_status,
            "Nama Jurnal / Prosiding": venue_name,
            "Publisher": publisher_name,
            "Jenis Jurnal": journal_type,
            "Terindeks": indexation,
            "Kategori Publikasi": pub_category,
            "Tanggal Terbit": pub_date,
            "Tahun": pub_year,
            "Vol/No/Hal": vol_no_hal,
        }
        for yr in self.target_years:
            record[f"Sitasi {yr}"] = cites_per_year.get(yr, 0)

        record["Total Sitasi Periode"] = total_range
        record["Total Sitasi (All)"] = total_cites
        record["Link Bukti Sitasi"] = citation_proof_url
        record["Link Artikel"] = pub_url
        record["DOI"] = doi
        return record

    def _paginate_remaining_publications(self, pub_items: List[Dict[str, Any]]) -> None:
        """Memuat halaman publikasi lanjutan via cstart menggunakan HTTP session ber-cookie Selenium."""
        self.log(f"Ditemukan {len(pub_items)} publikasi di halaman pertama. Memeriksa halaman lanjutan...")

        req_session = requests.Session()
        try:
            for cookie in self.driver.get_cookies():  # type: ignore[union-attr]
                req_session.cookies.set(cookie["name"], cookie["value"])
            ua = self.driver.execute_script("return navigator.userAgent;")  # type: ignore[union-attr]
            req_session.headers.update({
                "User-Agent": ua or DEFAULT_USER_AGENT,
                "Accept-Language": "en-US,en;q=0.9",
            })
        except Exception:
            pass

        cstart = len(pub_items)
        while not self.is_stopped():
            if self.max_pubs and len(pub_items) >= self.max_pubs:
                break

            self.on_status(f"Memuat daftar publikasi lanjutan ({cstart + 1}+)...")
            next_url = (
                f"https://scholar.google.com/citations?user={self.author_id}"
                f"&hl=en&sortby=pubdate&cstart={cstart}&pagesize=100"
            )

            batch_items: List[Dict[str, Any]] = []
            try:
                resp = req_session.get(next_url, timeout=15)
                if resp.status_code == 200:
                    batch_items = _parse_profile_rows_html(resp.text)
            except Exception as http_err:
                self.log(f"Paginasi HTTP ({http_err}), mencoba via browser...")
                try:
                    self.driver.get(next_url)  # type: ignore[union-attr]
                    self.wait_for_captcha_if_needed()
                    batch_items = _parse_profile_rows_html(self.driver.page_source)  # type: ignore[union-attr]
                except Exception as br_err:
                    self.log(f"Paginasi browser gagal: {br_err}")
                    break

            fetched_batch = len(batch_items)
            pub_items.extend(batch_items)
            self.log(f"Paginasi lanjutan (cstart={cstart}): berhasil membaca {fetched_batch} publikasi.")
            if fetched_batch < 100:
                break
            cstart += fetched_batch
            if not self._interruptible_sleep(0.8):
                break

    def run(self) -> List[Dict[str, Any]]:
        """Menjalankan seluruh alur kerja scraping profil Google Scholar dari awal hingga selesai."""
        self.init_driver()
        try:
            active_db_name = get_active_scimago_name()
            self.log(f"Menyiapkan database SCImagoJR ({active_db_name}) untuk deteksi Scopus Q1-Q4...")
            self.on_status(f"Memuat database SCImagoJR ({active_db_name})...")
            load_scimago_database()

            profile_url = (
                f"https://scholar.google.com/citations?user={self.author_id}"
                f"&hl=en&view_op=list_works&sortby=pubdate&pagesize=100"
            )
            self.log(f"Membuka profil author (Urut pubdate terbaru): {profile_url}")
            self.on_status("Memuat halaman profil author...")
            self.driver.get(profile_url)  # type: ignore[union-attr]
            self.wait_for_captcha_if_needed()

            if self.is_stopped():
                self.log("Proses dibatalkan sebelum memuat publikasi.")
                return self.records

            # Ekstrak Nama Author
            detected_name = ""
            try:
                detected_name = self.driver.find_element(By.ID, "gsc_prf_in").text.strip()  # type: ignore[union-attr]
            except Exception:
                pass

            if not detected_name and self.driver.title:  # type: ignore[union-attr]
                raw_title = self.driver.title  # type: ignore[union-attr]
                if "-" in raw_title:
                    detected_name = raw_title.split("-", 1)[0].strip()
                elif "Google" in raw_title:
                    detected_name = raw_title.replace("Google Scholar", "").replace("Google Cendekia", "").strip()

            self.author_name = standardize_author_name(detected_name) if detected_name else self.author_id
            first = extract_first_name(self.author_name)
            self.clean_first_name = _RE_NON_ALNUM_ID.sub("", first).lower() if first else self.author_id.lower()
            if not self.clean_first_name:
                self.clean_first_name = self.author_id.lower()

            self.filename = f"{self.clean_first_name}_{self.start_year}_{self.end_year}.xlsx".lower()
            self.xlsx_file = os.path.join(self.output_dir, self.filename)

            self.log(f"Author: {self.author_name} (Nama File: {self.filename})")
            self.on_author_found(self.author_name, self.clean_first_name, self.xlsx_file)

            self.load_checkpoint()

            WebDriverWait(self.driver, 15).until(
                EC.presence_of_element_located((By.ID, "gsc_a_b"))
            )

            # Parse seluruh halaman profil sekaligus dengan BeautifulSoup (jauh lebih cepat dari loop find_element)
            self.on_status("Mengekstrak daftar publikasi profil...")
            pub_items = _parse_profile_rows_html(self.driver.page_source)  # type: ignore[union-attr]

            if len(pub_items) >= 100 and (not self.max_pubs or self.max_pubs > len(pub_items)):
                self._paginate_remaining_publications(pub_items)

            # Deduplikasi artikel (menjaga urutan)
            seen_identifiers: Set[str] = set()
            dedup_items: List[Dict[str, Any]] = []
            for item in pub_items:
                ident = item["url"] or item["title"].lower()
                if ident not in seen_identifiers:
                    seen_identifiers.add(ident)
                    dedup_items.append(item)
            pub_items = dedup_items

            self.log(f"Berhasil menemukan total {len(pub_items)} publikasi di profil.")

            if self.max_pubs and self.max_pubs < len(pub_items):
                pub_items = pub_items[: self.max_pubs]
                self.log(f"Batas artikel aktif: memproses {len(pub_items)} artikel.")

            total_to_process = len(pub_items)
            self.log(f"Memproses rincian sitasi {self.start_year} - {self.end_year} ({total_to_process} artikel)...")

            unsaved_count = 0
            for idx, item in enumerate(pub_items, 1):
                if not self._wait_if_paused():
                    self.log(f"Pengguna menghentikan proses pada artikel #{idx}.")
                    self.on_status("Proses dihentikan.")
                    break
                if self.is_stopped():
                    self.log(f"Pengguna menghentikan proses pada artikel #{idx}.")
                    self.on_status("Proses dihentikan.")
                    break

                title = item["title"]
                total_cites = item["total_cites"]
                cites_id = item.get("cites_id", "")
                pub_year = item["year"]
                pub_url = item["url"]
                authors_str = item["row_authors"] or "-"
                venue_name = item["row_venue"] or "-"

                self.on_progress(idx, total_to_process, title)
                self.on_status(f"Memproses ({idx}/{total_to_process}): {title[:40]}...")

                if title.lower() in self.processed_titles:
                    self.log(f"[{idx}/{total_to_process}] [SUDAH ADA] Dilewati: {title[:45]}...")
                    continue

                cites_per_year: Dict[int, int] = {yr: 0 for yr in self.target_years}
                publisher_name = "-"
                pub_date = format_to_dd_mm_yyyy(pub_year, fallback_year=pub_year)
                vol_no_hal = "-"

                try:
                    self.driver.get(pub_url)  # type: ignore[union-attr]
                    self.wait_for_captcha_if_needed()
                    if self.is_stopped():
                        break

                    # Tunggu singkat elemen judul detail muncul (langsung lanjut begitu siap)
                    try:
                        WebDriverWait(self.driver, 3).until(
                            EC.presence_of_element_located((By.ID, "gsc_oci_title"))
                        )
                    except Exception:
                        pass

                    page_html = self.driver.page_source if self.driver else ""
                    soup = BeautifulSoup(page_html, "html.parser")

                    t_elem = soup.find("div", id="gsc_oci_title")
                    if t_elem:
                        title = t_elem.text.strip()

                    fields_dict: Dict[str, str] = {}
                    for scl in soup.find_all("div", class_="gs_scl"):
                        f_el = scl.find("div", class_="gsc_oci_field")
                        v_el = scl.find("div", class_="gsc_oci_value")
                        if f_el and v_el:
                            fields_dict[f_el.text.strip().lower()] = v_el.text.strip()

                    authors_str = fields_dict.get("authors") or fields_dict.get("penulis") or authors_str
                    publisher_name = fields_dict.get("publisher") or fields_dict.get("penerbit") or "-"

                    venue_detail = (
                        fields_dict.get("journal") or fields_dict.get("jurnal")
                        or fields_dict.get("conference") or fields_dict.get("konferensi")
                        or fields_dict.get("source") or fields_dict.get("sumber")
                        or fields_dict.get("book") or fields_dict.get("buku")
                    )
                    if venue_detail:
                        venue_name = venue_detail
                    elif publisher_name != "-" and venue_name in ("-", ""):
                        venue_name = publisher_name

                    raw_pub_date = (
                        fields_dict.get("publication date") or fields_dict.get("tanggal publikasi")
                        or fields_dict.get("tanggal terbit") or fields_dict.get("date")
                        or fields_dict.get("tanggal") or ""
                    )
                    if raw_pub_date:
                        m_yr = _RE_YEAR_BOUNDARY.search(raw_pub_date)
                        if m_yr:
                            pub_year = m_yr.group(1)

                    pub_date = format_to_dd_mm_yyyy(raw_pub_date or pub_year, fallback_year=pub_year)

                    vol = fields_dict.get("volume", "") or fields_dict.get("jilid", "")
                    iss = fields_dict.get("issue", "") or fields_dict.get("edisi", "") or fields_dict.get("terbitan", "")
                    pages = fields_dict.get("pages", "") or fields_dict.get("halaman", "")
                    vol_parts = []
                    if vol:
                        vol_parts.append(f"Vol. {vol}")
                    if iss:
                        vol_parts.append(f"No. {iss}")
                    if pages:
                        vol_parts.append(f"pp. {pages}")
                    if vol_parts:
                        vol_no_hal = ", ".join(vol_parts)

                    if total_cites > 0:
                        years = [int(y.text) for y in soup.find_all(class_="gsc_oci_g_t") if y.text.strip().isdigit()]
                        cites = [int(c.text) for c in soup.find_all(class_="gsc_oci_g_al") if c.text.strip().isdigit()]
                        cites_year = []
                        for c in soup.find_all(class_="gsc_oci_g_a"):
                            h = c.get("href", "")
                            m = _RE_CIT_YEAR.search(h) or _RE_END_YEAR.search(h)
                            if m:
                                cites_year.append(int(m.group(1)))

                        nonzero = dict(zip(cites_year, cites))
                        for y in years:
                            if y in cites_per_year:
                                cites_per_year[y] = nonzero.get(y, 0)

                    if not cites_id and total_cites > 0:
                        cites_id = extract_cites_id(soup=soup)
                    citation_proof_url = build_citation_proof_url(cites_id, self.start_year, self.end_year)

                    doi_val = extract_doi(
                        fields_dict=fields_dict,
                        soup=soup,
                        raw_html=page_html,
                        title=title,
                    )

                    record = self._build_article_record(
                        title=title,
                        authors_str=authors_str,
                        venue_name=venue_name,
                        publisher_name=publisher_name,
                        pub_year=pub_year,
                        pub_date=pub_date,
                        vol_no_hal=vol_no_hal,
                        pub_url=pub_url,
                        total_cites=total_cites,
                        cites_per_year=cites_per_year,
                        fields_dict=fields_dict,
                        doi=doi_val,
                        citation_proof_url=citation_proof_url,
                    )
                    self.records.append(record)
                    self.processed_titles.add(title.strip().lower())
                    unsaved_count += 1
                    self.save_data(force_disk=(unsaved_count >= self.SAVE_INTERVAL or idx == total_to_process))
                    if unsaved_count >= self.SAVE_INTERVAL:
                        unsaved_count = 0

                    tag = "0 SITASI" if total_cites == 0 else "BERHASIL"
                    doi_info = f" | DOI: {record['DOI']}" if record["DOI"] != "-" else ""
                    self.log(
                        f"[{idx}/{total_to_process}] [{tag}] {title[:35]}... "
                        f"({record['Status Penulis']} | {record['Jenis Jurnal']} | {record['Terindeks']}{doi_info} | "
                        f"Sitasi {self.start_year}-{self.end_year}: {record['Total Sitasi Periode']})"
                    )
                    if idx < total_to_process and not self._interruptible_sleep(random.uniform(self.min_delay, self.max_delay)):
                        break

                except Exception as ex:
                    self.log(f"Gagal memuat detail {title[:30]}... ({ex}). Menyimpan metadata dasar.")
                    fallback_doi = lookup_crossref_doi(title=title, min_similarity=0.95)
                    fallback_record = self._build_article_record(
                        title=title,
                        authors_str=authors_str,
                        venue_name=venue_name,
                        publisher_name=publisher_name,
                        pub_year=pub_year,
                        pub_date=pub_date,
                        vol_no_hal=vol_no_hal,
                        pub_url=pub_url,
                        total_cites=total_cites,
                        cites_per_year=cites_per_year,
                        fields_dict=None,
                        doi=fallback_doi,
                        citation_proof_url=build_citation_proof_url(cites_id, self.start_year, self.end_year),
                    )
                    self.records.append(fallback_record)
                    self.processed_titles.add(title.strip().lower())
                    self.save_data(force_disk=True)
                    unsaved_count = 0
                    if idx < total_to_process and not self._interruptible_sleep(1.0):
                        break

        except Exception as e:
            self.log(f"Error saat scraping: {e}")
        finally:
            if self._dirty_records or self.records:
                self.save_data(force_disk=True)
            if self.driver and self._owns_driver:
                try:
                    self.driver.quit()
                except Exception:
                    pass
                self.driver = None

        if self.is_stopped():
            self.on_status("Proses dihentikan. Data tersimpan.")
        else:
            self.on_status(f"Selesai! {len(self.records)} publikasi berhasil direkap.")
            self.log(f"Scraping selesai. Total {len(self.records)} publikasi tersimpan di {self.xlsx_file}.")

        return self.records


# ==============================================================================
# 6. PENGELOLA BACKGROUND THREAD (JOB MANAGER UNTUK STREAMLIT)
# ==============================================================================

class ScrapingJob:
    """Mengelola thread eksekusi scraper dan sinkronisasi status UI (tunggal maupun batch)."""

    def __init__(
        self,
        author_id: Union[str, List[str]],
        start_year: int = 2023,
        end_year: int = 2026,
        headless: bool = False,
        browser_mode: str = "auto",
        min_delay: float = 1.5,
        max_delay: float = 3.0,
        max_pubs: Optional[int] = None,
    ):
        if isinstance(author_id, list):
            seen: Set[str] = set()
            self.author_ids: List[str] = []
            for a in author_id:
                if not a:
                    continue
                rid = extract_author_id(a)
                if rid and rid not in seen:
                    seen.add(rid)
                    self.author_ids.append(rid)
        else:
            extracted = extract_author_id(author_id)
            self.author_ids = [extracted] if extracted else []

        self.is_batch = len(self.author_ids) > 1
        self.total_authors = len(self.author_ids)
        self.current_author_idx = 0

        self.author_id = self.author_ids[0] if self.author_ids else ""
        self.start_year = start_year
        self.end_year = end_year
        self.browser_mode = browser_mode
        if browser_mode == "headless":
            self.headless = True
            self.auto_minimize = False
        elif browser_mode == "tampak":
            self.headless = False
            self.auto_minimize = False
        else:  # "auto"
            self.headless = bool(headless)
            self.auto_minimize = not self.headless

        self.min_delay = min_delay
        self.max_delay = max_delay
        self.max_pubs = max_pubs

        self.output_dir = OUTPUT_DIR
        self.author_name = self.author_id
        self.clean_first_name = self.author_id.lower()
        self.filename = f"{self.clean_first_name}_{self.start_year}_{self.end_year}.xlsx".lower()
        self.xlsx_file = os.path.join(self.output_dir, self.filename)

        self.is_running = False
        self.is_paused = False
        self.stop_requested = False
        self.is_captcha = False
        self.status = "Siap dimulai..."
        self.current_idx = 0
        self.total_pubs = 0
        self.current_title = ""
        self.logs: List[str] = []
        self.records: List[Dict[str, Any]] = []
        self.batch_results: List[Dict[str, Any]] = []
        self.active_scraper: Optional[GoogleScholarScraper] = None
        self.error_message: Optional[str] = None
        self.thread: Optional[threading.Thread] = None

    def add_log(self, msg: str) -> None:
        time_str = datetime.now().strftime("%H:%M:%S")
        self.logs.append(f"[{time_str}] {msg}")
        if len(self.logs) > 300:
            self.logs = self.logs[-300:]

    def _on_author_found_batch(self, a_idx: int, full_name: str, first_name: str, path: str) -> None:
        if not self.is_batch:
            self.author_name = full_name
            self.clean_first_name = first_name
            self.filename = os.path.basename(path)
            self.xlsx_file = path

    def _update_progress(self, cur: int, tot: int, title: str) -> None:
        self.current_idx = cur
        self.total_pubs = tot
        self.current_title = title

    def _on_current_data_updated(
        self,
        a_idx: int,
        aid: str,
        current_author_records: List[Dict[str, Any]],
        all_accumulated: List[Dict[str, Any]],
    ) -> None:
        if self.is_batch:
            a_name = getattr(self.active_scraper, "author_name", aid)
            cur_labeled = [
                {**r, "Profil Dosen": r.get("Profil Dosen", a_name)}
                for r in current_author_records
            ]
            self.records = list(all_accumulated) + cur_labeled
        else:
            self.records = list(current_author_records)

    def _worker(self) -> None:
        self.is_running = True
        self.is_paused = False
        self.stop_requested = False
        self.batch_results = []
        self.records = []
        all_accumulated_records: List[Dict[str, Any]] = []
        shared_driver: Optional[webdriver.Chrome] = None

        total_authors = len(self.author_ids)
        if total_authors == 0:
            self.status = "Tidak ada ID author valid yang diberikan."
            self.is_running = False
            return

        self.add_log(f"Memulai tugas scraping ({total_authors} profil dosen, Periode {self.start_year}-{self.end_year}).")

        try:
            # Untuk mode batch, gunakan satu sesi Chrome bersama agar lebih cepat & minim CAPTCHA
            if self.is_batch:
                self.add_log("Membuka satu sesi Google Chrome bersama untuk seluruh dosen dalam batch...")
                shared_driver = create_chrome_driver(
                    headless=self.headless, auto_minimize=self.auto_minimize
                )

            for a_idx, aid in enumerate(self.author_ids, 1):
                while self.is_paused and not self.stop_requested:
                    time.sleep(0.2)
                if self.stop_requested:
                    break

                self.current_author_idx = a_idx
                self.author_id = aid
                self.current_idx = 0
                self.total_pubs = 0
                self.current_title = ""

                tag_prefix = f"[Dosen {a_idx}/{total_authors}] " if self.is_batch else ""
                self.status = f"{tag_prefix}Menghubungkan ke profil Google Scholar ({aid})..."
                self.add_log(f"{tag_prefix}Memulai proses untuk Author ID: {aid}")

                scraper = GoogleScholarScraper(
                    author_id=aid,
                    start_year=self.start_year,
                    end_year=self.end_year,
                    headless=self.headless,
                    browser_mode=self.browser_mode,
                    auto_minimize=self.auto_minimize,
                    min_delay=self.min_delay,
                    max_delay=self.max_delay,
                    max_pubs=self.max_pubs,
                    on_log=lambda m, tp=tag_prefix: self.add_log(f"{tp}{m}"),
                    on_progress=self._update_progress,
                    on_status=lambda s, tp=tag_prefix: setattr(self, "status", f"{tp}{s}"),
                    on_captcha=lambda c: setattr(self, "is_captcha", c),
                    on_data_updated=lambda r, idx=a_idx, a=aid: self._on_current_data_updated(
                        idx, a, r, all_accumulated_records
                    ),
                    on_author_found=lambda full, first, path, idx=a_idx: self._on_author_found_batch(
                        idx, full, first, path
                    ),
                    stop_check=lambda: self.stop_requested,
                    pause_check=lambda: self.is_paused,
                    shared_driver=shared_driver,
                )
                self.active_scraper = scraper
                author_records = scraper.run()
                self.active_scraper = None

                self.batch_results.append({
                    "index": a_idx,
                    "author_id": aid,
                    "author_name": scraper.author_name,
                    "clean_first_name": scraper.clean_first_name,
                    "total_pubs": len(author_records),
                    "xlsx_file": scraper.xlsx_file,
                    "filename": scraper.filename,
                    "records": list(author_records),
                })

                labeled_records = [
                    {**rec, "Profil Dosen": rec.get("Profil Dosen", scraper.author_name)}
                    for rec in author_records
                ]
                all_accumulated_records.extend(labeled_records)

                if self.is_batch:
                    self.records = list(all_accumulated_records)
                else:
                    self.records = list(author_records)
                    self.xlsx_file = scraper.xlsx_file
                    self.filename = scraper.filename
                    self.author_name = scraper.author_name
                    self.clean_first_name = scraper.clean_first_name

                self.add_log(
                    f"{tag_prefix}Selesai: {len(author_records)} publikasi dari {scraper.author_name} berhasil direkap."
                )

                if self.stop_requested:
                    break

        except Exception as e:
            self.error_message = str(e)
            self.add_log(f"Error tidak terduga: {e}")
            self.status = f"Terjadi kesalahan: {e}"
        finally:
            if shared_driver is not None:
                try:
                    shared_driver.quit()
                except Exception:
                    pass
            self.is_running = False
            self.is_paused = False
            self.is_captcha = False
            self.active_scraper = None
            if self.stop_requested:
                self.status = "Proses dihentikan oleh pengguna. Data yang telah diproses tersimpan."
            elif self.is_batch:
                self.status = (
                    f"Selesai! {len(self.batch_results)} dosen ({len(self.records)} publikasi) "
                    f"tersimpan di berkas masing-masing."
                )
            else:
                self.status = f"Selesai! {len(self.records)} publikasi tersimpan di {self.filename}."

    def start(self) -> None:
        if self.is_running:
            return
        self.thread = threading.Thread(target=self._worker, daemon=True)
        self.thread.start()

    def pause(self) -> None:
        if self.is_running and not self.is_paused:
            self.is_paused = True
            self.add_log("Permintaan jeda (Pause) diterima...")

    def resume(self) -> None:
        if self.is_running and self.is_paused:
            self.is_paused = False
            self.add_log("Permintaan lanjutkan (Resume) diterima...")

    def stop(self, wait: bool = False, timeout: float = 2.0) -> None:
        self.stop_requested = True
        self.is_paused = False
        self.add_log("Permintaan stop diterima. Menyimpan data Excel dan menutup browser...")
        if wait and self.thread and self.thread.is_alive():
            self.thread.join(timeout=timeout)
            if not self.thread.is_alive():
                self.is_running = False


# ==============================================================================
# 7. PENCARI ID GOOGLE SCHOLAR BERDASARKAN NAMA (AUTHOR SEARCH JOB)
# ==============================================================================

_RE_CITED_BY = re.compile(r"(\d+)")


def _parse_author_search_html(html_text: str) -> List[Dict[str, Any]]:
    """Mengekstrak daftar kandidat profil dari halaman pencarian author Google Scholar."""
    soup = BeautifulSoup(html_text, "html.parser")
    results: List[Dict[str, Any]] = []
    for card in soup.select("div.gsc_1usr"):
        link = card.select_one("h3.gs_ai_name a")
        if not link:
            continue
        href = link.get("href") or ""
        m = _RE_AUTHOR_ID.search(href)
        if not m:
            continue
        aid = m.group(1)
        name = link.get_text(strip=True)
        aff_el = card.select_one("div.gs_ai_aff")
        eml_el = card.select_one("div.gs_ai_eml")
        cby_el = card.select_one("div.gs_ai_cby")

        cited_by = 0
        if cby_el:
            mc = _RE_CITED_BY.search(cby_el.get_text())
            if mc:
                cited_by = int(mc.group(1))

        results.append({
            "author_id": aid,
            "name": name,
            "affiliation": aff_el.get_text(strip=True) if aff_el else "-",
            "email": eml_el.get_text(strip=True) if eml_el else "",
            "cited_by": cited_by,
            "profile_url": f"https://scholar.google.com/citations?user={aid}&hl=en",
        })
    return results


def _score_author_candidate(clean_name: str, affiliation_hint: str, cand: Dict[str, Any]) -> Tuple[float, bool]:
    """Menghitung skor kecocokan kandidat profil (0.0 - 1.5) dan apakah afiliasi cocok."""
    cand_clean = clean_author_name_for_search(cand.get("name", ""))
    name_sim = calculate_title_similarity(clean_name, cand_clean)

    # Bonus jika seluruh token nama target ada di nama kandidat
    target_tokens = set(normalize_title_for_matching(clean_name).split())
    cand_tokens = set(normalize_title_for_matching(cand_clean).split())
    if target_tokens and target_tokens.issubset(cand_tokens):
        name_sim = max(name_sim, 0.92)

    aff_matched = False
    aff_bonus = 0.0
    if affiliation_hint:
        hint_tokens = [w for w in normalize_title_for_matching(affiliation_hint).split() if len(w) >= 2]
        cand_aff_text = normalize_title_for_matching(
            f"{cand.get('affiliation', '')} {cand.get('email', '')}"
        )
        if hint_tokens and any(ht in cand_aff_text for ht in hint_tokens):
            aff_matched = True
            aff_bonus = 0.30

    return round(name_sim + aff_bonus, 3), aff_matched


class AuthorSearchJob:
    """
    Tugas latar belakang untuk mencari kandidat ID Google Scholar berdasarkan daftar nama dosen.
    Menggunakan satu sesi Chrome bersama dengan dukungan penanganan CAPTCHA.
    """

    def __init__(
        self,
        entries: List[Dict[str, Any]],
        default_affiliation: str = "",
        browser_mode: str = "auto",
        max_candidates: int = 3,
        delay_sec: float = 1.5,
    ):
        self.entries = list(entries)
        self.default_affiliation = default_affiliation.strip()
        self.browser_mode = browser_mode
        self.headless = browser_mode == "headless"
        self.auto_minimize = browser_mode == "auto"
        self.max_candidates = max(1, int(max_candidates))
        self.delay_sec = max(0.6, float(delay_sec))

        self.is_running = False
        self.is_paused = False
        self.stop_requested = False
        self.is_captcha = False
        self.current_idx = 0
        self.total_items = len(self.entries)
        self.status = "Menunggu..."
        self.logs: List[str] = []
        self.candidates: List[Dict[str, Any]] = []
        self.not_found: List[Dict[str, Any]] = []
        self.driver: Optional[webdriver.Chrome] = None
        self._driver_lock = threading.Lock()
        self.thread: Optional[threading.Thread] = None

    def add_log(self, msg: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        self.logs.append(f"[{ts}] {msg}")
        if len(self.logs) > 200:
            self.logs = self.logs[-200:]

    def _interruptible_sleep(self, duration: float) -> bool:
        end_time = time.monotonic() + duration
        while True:
            if self.stop_requested:
                return False
            rem = end_time - time.monotonic()
            if rem <= 0:
                return True
            time.sleep(min(0.15, rem))

    def _close_driver(self) -> None:
        with self._driver_lock:
            if self.driver is not None:
                try:
                    self.driver.quit()
                except Exception:
                    pass
                self.driver = None

    def _wait_captcha_if_needed(self) -> None:
        if not self.driver:
            return
        cur_url = (self.driver.current_url or "").lower()
        src = (self.driver.page_source or "").lower()
        is_cap = (
            "sorry/index" in cur_url
            or "recaptcha" in cur_url
            or ("recaptcha" in src and "google.com" in cur_url)
        )
        if not is_cap:
            self.is_captcha = False
            return

        self.is_captcha = True
        self.add_log("CAPTCHA terdeteksi saat mencari profil! Memunculkan jendela Chrome...")
        self.status = "Menunggu verifikasi CAPTCHA di Chrome..."
        show_browser_window(self.driver)

        while not self.stop_requested:
            if not self._interruptible_sleep(1.5):
                break
            cur_url = (self.driver.current_url or "").lower()
            src = (self.driver.page_source or "").lower()
            if "sorry/index" not in cur_url and not ("recaptcha" in src and "google.com/sorry" in cur_url):
                self.is_captcha = False
                self.add_log("CAPTCHA selesai! Melanjutkan pencarian ID Scholar...")
                if self.auto_minimize and not self.headless:
                    hide_browser_window(self.driver)
                self._interruptible_sleep(0.8)
                break

    def _query_scholar(self, query: str) -> List[Dict[str, Any]]:
        url = (
            "https://scholar.google.com/citations?view_op=search_authors"
            f"&hl=en&mauthors={requests.utils.quote(query)}"
        )
        self.driver.get(url)  # type: ignore[union-attr]
        self._wait_captcha_if_needed()
        if self.stop_requested:
            return []
        try:
            WebDriverWait(self.driver, 4).until(
                EC.presence_of_element_located((By.ID, "gsc_sa_ccl"))
            )
        except Exception:
            pass
        return _parse_author_search_html(self.driver.page_source)  # type: ignore[union-attr]

    def _worker(self) -> None:
        self.is_running = True
        self.is_paused = False
        self.stop_requested = False
        self.is_captcha = False
        self.candidates = []
        self.not_found = []
        self.current_idx = 0

        if not self.entries:
            self.status = "Tidak ada nama dosen yang perlu dicari."
            self.is_running = False
            return

        self.add_log(f"Memulai pencarian ID Google Scholar untuk {self.total_items} dosen...")
        try:
            with self._driver_lock:
                self.driver = create_chrome_driver(
                    headless=self.headless, auto_minimize=self.auto_minimize
                )

            for idx, entry in enumerate(self.entries, 1):
                if self.stop_requested:
                    self.add_log("Pencarian dihentikan oleh pengguna.")
                    break

                self.current_idx = idx
                row_no = entry.get("row_no", idx)
                raw_name = entry.get("raw_name", "")
                clean_name = entry.get("clean_name") or clean_author_name_for_search(raw_name)
                aff_hint = (entry.get("affiliation") or self.default_affiliation).strip()

                self.status = f"Mencari ({idx}/{self.total_items}): {clean_name}..."
                if not clean_name:
                    self.not_found.append({"No Baris": row_no, "Nama di Template": raw_name, "Nama Bersih": "-"})
                    continue

                self.add_log(
                    f"[{idx}/{self.total_items}] Mencari '{clean_name}'"
                    + (f" (afiliasi: {aff_hint})" if aff_hint else "")
                    + "..."
                )

                found_cands: List[Dict[str, Any]] = []
                try:
                    if aff_hint:
                        found_cands = self._query_scholar(f"{clean_name} {aff_hint}")
                    if not found_cands and not self.stop_requested:
                        if aff_hint:
                            self._interruptible_sleep(0.8)
                        found_cands = self._query_scholar(clean_name)
                except Exception as err:
                    self.add_log(f"Gagal mencari '{clean_name}': {err}")

                if self.stop_requested:
                    break

                if not found_cands:
                    self.add_log(f"[{idx}/{self.total_items}] Tidak ditemukan profil untuk '{clean_name}'.")
                    self.not_found.append({
                        "No Baris": row_no,
                        "Nama di Template": raw_name,
                        "Nama Bersih": clean_name,
                    })
                else:
                    scored = []
                    for c in found_cands:
                        score, aff_ok = _score_author_candidate(clean_name, aff_hint, c)
                        scored.append((score, aff_ok, c))
                    scored.sort(key=lambda x: (x[0], x[2]["cited_by"]), reverse=True)
                    top_scored = scored[: self.max_candidates]

                    for rank, (score, aff_ok, c) in enumerate(top_scored):
                        # Centang otomatis hanya kandidat teratas jika kemiripan cukup kuat
                        auto_pick = rank == 0 and (
                            (score >= 0.75) or (aff_ok and score >= 0.65)
                        )
                        self.candidates.append({
                            "Pilih": auto_pick,
                            "No Baris": row_no,
                            "Nama di Template": raw_name,
                            "Nama di Scholar": c["name"],
                            "Afiliasi": c["affiliation"] or "-",
                            "Sitasi": c["cited_by"],
                            "ID Scholar": c["author_id"],
                            "Profil": c["profile_url"],
                        })
                    self.add_log(
                        f"[{idx}/{self.total_items}] Ditemukan {len(top_scored)} kandidat untuk '{clean_name}' "
                        f"(teratas: {top_scored[0][2]['name']} | {top_scored[0][2]['author_id']})."
                    )

                if idx < self.total_items and not self.stop_requested:
                    self._interruptible_sleep(self.delay_sec)

        except Exception as e:
            self.add_log(f"Error pencarian ID Scholar: {e}")
            self.status = f"Terjadi kesalahan: {e}"
        finally:
            self._close_driver()
            self.is_running = False
            self.is_paused = False
            self.is_captcha = False
            matched_rows = len({c["No Baris"] for c in self.candidates})
            if self.stop_requested:
                self.status = f"Pencarian dihentikan. Kandidat ditemukan untuk {matched_rows}/{self.total_items} dosen."
            else:
                self.status = (
                    f"Selesai! Kandidat ditemukan untuk {matched_rows}/{self.total_items} dosen. "
                    f"Silakan centang profil yang sesuai."
                )
            self.add_log(self.status)

    def start(self) -> None:
        if self.is_running:
            return
        self.thread = threading.Thread(target=self._worker, daemon=True)
        self.thread.start()

    def stop(self) -> None:
        self.stop_requested = True
        self.is_captcha = False
        self.add_log("Permintaan stop pencarian diterima...")
        self._close_driver()
