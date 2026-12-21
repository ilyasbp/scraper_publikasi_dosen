"""
article_downloader.py
=====================
Modul ekstraksi DOI dari berbagai format dokumen (Excel, Word, PDF, TXT)
dan pengunduh otomatis artikel PDF ilmiah dengan strategi hybrid (Open Access / Unpaywall & Sci-Hub).
"""

import os
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import requests
from bs4 import BeautifulSoup
from selenium import webdriver

from scraper_engine import (
    DEFAULT_USER_AGENT,
    create_chrome_driver,
    hide_browser_window,
    show_browser_window,
)

# Direktori default penyimpanan artikel PDF
ARTIKEL_DIR = "artikel"

# Daftar mirror Sci-Hub resmi yang aktif (default: sci-hub.box)
DEFAULT_SCIHUB_MIRRORS = [
    "https://sci-hub.box",
    "https://sci-hub.su",
    "https://sci-hub.st",
    "https://sci-hub.red",
    "https://sci-hub.ru",
]

# Pola regex terkompilasi
_RE_INVALID_FILENAME = re.compile(r'[\\/*?:"<>|]')
_RE_WHITESPACE = re.compile(r"\s+")
_RE_DOI_PREFIX = re.compile(r"^(https?://(dx\.)?doi\.org/|doi:\s*|doi/)+", re.IGNORECASE)
_RE_DOI_CORE = re.compile(r'(10\.\d{4,9}/[^\s"\'<>]+)')
_RE_DOI_TRAILING = re.compile(r"[\.,;:\)\]>]+$")
_RE_DOI_UNIVERSAL = re.compile(
    r'(?:https?://(?:dx\.)?doi\.org/|doi:\s*|doi/)?\b(10\.\d{4,9}/[^\s"\'<>]+)',
    re.IGNORECASE,
)
_RE_ONCLICK_HREF = re.compile(r"location\.href=['\"]([^'\"]+)['\"]")

# Sesi HTTP persisten (connection pooling) untuk kecepatan & efisiensi
_api_session = requests.Session()
_api_session.headers.update({
    "User-Agent": "PublikasiDosenScraper/1.0 (mailto:scholar_scraper@dosen.ac.id)"
})

_dl_session = requests.Session()
_dl_session.headers.update({"User-Agent": DEFAULT_USER_AGENT})


def sanitize_filename(name: str, max_length: int = 80) -> str:
    """Membersihkan string agar aman dijadikan nama berkas di semua sistem operasi."""
    clean = _RE_INVALID_FILENAME.sub("", str(name)).strip()
    clean = _RE_WHITESPACE.sub("_", clean).strip("._")
    return clean[:max_length] if clean else "artikel"


def extract_raw_doi(doi_str: str) -> str:
    """Mengekstrak identifier murni 10.xxxx/... tanpa awalan URL atau tanda baca akhir."""
    if not doi_str:
        return ""
    cleaned = _RE_DOI_PREFIX.sub("", str(doi_str).strip())
    m = _RE_DOI_CORE.search(cleaned)
    return _RE_DOI_TRAILING.sub("", m.group(1)) if m else ""


def extract_dois_from_text(text: str) -> List[str]:
    """Mengekstrak seluruh DOI unik dari string teks bebas."""
    if not text:
        return []
    seen = set()
    results: List[str] = []
    for match in _RE_DOI_UNIVERSAL.findall(text):
        raw_doi = extract_raw_doi(match)
        if raw_doi and raw_doi.lower() not in seen:
            seen.add(raw_doi.lower())
            results.append(raw_doi)
    return results


def extract_dois_from_file(file_obj: Any, filename: str) -> List[str]:
    """
    Mengekstrak daftar DOI dari berkas yang diunggah.
    Mendukung format: .xlsx, .xls, .docx, .pdf, .txt, .csv
    """
    ext = os.path.splitext(filename)[1].lower()
    full_text: List[str] = []

    try:
        if ext in (".xlsx", ".xls"):
            import pandas as pd
            xl = pd.ExcelFile(file_obj)
            for s in xl.sheet_names:
                df = pd.read_excel(xl, sheet_name=s)
                for col in df.columns:
                    full_text.append(str(col))
                    full_text.extend(df[col].dropna().astype(str).tolist())

        elif ext == ".docx":
            import docx
            doc = docx.Document(file_obj)
            full_text.extend(p.text for p in doc.paragraphs if p.text)
            for t in doc.tables:
                for row in t.rows:
                    full_text.extend(cell.text for cell in row.cells if cell.text)

        elif ext == ".pdf":
            import pypdf
            reader = pypdf.PdfReader(file_obj)
            for page in reader.pages:
                t = page.extract_text()
                if t:
                    full_text.append(t)

        elif ext in (".txt", ".csv") and isinstance(file_obj, (str, os.PathLike)):
            with open(file_obj, "r", encoding="utf-8", errors="ignore") as f:
                full_text.append(f.read())

        else:
            content = file_obj.read()
            if isinstance(content, bytes):
                content = content.decode("utf-8", errors="ignore")
            full_text.append(content)

    except Exception as err:
        print(f"[ERROR] Gagal memindai berkas {filename}: {err}")

    return extract_dois_from_text("\n".join(full_text))


def _save_pdf_response(resp: requests.Response, output_path: str) -> bool:
    """Memvalidasi dan menyimpan stream PDF secara atomik (via file .part) agar tidak korup."""
    if resp.status_code != 200:
        return False

    content_type = resp.headers.get("Content-Type", "").lower()
    chunk_gen = resp.iter_content(chunk_size=16384)
    try:
        first_chunk = next(chunk_gen)
    except StopIteration:
        return False

    if not (first_chunk.startswith(b"%PDF") or "application/pdf" in content_type):
        return False

    temp_path = output_path + ".part"
    try:
        with open(temp_path, "wb") as f:
            f.write(first_chunk)
            for chunk in chunk_gen:
                if chunk:
                    f.write(chunk)
        os.replace(temp_path, output_path)
        return True
    except Exception:
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass
        return False


def _extract_pdf_url_from_html(html_text: str, base_mirror: str) -> Optional[str]:
    """Mengekstrak dan menormalisasi URL berkas PDF dari HTML halaman Sci-Hub."""
    soup = BeautifulSoup(html_text, "html.parser")
    pdf_url = ""

    # 1. Elemen object, embed, iframe
    for tag in ("object", "embed", "iframe"):
        for el in soup.find_all(tag):
            src = el.get("data") or el.get("src")
            if src and (".pdf" in src or "/storage/" in src or "download" in src):
                pdf_url = src
                break
        if pdf_url:
            break

    # 2. Tombol dengan aksi location.href
    if not pdf_url:
        for btn in soup.find_all("button", onclick=True):
            m = _RE_ONCLICK_HREF.search(btn["onclick"])
            if m:
                pdf_url = m.group(1)
                break

    # 3. Tag hyperlink <a>
    if not pdf_url:
        for a in soup.find_all("a", href=True):
            href = a["href"]
            if ".pdf" in href or "/storage/" in href:
                pdf_url = href
                break

    if not pdf_url:
        return None

    pdf_url = pdf_url.split("#", 1)[0].strip()
    mirror_root = base_mirror.rstrip("/")
    if pdf_url.startswith("//"):
        return "https:" + pdf_url
    if pdf_url.startswith("/"):
        return mirror_root + pdf_url
    if not pdf_url.startswith("http"):
        return f"{mirror_root}/{pdf_url}"
    return pdf_url


def fetch_crossref_title(doi: str, timeout: float = 4.0) -> str:
    """Mendapatkan judul publikasi dari Crossref API untuk penamaan file PDF yang rapi."""
    raw = extract_raw_doi(doi)
    if not raw:
        return ""
    try:
        url = f"https://api.crossref.org/works/{requests.utils.quote(raw)}"
        r = _api_session.get(url, timeout=timeout)
        if r.status_code == 200:
            titles = r.json().get("message", {}).get("title") or []
            if titles:
                return titles[0]
    except Exception:
        pass
    return ""


def _lookup_unpaywall_pdf_url(raw_doi: str, timeout: float = 5.0) -> Optional[str]:
    """Mencari tautan PDF Open Access melalui Unpaywall API."""
    try:
        api_url = f"https://api.unpaywall.org/v2/{requests.utils.quote(raw_doi)}?email=scholar_scraper@dosen.ac.id"
        r = _api_session.get(api_url, timeout=timeout)
        if r.status_code == 200:
            data = r.json()
            if data.get("is_oa"):
                best_oa = data.get("best_oa_location") or {}
                pdf_url = best_oa.get("url_for_pdf") or best_oa.get("url")
                if pdf_url and ("pdf" in pdf_url.lower() or pdf_url.endswith(".pdf")):
                    return pdf_url
    except Exception:
        pass
    return None


def download_from_unpaywall(
    doi: str,
    output_path: str,
    timeout: float = 12.0,
    prefetched_pdf_url: Optional[str] = None,
) -> Tuple[bool, str]:
    """Mencoba mengunduh file PDF secara legal & cepat via Unpaywall Open Access API."""
    raw = extract_raw_doi(doi)
    if not raw:
        return False, "DOI tidak valid"
    try:
        pdf_url = prefetched_pdf_url if prefetched_pdf_url is not None else _lookup_unpaywall_pdf_url(raw)
        if pdf_url:
            with _dl_session.get(pdf_url, timeout=timeout, stream=True, verify=False) as pdf_resp:
                if _save_pdf_response(pdf_resp, output_path):
                    return True, "Open Access (Legal)"
    except Exception:
        pass
    return False, "Tidak tersedia di Open Access"


def download_from_scihub(
    doi: str,
    output_path: str,
    mirrors: Optional[List[str]] = None,
    timeout: float = 15.0,
) -> Tuple[bool, str]:
    """Mencoba mengunduh artikel PDF via jaringan mirror Sci-Hub (HTTP langsung)."""
    raw = extract_raw_doi(doi)
    if not raw:
        return False, "DOI tidak valid"

    for mirror in (mirrors or DEFAULT_SCIHUB_MIRRORS):
        base_mirror = mirror.rstrip("/")
        page_url = f"{base_mirror}/{raw}"
        try:
            r = _dl_session.get(page_url, timeout=7, verify=False)
            text_lower = r.text.lower()
            if r.status_code != 200 or "altcha" in text_lower or "robot" in text_lower:
                continue

            pdf_url = _extract_pdf_url_from_html(r.text, base_mirror)
            if not pdf_url:
                continue

            with _dl_session.get(
                pdf_url, headers={"Referer": page_url}, timeout=timeout, verify=False, stream=True
            ) as pdf_resp:
                if _save_pdf_response(pdf_resp, output_path):
                    return True, f"Sci-Hub ({base_mirror.replace('https://', '')})"
        except Exception:
            continue

    return False, "Tidak ditemukan di seluruh mirror Sci-Hub"


class ArticleDownloaderJob:
    """Manajer tugas latar belakang untuk pengunduhan daftar DOI artikel ilmiah."""

    _JS_TRIGGER_VERIFY = """
        try {
            if (typeof check === 'function') {
                check();
            } else {
                const ans = document.querySelector('.answer');
                if (ans) ans.click();
                const w = document.querySelector('altcha-widget');
                if (w && typeof w.verify === 'function') w.verify();
            }
        } catch(e) {}
    """

    def __init__(
        self,
        doi_list: List[str],
        subfolder_name: str,
        mirrors: Optional[List[str]] = None,
        delay_sec: float = 2.0,
        item_meta: Optional[Dict[str, Dict[str, str]]] = None,
    ):
        # Metadata opsional per DOI (kunci: DOI huruf kecil) -> {'folder': ..., 'filename': ...}
        self.item_meta: Dict[str, Dict[str, str]] = {
            k.lower(): v for k, v in (item_meta or {}).items()
        }
        seen = set()
        unique_dois: List[str] = []
        for d in doi_list:
            raw = extract_raw_doi(d)
            if raw and raw.lower() not in seen:
                seen.add(raw.lower())
                unique_dois.append(raw)
        self.doi_list = unique_dois

        self.clean_folder_name = (
            sanitize_filename(subfolder_name) or f"unduhan_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
        )
        self.output_dir = os.path.join(ARTIKEL_DIR, self.clean_folder_name)
        os.makedirs(self.output_dir, exist_ok=True)

        self.mirrors = mirrors or DEFAULT_SCIHUB_MIRRORS
        self.delay_sec = max(0.5, float(delay_sec))

        self.is_running = False
        self.is_paused = False
        self.stop_requested = False
        self.is_captcha = False
        self.driver: Optional[webdriver.Chrome] = None
        self._driver_lock = threading.Lock()
        self._scihub_session = requests.Session()
        self._scihub_session.headers.update({"User-Agent": DEFAULT_USER_AGENT})

        self.current_idx = 0
        self.total_items = len(self.doi_list)
        self.current_doi = ""
        self.status = "Menunggu..."
        self.logs: List[str] = []
        self.results: List[Dict[str, Any]] = []
        self.thread: Optional[threading.Thread] = None

    def add_log(self, msg: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        self.logs.append(f"[{ts}] {msg}")
        if len(self.logs) > 200:
            self.logs = self.logs[-200:]

    def _wait_if_paused(self) -> bool:
        if not self.is_paused:
            return not self.stop_requested
        self.add_log("Pengunduhan dijeda (Pause). Klik Lanjutkan untuk meneruskan.")
        self.status = "Dijeda (Pause) — klik Lanjutkan untuk meneruskan..."
        while self.is_paused:
            if self.stop_requested:
                return False
            time.sleep(0.2)
        if self.stop_requested:
            return False
        self.add_log("Melanjutkan pengunduhan artikel...")
        self.status = "Melanjutkan pengunduhan..."
        return True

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

    def init_driver(self) -> None:
        """Menginisialisasi browser Chrome (Selenium) untuk akses Sci-Hub."""
        with self._driver_lock:
            if self.driver is not None:
                return
            self.add_log("Mempersiapkan Google Chrome (Selenium) untuk akses Sci-Hub...")
            self.driver = create_chrome_driver(headless=False, auto_minimize=True)

    def _is_captcha_active(self) -> bool:
        """Mendeteksi apakah halaman Chrome saat ini memuat verifikasi robot / Altcha / CAPTCHA."""
        if not self.driver:
            return False
        try:
            cur_url = (self.driver.current_url or "").lower()
            if cur_url.endswith(".pdf") or "/storage/" in cur_url:
                return False

            src = (self.driver.page_source or "").lower()
            title = (self.driver.title or "").strip().lower()

            if ("<object" in src or "<embed" in src) and (".pdf" in src or "/storage/" in src):
                return False

            return (
                "are you are robot" in title
                or "are you a robot" in title
                or title.startswith("sci-hub: are you")
                or ("are you a robot" in src and ('class="ask"' in src or 'translate="en:isrobot"' in src))
                or ("altcha-widget" in src and "challengeurl=" in src)
                or ('class="answer"' in src and "check()" in src)
            )
        except Exception:
            return False

    def wait_for_captcha_if_needed(self) -> None:
        """Mendeteksi dan menyelesaikan verifikasi robot di Chrome secara otomatis atau interaktif."""
        if not self.driver or not self._is_captcha_active():
            return

        # Langkah 1: Coba selesaikan otomatis via trigger JS
        try:
            self.driver.execute_script(self._JS_TRIGGER_VERIFY)
        except Exception:
            pass

        for _ in range(4):
            if self.stop_requested or not self._is_captcha_active():
                break
            self._interruptible_sleep(1.0)

        if not self._is_captcha_active():
            self.add_log("Verifikasi robot diselesaikan secara otomatis!")
            self._interruptible_sleep(0.8)
            return

        if self.stop_requested:
            return

        # Langkah 2: Minta intervensi pengguna di jendela Chrome
        self.is_captcha = True
        self.add_log("Verifikasi 'Are you a robot?' terdeteksi di Sci-Hub. Memunculkan jendela Chrome...")
        self.status = "Menunggu verifikasi robot di Chrome..."
        show_browser_window(self.driver)

        start_wait = time.monotonic()
        while self._is_captcha_active() and not self.stop_requested:
            try:
                self.driver.execute_script(self._JS_TRIGGER_VERIFY)
            except Exception:
                pass
            if not self._interruptible_sleep(1.5):
                break
            if time.monotonic() - start_wait > 90:
                self.add_log("Batas waktu verifikasi CAPTCHA tercapai (90 detik).")
                break

        self.is_captcha = False
        if not self._is_captcha_active():
            self.add_log("Verifikasi robot berhasil diselesaikan! Melanjutkan unduhan...")
            hide_browser_window(self.driver)
            self._interruptible_sleep(0.8)

    def _extract_pdf_url_from_driver(self, base_mirror: str) -> Optional[str]:
        """Mengekstrak URL file PDF dari halaman Sci-Hub di browser Chrome."""
        if not self.driver:
            return None
        try:
            cur_url = self.driver.current_url
            if cur_url.endswith(".pdf") or "/storage/" in cur_url:
                return cur_url
            return _extract_pdf_url_from_html(self.driver.page_source, base_mirror)
        except Exception as e:
            self.add_log(f"Gagal mengekstrak URL PDF: {e}")
            return None

    def _download_pdf_with_session(
        self, pdf_url: str, output_path: str, referer: str, timeout: float = 20.0
    ) -> bool:
        """Mengunduh file PDF menggunakan cookie sesi browser Selenium saat ini."""
        try:
            if self.driver:
                for cookie in self.driver.get_cookies():
                    self._scihub_session.cookies.set(cookie["name"], cookie["value"])

            with self._scihub_session.get(
                pdf_url, headers={"Referer": referer}, stream=True, verify=False, timeout=timeout
            ) as pdf_resp:
                return _save_pdf_response(pdf_resp, output_path)
        except Exception as err:
            self.add_log(f"Gagal transfer file PDF: {err}")
            return False

    def download_from_scihub_selenium(self, raw_doi: str, output_path: str) -> Tuple[bool, str]:
        """Membuka mirror Sci-Hub via Selenium Chrome dan mengunduh artikel PDF."""
        self.init_driver()
        for mirror in self.mirrors:
            if self.stop_requested:
                break
            base_mirror = mirror.rstrip("/")
            page_url = f"{base_mirror}/{raw_doi}"
            mirror_name = base_mirror.replace("https://", "")
            try:
                self.add_log(f"Membuka {mirror_name} via Chrome...")
                self.driver.get(page_url)  # type: ignore[union-attr]
                if not self._interruptible_sleep(1.2):
                    break

                self.wait_for_captcha_if_needed()
                if self.stop_requested:
                    break

                page_text = (self.driver.page_source or "").lower()  # type: ignore[union-attr]
                if (
                    "article not found" in page_text
                    or "not available" in page_text
                    or "sci-hub has not" in page_text
                ):
                    self.add_log(f"Artikel tidak ditemukan di {mirror_name}.")
                    continue

                pdf_url = self._extract_pdf_url_from_driver(base_mirror)
                if pdf_url:
                    self.add_log(f"Menemukan berkas PDF di {mirror_name}. Mengunduh...")
                    if self._download_pdf_with_session(pdf_url, output_path, referer=page_url):
                        return True, f"Sci-Hub ({mirror_name})"
            except Exception as e:
                self.add_log(f"Koneksi ke {base_mirror} gagal: {e}")
                continue

        return False, "Tidak ditemukan di seluruh mirror Sci-Hub"

    def _worker(self) -> None:
        self.is_running = True
        self.stop_requested = False
        self.is_captcha = False
        self.results = []
        self.current_idx = 0
        self.add_log(f"Memulai tugas pengunduhan {self.total_items} artikel ke folder '{self.output_dir}'.")

        try:
            used_paths: set = set()
            with ThreadPoolExecutor(max_workers=2) as meta_pool:
                for idx, raw_doi in enumerate(self.doi_list, 1):
                    if not self._wait_if_paused():
                        self.add_log("Pengunduhan dihentikan oleh pengguna.")
                        break
                    if self.stop_requested:
                        self.add_log("Pengunduhan dihentikan oleh pengguna.")
                        break

                    self.current_idx = idx
                    self.current_doi = raw_doi
                    self.status = f"Memproses ({idx}/{self.total_items}): {raw_doi}..."
                    self.add_log(f"[{idx}/{self.total_items}] Mencari artikel: {raw_doi}")

                    # Ambil judul Crossref & cek Unpaywall OA secara paralel
                    fut_title = meta_pool.submit(fetch_crossref_title, raw_doi)
                    fut_oa_url = meta_pool.submit(_lookup_unpaywall_pdf_url, raw_doi)
                    title = fut_title.result() or ""
                    oa_pdf_url = fut_oa_url.result()

                    meta = self.item_meta.get(raw_doi.lower(), {})
                    sub_folder = sanitize_filename(meta["folder"], max_length=60) if meta.get("folder") else ""
                    target_dir = os.path.join(self.output_dir, sub_folder) if sub_folder else self.output_dir
                    os.makedirs(target_dir, exist_ok=True)

                    if meta.get("filename"):
                        filename = f"{sanitize_filename(meta['filename'], max_length=100)}.pdf"
                    else:
                        safe_title = sanitize_filename(title, max_length=60) if title else ""
                        clean_doi_part = sanitize_filename(raw_doi.replace("/", "_"), max_length=40)
                        filename = f"{safe_title}_{clean_doi_part}.pdf" if safe_title else f"{clean_doi_part}.pdf"
                    output_pdf_path = os.path.join(target_dir, filename)
                    if output_pdf_path.lower() in used_paths:
                        # Hindari menimpa berkas lain dalam tugas yang sama (nama file ganda di template)
                        doi_suffix = sanitize_filename(raw_doi.replace("/", "_"), max_length=40)
                        filename = f"{os.path.splitext(filename)[0]}_{doi_suffix}.pdf"
                        output_pdf_path = os.path.join(target_dir, filename)
                    used_paths.add(output_pdf_path.lower())

                    success = False
                    source = "-"
                    skipped_existing = False

                    # 0. Lewati jika berkas PDF sudah tersedia dan valid
                    if os.path.exists(output_pdf_path) and os.path.getsize(output_pdf_path) > 1024:
                        success = True
                        source = "Sudah Ada (Lokal)"
                        skipped_existing = True

                    # 1. Coba Open Access (Cepat & Legal)
                    if not success and not self.stop_requested and oa_pdf_url:
                        ok_oa, src_oa = download_from_unpaywall(
                            raw_doi, output_pdf_path, prefetched_pdf_url=oa_pdf_url
                        )
                        if ok_oa:
                            success = True
                            source = src_oa

                    # 2. Jika bukan Open Access, coba Sci-Hub multi-mirror via Selenium
                    if not success and not self.stop_requested:
                        ok_sh, src_sh = self.download_from_scihub_selenium(raw_doi, output_pdf_path)
                        if ok_sh:
                            success = True
                            source = src_sh

                    if success and os.path.exists(output_pdf_path):
                        f_size_kb = round(os.path.getsize(output_pdf_path) / 1024, 1)
                        res_item = {
                            "No": idx,
                            "DOI": f"https://doi.org/{raw_doi}",
                            "Judul Artikel": title or "-",
                            "Folder": sub_folder or "-",
                            "Sumber": source,
                            "Status": "Berhasil",
                            "Ukuran": f"{f_size_kb} KB",
                            "Nama File": filename,
                            "Path": output_pdf_path,
                        }
                        verb = "DILEWATI (sudah ada)" if skipped_existing else f"BERHASIL diunduh via {source}"
                        self.add_log(f"[{idx}/{self.total_items}] {verb} ({f_size_kb} KB).")
                    else:
                        res_item = {
                            "No": idx,
                            "DOI": f"https://doi.org/{raw_doi}",
                            "Judul Artikel": title or "-",
                            "Folder": sub_folder or "-",
                            "Sumber": "-",
                            "Status": "Tidak Ditemukan",
                            "Ukuran": "-",
                            "Nama File": "-",
                            "Path": "",
                        }
                        self.add_log(f"[{idx}/{self.total_items}] TIDAK DITEMUKAN di Open Access maupun Sci-Hub.")

                    self.results.append(res_item)

                    if idx < self.total_items and not self.stop_requested and not skipped_existing:
                        self._interruptible_sleep(self.delay_sec)

        except Exception as e:
            self.add_log(f"Error selama proses unduh: {e}")
            self.status = f"Terjadi kesalahan: {e}"
        finally:
            self._close_driver()
            self.is_running = False
            self.is_paused = False
            self.is_captcha = False
            succ_count = sum(1 for r in self.results if r["Status"] == "Berhasil")
            if self.stop_requested:
                self.status = f"Dihentikan. {succ_count}/{len(self.results)} artikel berhasil diunduh."
            else:
                self.status = (
                    f"Selesai! {succ_count}/{self.total_items} artikel berhasil disimpan di folder "
                    f"'{self.clean_folder_name}'."
                )
            self.add_log(self.status)

    def start(self) -> None:
        if self.is_running:
            return
        self.thread = threading.Thread(target=self._worker, daemon=True)
        self.thread.start()

    def pause(self) -> None:
        if self.is_running and not self.is_paused:
            self.is_paused = True
            self.add_log("Permintaan jeda (Pause) pengunduhan diterima...")

    def resume(self) -> None:
        if self.is_running and self.is_paused:
            self.is_paused = False
            self.add_log("Permintaan lanjutkan (Resume) pengunduhan diterima...")

    def stop(self) -> None:
        self.stop_requested = True
        self.is_paused = False
        self.is_captcha = False
        self.add_log("Permintaan stop pengunduhan diterima...")
        self._close_driver()
