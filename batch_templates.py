"""
batch_templates.py
==================
Pembuatan template Excel (unduhan) dan pembacaan berkas isian (unggahan) untuk
input bulk/batch pada tab Publikasi (daftar dosen) dan Unduh Artikel (daftar DOI).
"""

import io
import os
import re
from typing import Any, Dict, List, Optional, Sequence

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.worksheet import Worksheet

from article_downloader import extract_raw_doi, sanitize_filename
from scraper_engine import clean_author_name_for_search, extract_author_id

_HEADER_FILL = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
_EXAMPLE_FILL = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
_HEADER_FONT = Font(color="FFFFFF", bold=True)
_NOTE_FONT = Font(color="64748B", italic=True)
_TITLE_FONT = Font(color="065F46", bold=True, size=14)

_RE_SCHOLAR_ID = re.compile(r"^[a-zA-Z0-9_-]{12}$")
_RE_NON_ALNUM = re.compile(r"[^a-z0-9]")

# Alias nama kolom yang dikenali (dibandingkan setelah dinormalisasi: huruf kecil, tanpa spasi/simbol)
PUBLIKASI_ID_ALIASES = (
    "idurlgooglescholar", "idurlscholar", "idurl", "idscholar", "scholarid", "googlescholarid",
    "idgooglescholar", "urlgooglescholar", "urlscholar", "authorid", "idauthor", "url", "id",
    "linkprofil", "profilscholar", "link",
)
PUBLIKASI_NAME_ALIASES = ("namadosen", "nama", "dosen", "namalengkap", "author", "name")
PUBLIKASI_AFF_ALIASES = (
    "afiliasikampus", "afiliasi", "kampus", "institusi", "universitas", "instansi", "affiliation"
)

ARTIKEL_DOI_ALIASES = ("doi", "nomordoi", "linkdoi", "urldoi", "doiartikel")
ARTIKEL_FOLDER_ALIASES = ("folderkategori", "folder", "kategori", "subfolder", "kelompok", "category")
ARTIKEL_FILENAME_ALIASES = ("namafile", "namaberkas", "filename", "judulfile", "nama")


# ==============================================================================
# 1. PEMBUATAN TEMPLATE EXCEL
# ==============================================================================

def _write_data_sheet(
    ws: Worksheet,
    headers: Sequence[str],
    examples: Sequence[Sequence[Any]],
    widths: Sequence[int],
) -> None:
    ws.append(list(headers))
    for col_idx, width in enumerate(widths, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(vertical="center")
        ws.column_dimensions[cell.column_letter].width = width
    ws.row_dimensions[1].height = 22

    for row in examples:
        ws.append(list(row))
        for col_idx in range(1, len(headers) + 1):
            ws.cell(row=ws.max_row, column=col_idx).fill = _EXAMPLE_FILL
    ws.freeze_panes = "A2"


def _write_guide_sheet(ws: Worksheet, title: str, lines: Sequence[str]) -> None:
    ws.column_dimensions["A"].width = 110
    ws.append([title])
    ws["A1"].font = _TITLE_FONT
    ws.append([""])
    for line in lines:
        ws.append([line])
        ws.cell(row=ws.max_row, column=1).alignment = Alignment(wrap_text=True, vertical="top")


def _workbook_to_bytes(wb: Workbook) -> bytes:
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_publikasi_template() -> bytes:
    """Membuat template Excel daftar dosen untuk scraping publikasi batch."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Daftar Dosen"
    _write_data_sheet(
        ws,
        headers=["No", "Nama Dosen", "ID / URL Google Scholar (Opsional)", "Afiliasi / Kampus (Opsional)"],
        examples=[
            [1, "Contoh Dosen Dengan ID", "K_X8HzoAAAAJ", ""],
            [2, "Novie Astuti Setianingsih, M.AKT", "", "IAIN Kediri"],
            [3, "Hilya Tsabita, M.Pd", "", "IAIN Kediri"],
        ],
        widths=[6, 36, 56, 28],
    )
    _write_guide_sheet(
        wb.create_sheet("Petunjuk"),
        "Petunjuk Pengisian Template Daftar Dosen",
        [
            "1. Isi satu dosen per baris pada sheet 'Daftar Dosen'. Baris contoh berwarna hijau muda boleh ditimpa atau dihapus.",
            "2. Jika sudah memiliki ID atau URL profil Google Scholar, isi pada kolom 'ID / URL Google Scholar'.",
            "3. Jika BELUM punya ID Scholar, cukup isi 'Nama Dosen' (boleh lengkap dengan gelar seperti M.Pd, M.AKT, Dr., dsb.) "
            "dan kosongkan kolom ID. Aplikasi akan membersihkan gelar otomatis dan mencarikan kandidat ID untuk Anda centang.",
            "4. Kolom 'Afiliasi / Kampus' opsional, sangat membantu menyaring kandidat jika ada nama dosen yang sama di kampus lain.",
            "5. Rentang tahun, jeda scraping, dan mode browser diatur di aplikasi dan berlaku untuk semua dosen.",
            "6. Setelah selesai mencentang kandidat ID, Anda dapat mengunduh kembali template Excel yang sudah lengkap terisi ID-nya.",
            "7. Simpan berkas (.xlsx atau .csv), lalu unggah kembali pada tab Publikasi > mode 'Unggah Template (Bulk)'.",
        ],
    )
    return _workbook_to_bytes(wb)


def build_completed_publikasi_template(
    template_rows: Sequence[Dict[str, Any]],
    resolved_by_row: Dict[int, Dict[str, Any]],
) -> bytes:
    """
    Menghasilkan berkas Excel template daftar dosen yang sudah dilengkapi dengan ID Scholar
    dan Afiliasi dari hasil pencarian yang dicentang pengguna.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Daftar Dosen"
    headers = ["No", "Nama Dosen", "ID / URL Google Scholar", "Afiliasi / Kampus"]
    widths = [6, 36, 28, 36]
    ws.append(headers)
    for col_idx, width in enumerate(widths, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(vertical="center")
        ws.column_dimensions[cell.column_letter].width = width
    ws.row_dimensions[1].height = 22

    for idx, row in enumerate(template_rows, 1):
        row_no = row.get("No", idx)
        name = row.get("Nama Dosen", "")
        name_val = "" if name in ("-", None) else str(name)
        aid = row.get("ID Scholar", "")
        aid_val = "" if aid in ("-", None) else str(aid)
        aff = row.get("Afiliasi", "")
        aff_val = "" if aff in ("-", None) else str(aff)

        if not aid_val and row_no in resolved_by_row:
            picked = resolved_by_row[row_no]
            aid_val = str(picked.get("ID Scholar") or "")
            if not aff_val and picked.get("Afiliasi") not in ("-", "", None):
                aff_val = str(picked["Afiliasi"])

        ws.append([idx, name_val, aid_val, aff_val])

    ws.freeze_panes = "A2"
    return _workbook_to_bytes(wb)


def build_artikel_template() -> bytes:
    """Membuat template Excel daftar DOI untuk pengunduhan artikel batch."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Daftar DOI"
    _write_data_sheet(
        ws,
        headers=["No", "DOI", "Folder / Kategori (Opsional)", "Nama File (Opsional)"],
        examples=[
            [1, "10.3390/su17229927", "transformasi", ""],
            [2, "https://doi.org/10.1016/j.compedu.2019.103748", "teknologi_untuk", "Graph_Technologies_K12"],
        ],
        widths=[6, 52, 32, 40],
    )
    _write_guide_sheet(
        wb.create_sheet("Petunjuk"),
        "Petunjuk Pengisian Template Daftar DOI",
        [
            "1. Isi satu artikel per baris pada sheet 'Daftar DOI'. Baris contoh berwarna hijau muda boleh ditimpa atau dihapus.",
            "2. Kolom 'DOI' WAJIB diisi. Boleh berupa DOI murni (10.xxxx/...) atau tautan https://doi.org/...",
            "3. Kolom 'Folder / Kategori' opsional. Artikel akan disimpan di subfolder tersebut, misalnya "
            "artikel/<nama_unduhan>/transformasi/. Kosongkan untuk menyimpan langsung di folder utama unduhan.",
            "4. Kolom 'Nama File' opsional. Jika kosong, nama file dibuat otomatis dari judul artikel (Crossref) dan DOI.",
            "5. DOI ganda hanya diunduh satu kali (mengikuti baris pertama yang muncul).",
            "6. Simpan berkas (.xlsx atau .csv), lalu unggah kembali pada tab Unduh Artikel > 'Unggah Dokumen'.",
        ],
    )
    return _workbook_to_bytes(wb)


# ==============================================================================
# 2. PEMBACAAN BERKAS ISIAN
# ==============================================================================

def _norm_col(name: Any) -> str:
    return _RE_NON_ALNUM.sub("", str(name).lower().replace("(opsional)", ""))


def _find_column(columns: Sequence[Any], aliases: Sequence[str], exclude: Sequence[Any] = ()) -> Optional[Any]:
    """Mencari kolom pertama yang cocok dengan alias (cocok persis didahulukan, lalu awalan)."""
    normalized = [(c, _norm_col(c)) for c in columns if c not in exclude]
    for alias in aliases:
        for col, norm in normalized:
            if norm == alias:
                return col
    for alias in aliases:
        if len(alias) < 3:
            continue
        for col, norm in normalized:
            if norm.startswith(alias):
                return col
    return None


def _clean_cell(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    return "" if s.lower() in ("nan", "none", "-") else s


def _read_table_sheets(file_bytes: bytes, filename: str) -> List[pd.DataFrame]:
    """Membaca berkas tabel (.xlsx/.xls/.csv) menjadi daftar DataFrame (sheet 'Petunjuk' diabaikan)."""
    ext = os.path.splitext(filename)[1].lower()
    if ext == ".csv":
        text = file_bytes.decode("utf-8-sig", errors="ignore")
        sep = ";" if text.count(";") > text.count(",") else ","
        return [pd.read_csv(io.StringIO(text), sep=sep, dtype=str)]
    if ext in (".xlsx", ".xls"):
        xl = pd.ExcelFile(io.BytesIO(file_bytes))
        return [
            pd.read_excel(xl, sheet_name=s, dtype=str)
            for s in xl.sheet_names
            if "petunjuk" not in s.lower()
        ]
    return []


def parse_publikasi_template(file_bytes: bytes, filename: str) -> List[Dict[str, Any]]:
    """
    Membaca berkas isian daftar dosen (.xlsx/.xls/.csv).
    Mendukung baris yang sudah memiliki ID Scholar maupun baris yang hanya berisi Nama Dosen
    (termasuk nama bergelar seperti 'Novie Astuti Setianingsih, M.AKT').
    Status baris: 'Valid', 'Perlu Cari ID', 'Duplikat', atau 'Format Tidak Dikenali'.
    """
    rows: List[Dict[str, Any]] = []
    seen_ids = set()
    seen_clean_names = set()

    for df in _read_table_sheets(file_bytes, filename):
        if df.empty:
            continue
        id_col = _find_column(df.columns, PUBLIKASI_ID_ALIASES)
        name_col = _find_column(df.columns, PUBLIKASI_NAME_ALIASES, exclude=[id_col])
        aff_col = _find_column(df.columns, PUBLIKASI_AFF_ALIASES, exclude=[id_col, name_col])

        # Fallback: berkas 1 kolom tanpa header baku (misal daftar nama dosen langsung dari Excel)
        if id_col is None and name_col is None and len(df.columns) == 1:
            only_col = df.columns[0]
            first_header = _clean_cell(only_col)
            # Sertakan header baris pertama jika ternyata bukan label judul kolom melainkan nama dosen
            extra_rows = []
            if first_header and not first_header.lower().startswith("unnamed"):
                extra_rows.append(first_header)
            extra_rows.extend(_clean_cell(v) for v in df[only_col].tolist())
            for raw_val in extra_rows:
                if not raw_val:
                    continue
                aid = extract_author_id(raw_val)
                is_id = "user=" in raw_val or bool(_RE_SCHOLAR_ID.match(aid))
                if is_id:
                    status = "Duplikat" if aid in seen_ids else "Valid"
                    if status == "Valid":
                        seen_ids.add(aid)
                    rows.append({
                        "No": len(rows) + 1,
                        "Nama Dosen": "-",
                        "Nama Bersih": "-",
                        "Afiliasi": "-",
                        "ID Scholar": aid,
                        "Status": status,
                    })
                else:
                    clean_name = clean_author_name_for_search(raw_val)
                    key = clean_name.lower()
                    status = "Duplikat" if (key and key in seen_clean_names) else ("Perlu Cari ID" if clean_name else "Format Tidak Dikenali")
                    if status == "Perlu Cari ID":
                        seen_clean_names.add(key)
                    rows.append({
                        "No": len(rows) + 1,
                        "Nama Dosen": raw_val,
                        "Nama Bersih": clean_name or "-",
                        "Afiliasi": "-",
                        "ID Scholar": "-",
                        "Status": status,
                    })
            continue

        if id_col is None and name_col is None:
            continue

        for _, rec in df.iterrows():
            raw_id = _clean_cell(rec.get(id_col)) if id_col is not None else ""
            raw_name = _clean_cell(rec.get(name_col)) if name_col is not None else ""
            raw_aff = _clean_cell(rec.get(aff_col)) if aff_col is not None else ""

            if not raw_id and not raw_name:
                continue

            clean_name = clean_author_name_for_search(raw_name) if raw_name else ""

            if raw_id:
                aid = extract_author_id(raw_id)
                looks_valid = "user=" in raw_id or bool(_RE_SCHOLAR_ID.match(aid))
                if not looks_valid:
                    # Jika user menaruh nama dosen di kolom ID, arahkan ke pencarian nama
                    if not raw_name and " " in raw_id:
                        raw_name = raw_id
                        clean_name = clean_author_name_for_search(raw_id)
                        key = clean_name.lower()
                        status = "Duplikat" if (key and key in seen_clean_names) else ("Perlu Cari ID" if clean_name else "Format Tidak Dikenali")
                        if status == "Perlu Cari ID":
                            seen_clean_names.add(key)
                        rows.append({
                            "No": len(rows) + 1,
                            "Nama Dosen": raw_name,
                            "Nama Bersih": clean_name or "-",
                            "Afiliasi": raw_aff or "-",
                            "ID Scholar": "-",
                            "Status": status,
                        })
                        continue
                    status = "Format Tidak Dikenali"
                    aid_out = "-"
                elif aid in seen_ids:
                    status = "Duplikat"
                    aid_out = aid
                else:
                    status = "Valid"
                    seen_ids.add(aid)
                    aid_out = aid

                rows.append({
                    "No": len(rows) + 1,
                    "Nama Dosen": raw_name or "-",
                    "Nama Bersih": clean_name or "-",
                    "Afiliasi": raw_aff or "-",
                    "ID Scholar": aid_out,
                    "Status": status,
                })
            else:
                key = clean_name.lower()
                if not clean_name:
                    status = "Format Tidak Dikenali"
                elif key in seen_clean_names:
                    status = "Duplikat"
                else:
                    status = "Perlu Cari ID"
                    seen_clean_names.add(key)

                rows.append({
                    "No": len(rows) + 1,
                    "Nama Dosen": raw_name,
                    "Nama Bersih": clean_name or "-",
                    "Afiliasi": raw_aff or "-",
                    "ID Scholar": "-",
                    "Status": status,
                })

    return rows


def parse_artikel_template(file_bytes: bytes, filename: str) -> Optional[List[Dict[str, Any]]]:
    """
    Membaca berkas isian daftar DOI. Mengembalikan None jika berkas tidak memiliki kolom DOI
    (agar pemanggil dapat beralih ke ekstraksi DOI bebas dari isi dokumen).
    Setiap item: {'doi', 'folder', 'filename'}.
    """
    try:
        sheets = _read_table_sheets(file_bytes, filename)
    except Exception:
        return None

    found_template = False
    items: List[Dict[str, Any]] = []
    seen = set()

    for df in sheets:
        if df.empty:
            continue
        doi_col = _find_column(df.columns, ARTIKEL_DOI_ALIASES)
        if doi_col is None:
            continue
        found_template = True
        folder_col = _find_column(df.columns, ARTIKEL_FOLDER_ALIASES, exclude=[doi_col])
        fname_col = _find_column(df.columns, ARTIKEL_FILENAME_ALIASES, exclude=[doi_col, folder_col])

        for _, rec in df.iterrows():
            raw_doi = extract_raw_doi(_clean_cell(rec.get(doi_col)))
            if not raw_doi or raw_doi.lower() in seen:
                continue
            seen.add(raw_doi.lower())
            folder = _clean_cell(rec.get(folder_col)) if folder_col is not None else ""
            fname = _clean_cell(rec.get(fname_col)) if fname_col is not None else ""
            items.append({
                "doi": raw_doi,
                "folder": sanitize_filename(folder, max_length=60) if folder else "",
                "filename": sanitize_filename(os.path.splitext(fname)[0], max_length=100) if fname else "",
            })

    return items if found_template else None
