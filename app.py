"""
app.py
======
Antarmuka Web Streamlit untuk Scraper & Analisis Publikasi Dosen (Google Scholar).
Desain modern, minimalis, palet warna hijau emerald, tanpa sidebar, dan tanpa emotikon.
"""

import io
import os
import re
import zipfile
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import plotly.express as px
import streamlit as st

from article_downloader import (
    ARTIKEL_DIR,
    DEFAULT_SCIHUB_MIRRORS,
    ArticleDownloaderJob,
    extract_dois_from_file,
    extract_dois_from_text,
    sanitize_filename,
)
from batch_templates import (
    build_artikel_template,
    build_completed_publikasi_template,
    build_publikasi_template,
    parse_artikel_template,
    parse_publikasi_template,
)
from scraper_engine import (
    OUTPUT_DIR,
    PUBLICATION_CATEGORIES,
    AuthorSearchJob,
    ScrapingJob,
    apply_hyperlinks_to_sheet,
    classify_publication_category,
    clean_doi,
    extract_author_id,
    get_active_scimago_name,
    open_output_folder,
    order_publication_columns,
    standardize_author_name,
)

# ==============================================================================
# 1. KONFIGURASI HALAMAN, KONSTANTA & GAYA VISUAL (CSS)
# ==============================================================================

st.set_page_config(
    page_title="Scraper & Pengunduh Artikel Ilmiah",
    page_icon=None,
    layout="wide",
    initial_sidebar_state="collapsed",
)

TABLE_COLUMN_CONFIG = {
    "Link Bukti Sitasi": st.column_config.LinkColumn(
        "Link Bukti Sitasi",
        help="Klik untuk membuka bukti sitasi sesuai rentang tahun di Google Scholar",
        display_text="Bukti Sitasi",
    ),
    "Link Artikel": st.column_config.LinkColumn(
        "Link Artikel",
        help="Klik untuk membuka artikel di Google Scholar",
        display_text="Buka Artikel",
    ),
    "DOI": st.column_config.LinkColumn(
        "DOI",
        help="Klik untuk membuka tautan DOI",
        display_text="Buka DOI",
    ),
}

CATEGORY_COLORS: Dict[str, str] = {
    "Jurnal Nasional": "#10B981",
    "Jurnal Nasional Terakreditasi (Sinta)": "#047857",
    "Jurnal Internasional": "#38BDF8",
    "Jurnal Internasional Bereputasi (Scopus)": "#1D4ED8",
    "Seminar Nasional": "#F59E0B",
    "Seminar Internasional": "#D97706",
    "Buku": "#8B5CF6",
    "Paten": "#EC4899",
}

_RE_SITASI_COL = re.compile(r"^Sitasi\s+(\d{4})$")
_RE_SHEET_INVALID = re.compile(r"[:\\/?*\[\]]")


def apply_custom_styles() -> None:
    """Menerapkan gaya visual kustom minimalis bertema hijau emerald tanpa sidebar."""
    st.markdown(
        """
    <style>
        /* Hilangkan Sidebar & Chrome Bawaan Streamlit */
        [data-testid="stSidebar"], [data-testid="stSidebarNav"], [data-testid="collapsedControl"],
        #MainMenu, header, footer, .stDeployButton, [data-testid="stToolbar"],
        [data-testid="stDecoration"], [data-testid="stHeader"] {
            display: none !important;
            visibility: hidden !important;
        }

        .block-container {
            padding-top: 1.5rem !important;
            padding-bottom: 2rem !important;
            max-width: 1180px !important;
            margin: 0 auto !important;
        }

        /* Header Aplikasi */
        .header-box {
            display: flex;
            justify-content: space-between;
            align-items: flex-end;
            flex-wrap: wrap;
            gap: 0.75rem;
            margin-bottom: 1.25rem;
            padding-bottom: 0.9rem;
            border-bottom: 1px solid #E2E8F0;
        }
        .main-title {
            font-size: 1.7rem;
            font-weight: 700;
            color: #065F46;
            letter-spacing: -0.025em;
            margin-bottom: 0.2rem;
            line-height: 1.2;
        }
        .subtitle {
            font-size: 0.9rem;
            color: #64748B;
            margin: 0;
            line-height: 1.45;
        }
        .db-badge {
            display: inline-block;
            background-color: #ECFDF5;
            color: #047857;
            border: 1px solid #A7F3D0;
            border-radius: 999px;
            padding: 0.25rem 0.75rem;
            font-size: 0.78rem;
            font-weight: 600;
            white-space: nowrap;
        }

        /* Label Bagian Form */
        .field-label {
            font-size: 0.9rem;
            font-weight: 600;
            color: #1E293B;
            margin-bottom: 0.35rem;
            display: inline-block;
        }

        /* Kartu Metrik (KPI) */
        [data-testid="stMetric"] {
            background-color: #F8FAFC;
            border: 1px solid #E2E8F0;
            border-radius: 10px;
            padding: 0.85rem 1rem;
            transition: border-color 0.2s ease, box-shadow 0.2s ease;
        }
        [data-testid="stMetric"]:hover {
            border-color: #A7F3D0;
            box-shadow: 0 2px 8px rgba(5, 150, 105, 0.06);
        }
        [data-testid="stMetricLabel"] {
            font-size: 0.8rem !important;
            color: #64748B !important;
            font-weight: 500 !important;
        }
        [data-testid="stMetricValue"] {
            font-size: 1.45rem !important;
            font-weight: 700 !important;
            color: #065F46 !important;
        }

        /* Kartu Kontainer Border */
        [data-testid="stVerticalBlockBorderWrapper"] {
            border-color: #E2E8F0 !important;
            border-radius: 10px !important;
        }

        /* Tombol Primer (Hijau) & Sekunder (Netral) */
        button[kind="primary"] {
            background-color: #059669 !important;
            border-color: #059669 !important;
            color: #FFFFFF !important;
            font-weight: 600 !important;
            border-radius: 8px !important;
            transition: all 0.18s ease;
        }
        button[kind="primary"]:hover {
            background-color: #047857 !important;
            border-color: #047857 !important;
        }
        button[kind="primary"]:active {
            background-color: #065F46 !important;
        }
        button[kind="secondary"] {
            background-color: #F8FAFC !important;
            border: 1px solid #CBD5E1 !important;
            color: #334155 !important;
            font-weight: 600 !important;
            border-radius: 8px !important;
            transition: all 0.18s ease;
        }
        button[kind="secondary"]:hover {
            background-color: #F1F5F9 !important;
            border-color: #94A3B8 !important;
            color: #0F172A !important;
        }

        /* Progress Bar Hijau */
        div[data-testid="stProgress"] > div > div > div > div {
            background-color: #059669 !important;
        }

        /* Tab Navigasi Hijau */
        div[data-baseweb="tab-list"] {
            gap: 0.5rem;
            border-bottom: 1px solid #E2E8F0;
        }
        button[data-baseweb="tab"] {
            font-size: 0.94rem !important;
            font-weight: 500 !important;
            color: #64748B !important;
            padding: 0.5rem 0.9rem !important;
        }
        button[data-baseweb="tab"][aria-selected="true"] {
            color: #059669 !important;
            border-bottom-color: #059669 !important;
            font-weight: 600 !important;
        }

        /* Konsol Log Monospace */
        textarea[disabled] {
            font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace !important;
            font-size: 0.8rem !important;
            line-height: 1.45 !important;
            background-color: #0F172A !important;
            color: #E2E8F0 !important;
            -webkit-text-fill-color: #E2E8F0 !important;
            border-radius: 8px !important;
            border: 1px solid #1E293B !important;
        }

        /* Notifikasi Verifikasi CAPTCHA */
        .captcha-box {
            background-color: #FFFBEB;
            border: 1px solid #F59E0B;
            border-left: 4px solid #D97706;
            border-radius: 8px;
            padding: 14px 18px;
            margin-bottom: 16px;
        }
        .captcha-title {
            color: #92400E;
            font-weight: 600;
            margin-bottom: 4px;
            font-size: 0.92rem;
        }
        .captcha-desc {
            color: #B45309;
            font-size: 0.85rem;
            margin: 0;
            line-height: 1.45;
        }

        /* Footer Copyright */
        .footer-box {
            margin-top: 2.5rem;
            padding-top: 1.15rem;
            border-top: 1px solid #E2E8F0;
            text-align: center;
            font-size: 0.84rem;
            color: #94A3B8;
            font-weight: 500;
        }
        .footer-box a {
            color: #059669 !important;
            font-weight: 600 !important;
            text-decoration: none !important;
            transition: color 0.2s ease;
        }
        .footer-box a:hover {
            color: #047857 !important;
            text-decoration: underline !important;
        }
    </style>
    """,
        unsafe_allow_html=True,
    )


def render_header() -> None:
    """Menampilkan header judul bersih aplikasi beserta informasi database aktif."""
    db_name = get_active_scimago_name()
    st.markdown(
        f"""
    <div class="header-box">
        <div>
            <div class="main-title">Scraper & Pengunduh Artikel Ilmiah</div>
            <div class="subtitle">Ekstraksi publikasi Google Scholar, klasifikasi Scopus & SINTA, analisis sitasi, dan pengunduh PDF artikel via DOI.</div>
        </div>
        <div class="db-badge">SCImagoJR: {db_name}</div>
    </div>
    """,
        unsafe_allow_html=True,
    )


def render_captcha_alert(title: str, description: str) -> None:
    """Menampilkan banner peringatan CAPTCHA yang konsisten."""
    st.markdown(
        f"""
    <div class="captcha-box">
        <div class="captcha-title">{title}</div>
        <div class="captcha-desc">{description}</div>
    </div>
    """,
        unsafe_allow_html=True,
    )


def render_log_console(logs: List[str], title: str, expanded: bool, height: int = 160) -> None:
    """Menampilkan panel log aktivitas monospace dengan auto-scroll ke baris terbaru."""
    with st.expander(f"{title} ({len(logs)})", expanded=expanded):
        log_text = "\n".join(logs[-80:]) if logs else "Belum ada aktivitas tercatat."
        st.text_area(title, value=log_text, height=height, disabled=True, label_visibility="collapsed")
        if logs and expanded:
            st.components.v1.html(
                """
                <script>
                (function scrollLogs() {
                    try {
                        const doc = window.parent.document;
                        doc.querySelectorAll('textarea[disabled]').forEach(t => {
                            t.scrollTop = t.scrollHeight;
                        });
                    } catch (e) {}
                })();
                </script>
                """,
                height=0,
                width=0,
            )


def init_session_state() -> None:
    """Menginisialisasi variabel session state Streamlit."""
    defaults: Dict[str, Any] = {
        "job": None,
        "job_was_running": False,
        "author_items": [{"id": 0, "value": "K_X8HzoAAAAJ"}],
        "next_author_id": 1,
        "dl_job": None,
        "dl_was_running": False,
        "dl_extracted_dois": [],
        "dl_item_meta": {},
        "dl_subfolder_name": "",
        "scraper_template_rows": [],
        "scraper_template_sig": None,
        "search_job": None,
        "search_was_running": False,
    }
    for key, default_val in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = default_val


# ==============================================================================
# 2. FUNGSI CACHE DATA (OPTIMASI KECEPATAN ANTARMUKA)
# ==============================================================================

@st.cache_data(show_spinner=False)
def load_excel_file_cached(file_path: str, mtime: float, filename: str) -> pd.DataFrame:
    """Membaca & menormalisasi seluruh sheet dari satu berkas Excel (di-cache berdasarkan mtime)."""
    del mtime  # digunakan sebagai cache invalidation key
    frames: List[pd.DataFrame] = []
    xl = pd.ExcelFile(file_path)
    for s_name in xl.sheet_names:
        df_sub = pd.read_excel(xl, sheet_name=s_name)
        if df_sub is None or df_sub.empty:
            continue
        if "Profil Dosen" in df_sub.columns and not df_sub["Profil Dosen"].isnull().all():
            df_sub["Profil Dosen"] = df_sub["Profil Dosen"].apply(
                lambda x: standardize_author_name(str(x)) if pd.notna(x) else "-"
            )
        else:
            raw_base = filename.replace("scholar_", "").replace(".xlsx", "")
            author_guess = s_name if len(xl.sheet_names) > 1 else raw_base.split("_")[0]
            df_sub["Profil Dosen"] = standardize_author_name(author_guess)

        if "DOI" in df_sub.columns and not df_sub["DOI"].isnull().all():
            df_sub["DOI"] = df_sub["DOI"].apply(
                lambda x: clean_doi(str(x)) if pd.notna(x) and str(x).strip() not in ("", "-") else "-"
            )
        else:
            df_sub["DOI"] = "-"

        df_sub["Sumber Berkas"] = filename
        frames.append(df_sub)
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


@st.cache_data(show_spinner=False)
def build_merged_excel_bytes(file_keys: Tuple[Tuple[str, float, str], ...]) -> bytes:
    """Menyusun berkas Excel gabungan ber-hyperlink dari daftar berkas terpilih (di-cache)."""
    frames = [load_excel_file_cached(p, mt, fn) for p, mt, fn in file_keys]
    non_empty = [f for f in frames if not f.empty]
    if not non_empty:
        return b""

    raw_df = pd.concat(non_empty, ignore_index=True)
    export_df = order_publication_columns(raw_df.copy(), exclude_cols={"Sumber Berkas"})
    export_df["No"] = range(1, len(export_df) + 1)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        export_df.to_excel(writer, sheet_name="Semua Publikasi", index=False)
        apply_hyperlinks_to_sheet(writer.sheets["Semua Publikasi"])

        if "Profil Dosen" in export_df.columns and export_df["Profil Dosen"].nunique() > 1:
            seen_sheets = {"semua publikasi"}
            for p_name, group in export_df.groupby("Profil Dosen", sort=False):
                sheet_clean = _RE_SHEET_INVALID.sub("", str(p_name)).strip()[:28] or "Dosen"
                unique_s_name = sheet_clean
                counter = 1
                while unique_s_name.lower() in seen_sheets:
                    unique_s_name = f"{sheet_clean[:25]}_{counter}"
                    counter += 1
                seen_sheets.add(unique_s_name.lower())
                group.to_excel(writer, sheet_name=unique_s_name, index=False)
                apply_hyperlinks_to_sheet(writer.sheets[unique_s_name])

    return buf.getvalue()


@st.cache_data(show_spinner=False)
def build_summary_excel_bytes(summary_df: pd.DataFrame) -> bytes:
    """Mengonversi tabel ringkasan menjadi berkas Excel di memori (di-cache)."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        summary_df.to_excel(writer, index=False, sheet_name="Ringkasan Publikasi")
        apply_hyperlinks_to_sheet(writer.sheets["Ringkasan Publikasi"])
    return buf.getvalue()


@st.cache_data(show_spinner=False)
def extract_dois_from_upload_cached(file_bytes: bytes, filename: str) -> List[str]:
    """Mengekstrak daftar DOI dari berkas unggahan (di-cache berdasarkan isi & nama file)."""
    return extract_dois_from_file(io.BytesIO(file_bytes), filename)


@st.cache_data(show_spinner=False)
def get_publikasi_template_bytes() -> bytes:
    return build_publikasi_template()


@st.cache_data(show_spinner=False)
def get_artikel_template_bytes() -> bytes:
    return build_artikel_template()


@st.cache_data(show_spinner=False)
def parse_publikasi_template_cached(file_bytes: bytes, filename: str) -> List[Dict[str, Any]]:
    return parse_publikasi_template(file_bytes, filename)


@st.cache_data(show_spinner=False)
def parse_artikel_template_cached(file_bytes: bytes, filename: str) -> Optional[List[Dict[str, Any]]]:
    return parse_artikel_template(file_bytes, filename)


@st.cache_data(show_spinner=False)
def build_articles_zip_cached(file_keys: Tuple[Tuple[str, float], ...], base_dir: str = "") -> bytes:
    """Membungkus seluruh artikel PDF terunduh ke arsip ZIP, mempertahankan struktur subfolder."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for pdf_path, _ in file_keys:
            if os.path.exists(pdf_path):
                arcname = os.path.relpath(pdf_path, base_dir) if base_dir else os.path.basename(pdf_path)
                zf.write(pdf_path, arcname=arcname)
    return buf.getvalue()


# ==============================================================================
# 3. TAB 1: SCRAPER PUBLIKASI
# ==============================================================================

def _render_manual_author_inputs(is_running: bool) -> List[str]:
    """Merender slot input ID/URL dosen manual dan mengembalikan daftar ID unik."""
    st.markdown('<span class="field-label">ID Author atau URL Google Scholar</span>', unsafe_allow_html=True)

    if not st.session_state.get("author_items"):
        st.session_state.author_items = [{"id": 0, "value": "K_X8HzoAAAAJ"}]
        st.session_state.next_author_id = 1

    is_multiple = len(st.session_state.author_items) > 1

    for i, item in enumerate(st.session_state.author_items):
        if is_multiple:
            c_num, c_field, c_del = st.columns([0.55, 8.65, 0.8])
            with c_num:
                st.markdown(
                    f"<div style='padding-top: 9px; font-weight: 600; color: #065F46;'>#{i + 1}</div>",
                    unsafe_allow_html=True,
                )
            with c_field:
                item["value"] = st.text_input(
                    f"ID Author / URL #{i + 1}",
                    value=item.get("value", ""),
                    key=f"author_input_{item['id']}",
                    placeholder=f"Contoh ID atau URL profil dosen ke-{i + 1}...",
                    disabled=is_running,
                    label_visibility="collapsed",
                )
            with c_del:
                if st.button("Hapus", key=f"btn_del_{item['id']}", disabled=is_running, help=f"Hapus slot dosen #{i + 1}"):
                    st.session_state.author_items = [
                        it for it in st.session_state.author_items if it["id"] != item["id"]
                    ]
                    if not st.session_state.author_items:
                        st.session_state.author_items = [{"id": st.session_state.next_author_id, "value": ""}]
                        st.session_state.next_author_id += 1
                    st.rerun()
        else:
            item["value"] = st.text_input(
                "ID Author atau URL Google Scholar",
                value=item.get("value", ""),
                key=f"author_input_{item['id']}",
                placeholder="Contoh: K_X8HzoAAAAJ atau link profil Google Scholar",
                help="Masukkan ID author atau URL profil lengkap Google Scholar.",
                disabled=is_running,
                label_visibility="collapsed",
            )

    if st.button("+ Tambah ID / URL", disabled=is_running, help="Tambah slot profil dosen lain untuk scraping batch"):
        st.session_state.author_items.append({"id": st.session_state.next_author_id, "value": ""})
        st.session_state.next_author_id += 1
        st.rerun()

    gathered_ids: List[str] = []
    for it in st.session_state.author_items:
        raw_val = it.get("value", "").strip()
        for token in raw_val.replace(",", "\n").split("\n"):
            clean = token.strip()
            if clean:
                aid = extract_author_id(clean)
                if aid and aid not in gathered_ids:
                    gathered_ids.append(aid)
    return gathered_ids


def _render_template_author_inputs(is_running: bool) -> List[str]:
    """Merender unduh template, unggah berkas isian, pencarian ID otomatis via nama, dan verifikasi centang."""
    search_job: Optional[AuthorSearchJob] = st.session_state.get("search_job")
    is_searching = bool(search_job and search_job.is_running and not search_job.stop_requested)
    controls_disabled = is_running or is_searching

    col_info, col_tpl = st.columns([3, 1.2])
    with col_info:
        st.markdown('<span class="field-label">Unggah Daftar Dosen (Bulk)</span>', unsafe_allow_html=True)
        st.caption(
            "Unduh template, isi ID Scholar atau cukup Nama Dosen saja (boleh lengkap dengan gelar), lalu unggah (.xlsx / .csv)."
        )
    with col_tpl:
        st.download_button(
            "Unduh Template",
            data=get_publikasi_template_bytes(),
            file_name="template_daftar_dosen.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="btn_tpl_publikasi",
        )

    uploaded = st.file_uploader(
        "Unggah berkas daftar dosen",
        type=["xlsx", "xls", "csv"],
        disabled=controls_disabled,
        key="scraper_template_upload",
        label_visibility="collapsed",
    )
    if uploaded is not None:
        file_bytes = uploaded.getvalue()
        sig = (uploaded.name, len(file_bytes))
        if st.session_state.get("scraper_template_sig") != sig:
            try:
                st.session_state.scraper_template_rows = parse_publikasi_template_cached(
                    file_bytes, uploaded.name
                )
            except Exception as ex:
                st.error(f"Gagal membaca berkas `{uploaded.name}`: {ex}")
                st.session_state.scraper_template_rows = []
            st.session_state.scraper_template_sig = sig
            # Reset hasil pencarian ID sebelumnya saat berkas baru diunggah
            st.session_state.search_job = None
            st.session_state.search_was_running = False
            search_job = None
            is_searching = False

        if not st.session_state.scraper_template_rows:
            st.warning(
                "Tidak ditemukan kolom Nama Dosen maupun ID / URL Google Scholar pada berkas. "
                "Pastikan menggunakan template yang disediakan."
            )

    rows: List[Dict[str, Any]] = st.session_state.get("scraper_template_rows") or []
    if not rows:
        return []

    valid_ids = [r["ID Scholar"] for r in rows if r["Status"] == "Valid"]
    need_search_rows = [r for r in rows if r["Status"] == "Perlu Cari ID"]
    n_dup = sum(1 for r in rows if r["Status"] == "Duplikat")
    n_bad = sum(1 for r in rows if r["Status"] == "Format Tidak Dikenali")

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Siap (Ada ID)", len(valid_ids))
    m2.metric("Perlu Cari ID", len(need_search_rows))
    m3.metric("Duplikat", n_dup)
    m4.metric("Tidak Dikenali", n_bad)

    st.dataframe(
        pd.DataFrame(rows),
        use_container_width=True,
        hide_index=True,
        height=min(38 + 35 * len(rows), 240),
        column_config={
            "Nama Bersih": st.column_config.TextColumn(
                "Nama Bersih", help="Nama hasil pembersihan gelar yang dipakai untuk pencarian Google Scholar."
            ),
            "Status": st.column_config.TextColumn(
                "Status", help="Valid = siap scrape; Perlu Cari ID = cari profil otomatis via nama."
            ),
        },
    )

    checked_ids: List[str] = []

    # Bagian Pencarian ID Google Scholar Berdasarkan Nama (jika ada baris tanpa ID)
    if need_search_rows:
        st.markdown("<div style='height: 0.35rem;'></div>", unsafe_allow_html=True)
        with st.container(border=True):
            st.markdown(
                '<span class="field-label">Pencarian ID Scholar Berdasarkan Nama</span>',
                unsafe_allow_html=True,
            )
            col_aff, col_btn = st.columns([2.2, 1.3])
            with col_aff:
                aff_filter = st.text_input(
                    "Filter Afiliasi / Kampus (Opsional)",
                    placeholder="Contoh: IAIN Kediri, UIN, UNESA (memprioritaskan kandidat sekampus)",
                    disabled=controls_disabled,
                    key="search_aff_filter",
                    label_visibility="collapsed",
                )
            with col_btn:
                if not is_searching:
                    if st.button(
                        f"Cari ID Scholar ({len(need_search_rows)} Dosen)",
                        type="secondary",
                        use_container_width=True,
                        disabled=is_running,
                        key="btn_start_author_search",
                    ):
                        entries = [
                            {
                                "row_no": r["No"],
                                "raw_name": r["Nama Dosen"],
                                "clean_name": r["Nama Bersih"],
                                "affiliation": "" if r.get("Afiliasi") in ("-", None) else str(r["Afiliasi"]),
                            }
                            for r in need_search_rows
                        ]
                        new_search = AuthorSearchJob(
                            entries=entries,
                            default_affiliation=aff_filter,
                            browser_mode="auto",
                            max_candidates=3,
                            delay_sec=1.5,
                        )
                        st.session_state.search_job = new_search
                        st.session_state.search_was_running = True
                        new_search.start()
                        st.rerun()
                else:
                    if st.button(
                        "Hentikan Pencarian ID",
                        type="secondary",
                        use_container_width=True,
                        key="btn_stop_author_search",
                    ):
                        if search_job:
                            search_job.stop()
                            st.session_state.search_was_running = False
                            st.rerun()

            if search_job:
                @st.fragment(run_every="1s" if is_searching else None)
                def render_search_monitor() -> None:
                    cur_s: Optional[AuthorSearchJob] = st.session_state.get("search_job")
                    if not cur_s:
                        return
                    if st.session_state.get("search_was_running", False) and (
                        not cur_s.is_running or cur_s.stop_requested
                    ):
                        st.session_state.search_was_running = False
                        st.rerun(scope="app")

                    if cur_s.is_captcha:
                        render_captcha_alert(
                            "Verifikasi Robot (CAPTCHA) Terdeteksi Saat Mencari Profil",
                            "Selesaikan verifikasi CAPTCHA di jendela Google Chrome agar pencarian ID otomatis berlanjut.",
                        )

                    if cur_s.is_running and not cur_s.stop_requested:
                        pct = min(1.0, max(0.0, cur_s.current_idx / max(1, cur_s.total_items)))
                        st.progress(pct, text=f"{int(pct * 100)}% ({cur_s.current_idx}/{cur_s.total_items}) — {cur_s.status}")
                    else:
                        st.caption(cur_s.status)

                    render_log_console(
                        cur_s.logs,
                        title="Log Pencarian ID Scholar",
                        expanded=bool(cur_s.is_running and not cur_s.stop_requested),
                        height=120,
                    )

                render_search_monitor()

                if not is_searching and search_job.candidates:
                    st.markdown("**Verifikasi & Centang Profil yang Sesuai:**")
                    cand_df = pd.DataFrame(search_job.candidates)
                    edited_df = st.data_editor(
                        cand_df,
                        use_container_width=True,
                        hide_index=True,
                        height=min(38 + 35 * len(cand_df), 320),
                        disabled=[
                            "No Baris",
                            "Nama di Template",
                            "Nama di Scholar",
                            "Afiliasi",
                            "Sitasi",
                            "ID Scholar",
                            "Profil",
                        ],
                        column_config={
                            "Pilih": st.column_config.CheckboxColumn("Pilih", help="Centang profil yang benar"),
                            "No Baris": st.column_config.NumberColumn("Baris", width="small"),
                            "Sitasi": st.column_config.NumberColumn("Sitasi", width="small"),
                            "Profil": st.column_config.LinkColumn(
                                "Profil", help="Buka profil Google Scholar di tab baru", display_text="Buka Profil"
                            ),
                        },
                        key=f"author_search_editor_{id(search_job)}",
                    )

                    picked_df = edited_df[edited_df["Pilih"] == True]  # noqa: E712
                    resolved_by_row: Dict[int, Dict[str, Any]] = {}
                    for _, pr in picked_df.iterrows():
                        aid = str(pr["ID Scholar"]).strip()
                        rno = int(pr["No Baris"])
                        if aid and aid not in checked_ids:
                            checked_ids.append(aid)
                        if rno not in resolved_by_row and aid:
                            resolved_by_row[rno] = {
                                "ID Scholar": aid,
                                "Afiliasi": str(pr.get("Afiliasi", "")),
                            }

                    col_sum, col_dl_done = st.columns([2.2, 1.5])
                    with col_sum:
                        st.caption(
                            f"Tercentang: **{len(checked_ids)} ID Scholar** dari hasil pencarian. "
                            f"Anda bisa langsung klik **Mulai Scraping** di bawah, atau simpan template lengkapnya."
                        )
                    with col_dl_done:
                        completed_bytes = build_completed_publikasi_template(rows, resolved_by_row)
                        st.download_button(
                            "Unduh Template Lengkap (.xlsx)",
                            data=completed_bytes,
                            file_name="template_daftar_dosen_lengkap.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="btn_dl_completed_template",
                            help="Unduh ulang template Excel yang sudah terisi otomatis dengan ID Scholar pilihan Anda.",
                        )

                if not is_searching and search_job.not_found:
                    with st.expander(f"Tidak Ditemukan di Google Scholar ({len(search_job.not_found)} Nama)", expanded=False):
                        st.dataframe(pd.DataFrame(search_job.not_found), use_container_width=True, hide_index=True)

    # Gabungkan ID yang sudah ada di template + ID yang baru dicentang (unik berurutan)
    combined_ids: List[str] = []
    for aid in valid_ids + checked_ids:
        if aid and aid not in combined_ids:
            combined_ids.append(aid)

    if n_bad:
        st.caption("Baris berstatus 'Format Tidak Dikenali' tidak akan diproses. Periksa kembali berkas Anda.")
    return combined_ids


def render_scraper_tab() -> None:
    """Merender tab formulir input dan monitor real-time scraping publikasi."""
    job: Optional[ScrapingJob] = st.session_state.job
    is_running = bool(job and job.is_running and not job.stop_requested)

    with st.container(border=True):
        author_mode = st.radio(
            "Metode Input Dosen",
            options=["Input Manual", "Unggah Template (Bulk)"],
            horizontal=True,
            disabled=is_running,
            key="scraper_input_mode",
            label_visibility="collapsed",
        )

        if author_mode == "Input Manual":
            gathered_ids = _render_manual_author_inputs(is_running)
        else:
            gathered_ids = _render_template_author_inputs(is_running)

        st.markdown("<div style='height: 0.4rem;'></div>", unsafe_allow_html=True)

        col_y1, col_y2, col_lim = st.columns(3)
        with col_y1:
            start_year = st.number_input("Tahun Mulai", min_value=1990, max_value=2030, value=2023, step=1, disabled=is_running)
            speed_option = st.selectbox(
                "Jeda Scraping",
                options=[
                    "Santai / Aman (2.0 - 3.5 detik)",
                    "Standar (1.5 - 2.5 detik)",
                    "Cepat (0.8 - 1.5 detik)",
                ],
                index=0,
                disabled=is_running,
            )
        with col_y2:
            end_year = st.number_input("Tahun Akhir", min_value=1990, max_value=2030, value=2026, step=1, disabled=is_running)
            browser_mode_display = st.selectbox(
                "Tampilan Browser",
                options=[
                    "Muncul Jika CAPTCHA Saja (Otomatis)",
                    "Selalu Tampak",
                    "Headless Penuh",
                ],
                index=0,
                disabled=is_running,
                help="Browser berjalan tenang di latar belakang dan hanya muncul jika Google meminta verifikasi CAPTCHA.",
            )
        with col_lim:
            max_pubs = st.number_input(
                "Batas Artikel per Dosen (0 = Semua)",
                min_value=0,
                max_value=5000,
                value=0,
                step=5,
                help="Isi angka (misal 5 atau 10) untuk pengujian cepat per profil dosen.",
                disabled=is_running,
            )

        speed_map = {
            "Santai": (2.0, 3.5),
            "Standar": (1.5, 2.5),
            "Cepat": (0.8, 1.5),
        }
        min_delay, max_delay = next(
            (v for k, v in speed_map.items() if speed_option.startswith(k)),
            (2.0, 3.5),
        )

        if "CAPTCHA" in browser_mode_display:
            browser_mode = "auto"
        elif "Selalu Tampak" in browser_mode_display:
            browser_mode = "tampak"
        else:
            browser_mode = "headless"

        st.markdown("<div style='height: 0.35rem;'></div>", unsafe_allow_html=True)

        search_active = bool(
            st.session_state.get("search_job")
            and st.session_state.search_job.is_running
            and not st.session_state.search_job.stop_requested
        )

        if not is_running:
            btn_label = f"Mulai Scraping Batch ({len(gathered_ids)} Dosen)" if len(gathered_ids) > 1 else "Mulai Scraping"
            if st.button(
                btn_label,
                type="primary",
                use_container_width=True,
                disabled=(not gathered_ids) or search_active,
            ):
                if start_year > end_year:
                    st.error("Tahun mulai tidak boleh lebih besar dari tahun akhir.")
                else:
                    if not gathered_ids:
                        st.error("Silakan masukkan minimal 1 ID Author atau URL Google Scholar yang valid.")
                    else:
                        if job and job.thread and job.thread.is_alive():
                            job.stop(wait=True, timeout=2.5)
                            job.is_running = False

                        new_job = ScrapingJob(
                            author_id=gathered_ids if len(gathered_ids) > 1 else gathered_ids[0],
                            start_year=int(start_year),
                            end_year=int(end_year),
                            browser_mode=browser_mode,
                            min_delay=min_delay,
                            max_delay=max_delay,
                            max_pubs=int(max_pubs) if max_pubs > 0 else None,
                        )
                        st.session_state.job = new_job
                        st.session_state.job_was_running = True
                        new_job.start()
                        st.rerun()
        else:
            is_paused = bool(job and getattr(job, "is_paused", False))
            c_pause, c_stop = st.columns(2)
            with c_pause:
                if is_paused:
                    if st.button("Lanjutkan", type="primary", use_container_width=True, key="btn_resume_scrape"):
                        job.resume()  # type: ignore[union-attr]
                        st.rerun()
                else:
                    if st.button("Jeda (Pause)", type="secondary", use_container_width=True, key="btn_pause_scrape"):
                        job.pause()  # type: ignore[union-attr]
                        st.rerun()
            with c_stop:
                if st.button("Berhenti", type="secondary", use_container_width=True, key="btn_stop_scrape"):
                    if job:
                        job.stop(wait=False)
                        st.session_state.job_was_running = False
                        st.rerun()

    st.markdown("<div style='height: 0.5rem;'></div>", unsafe_allow_html=True)

    @st.fragment(run_every="1s" if is_running else None)
    def render_live_monitor() -> None:
        current_job: Optional[ScrapingJob] = st.session_state.job

        if not current_job:
            st.info("Masukkan ID Author dan tentukan parameter di atas, lalu klik Mulai Scraping.")
            return

        if st.session_state.get("job_was_running", False) and (not current_job.is_running or current_job.stop_requested):
            st.session_state.job_was_running = False
            st.rerun(scope="app")

        if current_job.is_captcha:
            render_captcha_alert(
                "Verifikasi Robot Terdeteksi di Google Chrome",
                "Google meminta verifikasi CAPTCHA. Jendela Google Chrome telah otomatis dimunculkan ke layar. "
                "Silakan selesaikan verifikasi di Chrome agar proses scraping otomatis berlanjut.",
            )

        is_batch = getattr(current_job, "is_batch", False)

        col_m1, col_m2, col_m3, col_m4 = st.columns(4)
        with col_m1:
            status_text = (
                "Berhenti"
                if current_job.stop_requested
                else ("Dijeda" if getattr(current_job, "is_paused", False) else ("Berjalan" if current_job.is_running else "Selesai"))
            )
            st.metric("Status", status_text)
        with col_m2:
            if is_batch:
                st.metric("Dosen Diproses", f"{current_job.current_author_idx} / {current_job.total_authors}")
            else:
                st.metric("Artikel Diproses", f"{current_job.current_idx} / {current_job.total_pubs or '-'}")
        with col_m3:
            st.metric("Data Tersimpan", len(current_job.records))
        with col_m4:
            range_key = "Total Sitasi Periode"
            total_range_cites = sum(r.get(range_key, 0) for r in current_job.records if range_key in r)
            if total_range_cites == 0:
                range_key_alt = f"Total Sitasi ({current_job.start_year}-{current_job.end_year})"
                total_range_cites = sum(r.get(range_key_alt, 0) for r in current_job.records if range_key_alt in r)
            st.metric(f"Sitasi ({current_job.start_year}–{current_job.end_year})", total_range_cites)

        # Progress Bar
        if is_batch and current_job.total_authors > 0:
            a_done = max(0, current_job.current_author_idx - 1)
            pub_pct = (current_job.current_idx / max(1, current_job.total_pubs)) if current_job.total_pubs > 0 else 0
            total_pct = min(1.0, max(0.0, (a_done + pub_pct) / current_job.total_authors))
            curr_author_tag = getattr(current_job.active_scraper, "author_name", current_job.author_id)
            title_snippet = f" — {current_job.current_title[:38]}..." if current_job.current_title else ""
            bar_text = (
                f"{int(total_pct * 100)}% — Dosen {current_job.current_author_idx}/{current_job.total_authors} "
                f"({curr_author_tag}) | Artikel {current_job.current_idx}/{current_job.total_pubs or '-'}{title_snippet}"
            )
            st.progress(total_pct, text=bar_text)
        elif current_job.total_pubs > 0:
            pct = min(1.0, current_job.current_idx / current_job.total_pubs)
            title_text = f" — {current_job.current_title[:55]}..." if current_job.current_title else ""
            st.progress(pct, text=f"{int(pct * 100)}% ({current_job.current_idx}/{current_job.total_pubs}){title_text}")
        elif current_job.is_running and not current_job.stop_requested:
            st.progress(0.0, text=current_job.status or "Memulai proses...")

        render_log_console(
            current_job.logs,
            title="Log Aktivitas",
            expanded=bool(current_job.is_running and not current_job.stop_requested),
            height=165,
        )

        if current_job.records:
            if is_batch:
                st.markdown(f"#### Hasil Scraping Batch ({len(current_job.batch_results)} Dosen — Berkas Terpisah)")
                summary_data = [
                    {
                        "No": b["index"],
                        "Nama Dosen": b["author_name"],
                        "ID Scholar": b["author_id"],
                        "Jumlah Artikel": b["total_pubs"],
                        "Nama Berkas": b["filename"],
                    }
                    for b in current_job.batch_results
                ]
                if summary_data:
                    st.dataframe(pd.DataFrame(summary_data), use_container_width=True, hide_index=True)

                if current_job.batch_results:
                    author_names = [b["author_name"] for b in current_job.batch_results]
                    sel_author = st.selectbox("Pilih Dosen untuk Pratinjau Publikasi:", options=author_names)
                    sel_item = next((b for b in current_job.batch_results if b["author_name"] == sel_author), None)
                    if sel_item and sel_item.get("records"):
                        st.caption(f"Lokasi berkas: `{sel_item.get('xlsx_file')}`")
                        st.dataframe(
                            pd.DataFrame(sel_item["records"]),
                            column_config=TABLE_COLUMN_CONFIG,
                            use_container_width=True,
                            height=280,
                            hide_index=True,
                        )

                if st.button("Buka Folder Hasil", key="btn_open_batch_sep", use_container_width=True):
                    open_output_folder(OUTPUT_DIR)
                    st.toast("Folder 'hasil_scraping' telah dibuka.")
            else:
                author_display = getattr(current_job, "author_name", current_job.author_id)
                fallback_name = f"{current_job.author_id}_{current_job.start_year}_{current_job.end_year}.xlsx".lower()
                filename_display = getattr(current_job, "filename", fallback_name)
                file_path_display = getattr(current_job, "xlsx_file", f"{OUTPUT_DIR}/{filename_display}")

                st.markdown(f"#### Data Publikasi: {author_display}")
                st.caption(f"Lokasi berkas: `{file_path_display}`")
                st.dataframe(
                    pd.DataFrame(current_job.records),
                    column_config=TABLE_COLUMN_CONFIG,
                    use_container_width=True,
                    height=320,
                    hide_index=True,
                )

                if st.button("Buka Folder Hasil", key="btn_open_single", use_container_width=True):
                    open_output_folder(OUTPUT_DIR)
                    st.toast("Folder 'hasil_scraping' telah dibuka.")

    render_live_monitor()


# ==============================================================================
# 4. TAB 2: ANALISIS PUBLIKASI & SITASI
# ==============================================================================

def build_summary_table(df: pd.DataFrame, years: List[int]) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Menyusun matriks tabel standar akreditasi secara vektorisasi (cepat) dan dataframe numerik."""
    cats = df["Kategori Publikasi"].where(df["Kategori Publikasi"].isin(PUBLICATION_CATEGORIES))
    if cats.isna().any():
        missing_mask = cats.isna()
        cats = cats.copy()
        cats.loc[missing_mask] = df.loc[missing_mask].apply(classify_publication_category, axis=1)

    valid_mask = df["Clean_Year"].isin(years)
    ct = pd.crosstab(cats[valid_mask], df.loc[valid_mask, "Clean_Year"].astype(int))
    ct = ct.reindex(index=PUBLICATION_CATEGORIES, columns=years, fill_value=0)

    numeric_df = ct.copy()
    numeric_df.columns = [str(y) for y in years]
    numeric_df["Total"] = numeric_df.sum(axis=1)
    numeric_df.insert(0, "Jenis Publikasi", numeric_df.index)
    numeric_df = numeric_df.reset_index(drop=True)

    col_totals = {str(y): int(ct[y].sum()) for y in years}
    grand_total = sum(col_totals.values())
    total_row = {"Jenis Publikasi": "Total", **col_totals, "Total": grand_total}
    numeric_df = pd.concat([numeric_df, pd.DataFrame([total_row])], ignore_index=True)

    display_df = numeric_df.copy()
    year_str_cols = [str(y) for y in years]
    last_idx = len(display_df) - 1
    for col in year_str_cols:
        display_df[col] = [
            "-" if (idx < last_idx and val == 0) else str(int(val))
            for idx, val in enumerate(numeric_df[col])
        ]
    display_df["Total"] = numeric_df["Total"].astype(int).astype(str)

    return display_df, numeric_df


def _style_chart(fig: Any, height: int = 380, margin: Optional[Dict[str, int]] = None) -> Any:
    """Menerapkan gaya visual konsisten dan bersih pada grafik Plotly."""
    fig.update_layout(
        height=height,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="sans-serif", color="#1E293B", size=12),
        title_font=dict(size=14, color="#0F172A"),
        margin=margin or dict(t=45, b=40, l=35, r=20),
        xaxis=dict(gridcolor="#F1F5F9", zerolinecolor="#E2E8F0"),
        yaxis=dict(gridcolor="#F1F5F9", zerolinecolor="#E2E8F0"),
    )
    return fig


def _scan_output_excel_files() -> List[Dict[str, Any]]:
    """Memindai berkas Excel di folder hasil scraping dan mengurutkannya dari terbaru."""
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    found_files: Dict[str, str] = {}
    for folder in (OUTPUT_DIR, "hasil_sitasi"):
        if os.path.isdir(folder):
            for fname in os.listdir(folder):
                if fname.endswith(".xlsx") and not fname.startswith("~$") and fname not in found_files:
                    found_files[fname] = os.path.join(folder, fname)

    file_items: List[Dict[str, Any]] = []
    for f_name, full_path in found_files.items():
        try:
            stat = os.stat(full_path)
            mod_time = datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M")
            size_kb = round(stat.st_size / 1024, 1)
            file_items.append({
                "filename": f_name,
                "path": full_path,
                "label": f"{f_name} ({size_kb} KB — {mod_time})",
                "mtime": stat.st_mtime,
            })
        except OSError:
            continue
    file_items.sort(key=lambda x: x["mtime"], reverse=True)
    return file_items


def render_analytics_tab() -> None:
    """Merender tab analisis publikasi & sitasi dengan dukungan multi-file dan cache cepat."""
    col_a_head, col_a_act = st.columns([2.7, 1.3])
    with col_a_head:
        st.markdown("### Analisis Publikasi & Sitasi")
        st.write(
            "Analisis publikasi dosen langsung dari berkas Excel di folder hasil scraping. "
            "Anda dapat memilih beberapa berkas sekaligus."
        )
    with col_a_act:
        if st.button(
            "Buka Folder Hasil",
            key="btn_open_folder_analytics",
            use_container_width=True,
            help="Buka folder hasil_scraping langsung di komputer",
        ):
            open_output_folder(OUTPUT_DIR)
            st.toast("Folder 'hasil_scraping' telah dibuka.")
        btn_download_excel_placeholder = st.empty()

    file_items = _scan_output_excel_files()
    if not file_items:
        st.info(
            "Belum ada berkas Excel di folder `hasil_scraping/`. "
            "Silakan jalankan penarikan publikasi pada tab Publikasi terlebih dahulu."
        )
        return

    all_file_labels = [item["label"] for item in file_items]
    label_to_item = {item["label"]: item for item in file_items}

    def on_select_all_toggle() -> None:
        if st.session_state.get("analytics_select_all_files", False):
            st.session_state["analytics_multiselect_files"] = all_file_labels
        else:
            st.session_state["analytics_multiselect_files"] = [all_file_labels[0]] if all_file_labels else []

    col_ctrl1, col_ctrl2 = st.columns([3.8, 1.2])
    with col_ctrl2:
        st.markdown("<div style='padding-top: 28px;'></div>", unsafe_allow_html=True)
        st.checkbox("Pilih Semua", value=False, key="analytics_select_all_files", on_change=on_select_all_toggle)
    with col_ctrl1:
        selected_labels = st.multiselect(
            "Pilih Berkas Excel untuk Dianalisis (Bisa Lebih dari 1):",
            options=all_file_labels,
            default=[all_file_labels[0]],
            key="analytics_multiselect_files",
            help="Pilih satu atau beberapa berkas Excel hasil scraping untuk digabung dan dianalisis bersama.",
        )

    if not selected_labels:
        st.warning("Silakan pilih minimal 1 berkas Excel untuk menampilkan analisis.")
        return

    # Muat seluruh berkas terpilih dari cache
    dfs: List[pd.DataFrame] = []
    file_keys: List[Tuple[str, float, str]] = []
    for lbl in selected_labels:
        f_info = label_to_item[lbl]
        try:
            df_loaded = load_excel_file_cached(f_info["path"], f_info["mtime"], f_info["filename"])
            if not df_loaded.empty:
                dfs.append(df_loaded)
                file_keys.append((f_info["path"], f_info["mtime"], f_info["filename"]))
        except Exception as ex:
            st.error(f"Gagal membaca berkas `{f_info['filename']}`: {ex}")

    if not dfs:
        st.warning("Tidak ada data publikasi yang berhasil dimuat dari berkas yang dipilih.")
        return

    raw_df = pd.concat(dfs, ignore_index=True)

    # Tombol unduh Excel gabungan (di-cache berdasarkan file_keys)
    merged_excel_bytes = build_merged_excel_bytes(tuple(file_keys))
    ts_now = datetime.now().strftime("%Y%m%d_%H%M%S")
    if len(selected_labels) > 1:
        merged_dl_name = f"gabungan_{len(selected_labels)}_berkas_{ts_now}.xlsx".lower()
        dl_btn_label = f"Unduh {len(selected_labels)} Berkas (.xlsx)"
    else:
        single_base = selected_labels[0].split(" (")[0].replace(".xlsx", "")
        merged_dl_name = f"{single_base}_{ts_now}.xlsx".lower()
        dl_btn_label = "Unduh Berkas (.xlsx)"

    btn_download_excel_placeholder.download_button(
        label=dl_btn_label,
        data=merged_excel_bytes,
        file_name=merged_dl_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        type="primary",
        key="btn_download_selected_excel",
        help="Unduh data seluruh berkas Excel yang dipilih dalam satu file Excel (.xlsx)",
    )

    analytics_df = raw_df.copy()
    if "Profil Dosen" in analytics_df.columns and analytics_df["Profil Dosen"].nunique() > 1:
        dosen_opts = ["Semua Dosen (Gabungan)"] + sorted(str(x) for x in analytics_df["Profil Dosen"].dropna().unique())
        selected_dosen_filter = st.selectbox("Filter Dosen untuk Analisis:", options=dosen_opts, key="analytics_dosen_filter")
        if selected_dosen_filter != "Semua Dosen (Gabungan)":
            analytics_df = analytics_df[analytics_df["Profil Dosen"] == selected_dosen_filter].copy()

    if "Kategori Publikasi" not in analytics_df.columns or analytics_df["Kategori Publikasi"].isnull().any():
        analytics_df["Kategori Publikasi"] = analytics_df.apply(classify_publication_category, axis=1)

    year_col = "Tahun" if "Tahun" in analytics_df.columns else ("Tahun Terbit" if "Tahun Terbit" in analytics_df.columns else None)
    if year_col:
        analytics_df["Clean_Year"] = pd.to_numeric(analytics_df[year_col], errors="coerce")
    elif "Tanggal Terbit" in analytics_df.columns:
        extracted_y = analytics_df["Tanggal Terbit"].astype(str).str.extract(r"\b(20\d{2}|19\d{2})\b")[0]
        analytics_df["Clean_Year"] = pd.to_numeric(extracted_y, errors="coerce")
    else:
        analytics_df["Clean_Year"] = pd.NA

    year_cols = sorted(
        (c for c in analytics_df.columns if _RE_SITASI_COL.match(str(c))),
        key=lambda c: int(_RE_SITASI_COL.match(str(c)).group(1)),  # type: ignore[union-attr]
    )

    if "Total Sitasi Periode" in analytics_df.columns:
        range_col = "Total Sitasi Periode"
    else:
        range_cols = [c for c in analytics_df.columns if "Total Sitasi (" in str(c)]
        range_col = range_cols[0] if range_cols else None

    if "Total Sitasi (All)" in analytics_df.columns:
        lifetime_col = "Total Sitasi (All)"
    else:
        lifetime_col = "Total Sitasi (Sepanjang Masa)" if "Total Sitasi (Sepanjang Masa)" in analytics_df.columns else None

    title_col = "Judul Publikasi" if "Judul Publikasi" in analytics_df.columns else "Judul"

    st.markdown("---")

    # Ringkasan KPI
    kpi1, kpi2, kpi3, kpi4 = st.columns(4)
    tot_range = int(pd.to_numeric(analytics_df[range_col], errors="coerce").sum()) if range_col else 0
    tot_life = int(pd.to_numeric(analytics_df[lifetime_col], errors="coerce").sum()) if lifetime_col else 0
    avg_cites = round(tot_range / len(analytics_df), 1) if len(analytics_df) > 0 else 0
    with kpi1:
        st.metric("Total Publikasi", f"{len(analytics_df):,}")
    with kpi2:
        st.metric("Total Sitasi Periode", f"{tot_range:,}")
    with kpi3:
        st.metric("Total Sitasi Keseluruhan", f"{tot_life:,}")
    with kpi4:
        st.metric("Rata-rata Sitasi / Publikasi", avg_cites)

    st.markdown("---")

    # Tabel Standar Akreditasi
    st.markdown("#### Tabel Ringkasan Jenis Publikasi")
    st.caption("Matriks baku publikasi berdasarkan klasifikasi akreditasi jurnal, seminar, buku, dan paten.")

    valid_years = sorted(int(y) for y in analytics_df["Clean_Year"].dropna().unique() if 1990 <= y <= 2035)
    cite_years = sorted(int(_RE_SITASI_COL.match(str(c)).group(1)) for c in year_cols)  # type: ignore[union-attr]

    if cite_years:
        target_year_range = list(range(min(cite_years), max(cite_years) + 1))
    elif valid_years:
        target_year_range = [2023, 2024, 2025, 2026] if any(2023 <= y <= 2026 for y in valid_years) else valid_years[-4:]
    else:
        target_year_range = [2023, 2024, 2025, 2026]

    has_wider_years = bool(valid_years and (min(valid_years) < min(target_year_range) or max(valid_years) > max(target_year_range)))
    year_filter_mode = st.radio(
        "Pilihan Kolom Tahun:",
        options=[
            f"Tahun Target ({min(target_year_range)} - {max(target_year_range)})",
            f"Semua Tahun dalam Berkas ({min(valid_years)} - {max(valid_years)})"
            if has_wider_years
            else f"Semua Tahun ({min(target_year_range)} - {max(target_year_range)})",
        ],
        horizontal=True,
        key="analytics_year_filter_mode",
    )
    selected_table_years = (
        list(range(min(valid_years), max(valid_years) + 1))
        if ("Semua Tahun dalam Berkas" in year_filter_mode and valid_years)
        else target_year_range
    )

    summary_display_df, summary_numeric_df = build_summary_table(analytics_df, selected_table_years)
    st.dataframe(summary_display_df, use_container_width=True, hide_index=True)

    col_exp1, col_exp2, _ = st.columns([1, 1, 2])
    with col_exp1:
        st.download_button(
            label="Unduh Tabel (CSV)",
            data=summary_display_df.to_csv(index=False).encode("utf-8"),
            file_name=f"ringkasan_jenis_publikasi_{ts_now}.csv",
            mime="text/csv",
            use_container_width=True,
        )
    with col_exp2:
        st.download_button(
            label="Unduh Tabel (Excel)",
            data=build_summary_excel_bytes(summary_display_df),
            file_name=f"ringkasan_jenis_publikasi_{ts_now}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    st.markdown("---")

    # Visualisasi Grafik
    st.markdown("#### Visualisasi Grafik")

    col_chart_top1, col_chart_top2 = st.columns(2)
    chart_sub_df = summary_numeric_df[summary_numeric_df["Jenis Publikasi"] != "Total"].copy()

    with col_chart_top1:
        melted_df = chart_sub_df.melt(
            id_vars=["Jenis Publikasi"],
            value_vars=[str(y) for y in selected_table_years],
            var_name="Tahun",
            value_name="Jumlah",
        )
        fig_trend = px.bar(
            melted_df,
            x="Tahun",
            y="Jumlah",
            color="Jenis Publikasi",
            color_discrete_map=CATEGORY_COLORS,
            barmode="stack",
            text="Jumlah",
            title="Tren Jenis Publikasi per Tahun",
        )
        fig_trend.update_traces(textposition="inside", insidetextanchor="middle")
        fig_trend.for_each_trace(lambda t: t.update(text=[str(v) if v > 0 else "" for v in t.y]))
        _style_chart(fig_trend, height=440, margin=dict(t=48, b=115, l=35, r=15))
        fig_trend.update_layout(
            legend=dict(orientation="h", yanchor="top", y=-0.22, xanchor="center", x=0.5, font=dict(size=11))
        )
        st.plotly_chart(fig_trend, use_container_width=True)

    with col_chart_top2:
        cat_totals = chart_sub_df.loc[chart_sub_df["Total"] > 0, ["Jenis Publikasi", "Total"]]
        if not cat_totals.empty:
            fig_donut = px.pie(
                cat_totals,
                names="Jenis Publikasi",
                values="Total",
                color="Jenis Publikasi",
                color_discrete_map=CATEGORY_COLORS,
                hole=0.48,
                title="Proporsi Kategori Publikasi",
            )
            _style_chart(fig_donut, height=440, margin=dict(t=48, b=30, l=15, r=135))
            fig_donut.update_layout(
                legend=dict(orientation="v", yanchor="middle", y=0.5, xanchor="left", x=1.02, font=dict(size=11))
            )
            st.plotly_chart(fig_donut, use_container_width=True)
        else:
            st.info("Belum ada publikasi pada rentang tahun ini.")

    if year_cols:
        st.markdown("---")
        col_c_sit1, col_c_sit2 = st.columns(2)
        with col_c_sit1:
            yearly_sums = {
                int(_RE_SITASI_COL.match(str(c)).group(1)): int(pd.to_numeric(analytics_df[c], errors="coerce").sum())  # type: ignore[union-attr]
                for c in year_cols
            }
            trend_sit_df = pd.DataFrame(list(yearly_sums.items()), columns=["Tahun", "Jumlah Sitasi"])
            fig_sit_trend = px.bar(
                trend_sit_df,
                x="Tahun",
                y="Jumlah Sitasi",
                text="Jumlah Sitasi",
                color="Jumlah Sitasi",
                color_continuous_scale="Greens",
                title="Pertumbuhan Sitasi per Tahun",
            )
            fig_sit_trend.update_traces(textposition="outside")
            _style_chart(fig_sit_trend, height=360, margin=dict(t=45, b=30, l=35, r=15))
            fig_sit_trend.update_layout(xaxis=dict(tickmode="linear"), coloraxis_showscale=False)
            st.plotly_chart(fig_sit_trend, use_container_width=True)

        with col_c_sit2:
            sort_col = range_col or lifetime_col or year_cols[-1]
            top_df = analytics_df.sort_values(by=sort_col, ascending=False).head(10).copy()
            top_df["Judul_Short"] = top_df[title_col].apply(
                lambda x: (str(x)[:40] + "...") if len(str(x)) > 40 else str(x)
            )
            fig_top = px.bar(
                top_df,
                x=sort_col,
                y="Judul_Short",
                orientation="h",
                text=sort_col,
                color=sort_col,
                color_continuous_scale="Greens",
                title="Top 10 Publikasi Terbanyak Disitasi",
                labels={"Judul_Short": ""},
            )
            _style_chart(fig_top, height=360, margin=dict(t=45, b=30, l=15, r=20))
            fig_top.update_layout(yaxis=dict(autorange="reversed"), coloraxis_showscale=False)
            st.plotly_chart(fig_top, use_container_width=True)

    if "Status Penulis" in analytics_df.columns:
        st.markdown("---")
        status_counts = analytics_df["Status Penulis"].value_counts().reset_index()
        status_counts.columns = ["Status Penulis", "Jumlah"]
        fig_status = px.pie(
            status_counts,
            names="Status Penulis",
            values="Jumlah",
            color="Status Penulis",
            color_discrete_map={"Penulis Pertama": "#059669", "Penulis Anggota": "#A7F3D0"},
            hole=0.48,
            title="Distribusi Peran Penulis",
        )
        _style_chart(fig_status, height=320, margin=dict(t=45, b=45, l=20, r=20))
        fig_status.update_layout(
            legend=dict(orientation="h", yanchor="top", y=-0.12, xanchor="center", x=0.5)
        )
        st.plotly_chart(fig_status, use_container_width=True)

    # Pratinjau Data Lengkap dengan Pencarian & Filter Kategori
    with st.expander(f"Pratinjau Data Lengkap ({len(analytics_df)} Baris)"):
        f_col1, f_col2 = st.columns([2, 1.5])
        with f_col1:
            search_kw = st.text_input(
                "Cari judul, jurnal, atau penulis:",
                placeholder="Ketik kata kunci pencarian...",
                key="analytics_table_search",
            )
        with f_col2:
            cat_opts = ["Semua Kategori"] + sorted(analytics_df["Kategori Publikasi"].dropna().unique().tolist())
            sel_cat = st.selectbox("Filter Kategori:", options=cat_opts, key="analytics_table_cat")

        filtered_preview = analytics_df.drop(columns=["Clean_Year"], errors="ignore")
        if sel_cat != "Semua Kategori":
            filtered_preview = filtered_preview[filtered_preview["Kategori Publikasi"] == sel_cat]
        if search_kw.strip():
            kw = search_kw.strip().lower()
            mask = filtered_preview.astype(str).apply(lambda col: col.str.lower().str.contains(kw, regex=False)).any(axis=1)
            filtered_preview = filtered_preview[mask]

        st.dataframe(
            filtered_preview,
            column_config=TABLE_COLUMN_CONFIG,
            use_container_width=True,
            height=300,
            hide_index=True,
        )


# ==============================================================================
# 5. TAB 3: UNDUH ARTIKEL ILMIAH (DOI)
# ==============================================================================

def render_downloader_tab() -> None:
    """Merender tab formulir ekstraksi DOI dan pengunduhan artikel PDF ilmiah via Open Access & Sci-Hub."""
    dl_job: Optional[ArticleDownloaderJob] = st.session_state.get("dl_job")
    is_running = bool(dl_job and dl_job.is_running and not dl_job.stop_requested)

    col_dl_head, col_dl_tpl = st.columns([3, 1.2])
    with col_dl_head:
        st.markdown("#### Pengunduh Artikel Ilmiah Berbasis DOI")
        st.caption(
            "Unggah template daftar DOI (mendukung subfolder per kategori & nama file kustom), dokumen bebas, atau tempel teks DOI."
        )
    with col_dl_tpl:
        st.download_button(
            "Unduh Template (.xlsx)",
            data=get_artikel_template_bytes(),
            file_name="template_daftar_doi.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="btn_tpl_artikel",
            help="Unduh template Excel dengan kolom DOI, Folder / Kategori (opsional), dan Nama File (opsional).",
        )

    with st.container(border=True):
        col_in1, col_in2 = st.columns([1, 1], gap="medium")

        with col_in1:
            st.markdown('<span class="field-label">Sumber Daftar DOI</span>', unsafe_allow_html=True)
            input_mode = st.radio(
                "Pilih Metode Input:",
                options=["Unggah Dokumen", "Tempel Teks DOI"],
                horizontal=True,
                disabled=is_running,
                label_visibility="collapsed",
            )

            extracted_dois: List[str] = []
            item_meta: Dict[str, Dict[str, str]] = {}
            target_subfolder = ""

            if input_mode == "Unggah Dokumen":
                uploaded = st.file_uploader(
                    "Unggah berkas template atau dokumen yang memuat DOI:",
                    type=["xlsx", "xls", "docx", "pdf", "txt", "csv"],
                    disabled=is_running,
                    help="Mendukung template Excel/CSV (dengan kolom DOI, Folder/Kategori, Nama File) maupun dokumen bebas (.xlsx, .docx, .pdf, .txt, .csv).",
                )
                if uploaded:
                    file_bytes = uploaded.getvalue()
                    target_subfolder = os.path.splitext(uploaded.name)[0]
                    template_items = parse_artikel_template_cached(file_bytes, uploaded.name)
                    if template_items is not None:
                        extracted_dois = [it["doi"] for it in template_items]
                        item_meta = {
                            it["doi"].lower(): {"folder": it["folder"], "filename": it["filename"]}
                            for it in template_items
                            if it.get("folder") or it.get("filename")
                        }
                    else:
                        extracted_dois = extract_dois_from_upload_cached(file_bytes, uploaded.name)
                        item_meta = {}
                    st.session_state.dl_extracted_dois = extracted_dois
                    st.session_state.dl_item_meta = item_meta
                    st.session_state.dl_subfolder_name = target_subfolder
                else:
                    extracted_dois = st.session_state.get("dl_extracted_dois", [])
                    item_meta = st.session_state.get("dl_item_meta", {})
                    target_subfolder = st.session_state.get("dl_subfolder_name", "")
            else:
                pasted_text = st.text_area(
                    "Tempel teks atau daftar DOI:",
                    placeholder="Contoh:\n10.1016/j.compedu.2020.103980\nhttps://doi.org/10.30762/ijise.v2i3.1887\natau paragraf artikel...",
                    height=130,
                    disabled=is_running,
                )
                custom_subfolder = st.text_input(
                    "Nama Subfolder Penyimpanan di 'artikel/':",
                    value=st.session_state.get("dl_subfolder_name") or f"unduhan_{datetime.now().strftime('%Y%m%d_%H%M%S')}",
                    disabled=is_running,
                    help="Nama subfolder di dalam folder 'artikel/' tempat menyimpan berkas PDF.",
                )
                if pasted_text:
                    extracted_dois = extract_dois_from_text(pasted_text)
                    item_meta = {}
                    target_subfolder = custom_subfolder.strip() or f"unduhan_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
                    st.session_state.dl_extracted_dois = extracted_dois
                    st.session_state.dl_item_meta = {}
                    st.session_state.dl_subfolder_name = target_subfolder
                else:
                    extracted_dois = st.session_state.get("dl_extracted_dois", [])
                    item_meta = st.session_state.get("dl_item_meta", {})
                    target_subfolder = custom_subfolder.strip()

        with col_in2:
            st.markdown('<span class="field-label">Pratinjau & Pengaturan</span>', unsafe_allow_html=True)
            with st.expander("Pengaturan Mirror & Jeda Unduhan", expanded=False):
                sel_mirrors = st.multiselect(
                    "Mirror Sci-Hub Aktif:",
                    options=DEFAULT_SCIHUB_MIRRORS,
                    default=DEFAULT_SCIHUB_MIRRORS,
                    disabled=is_running,
                    help="Daftar domain mirror Sci-Hub yang diakses via Chrome (Selenium). Domain sci-hub.box digunakan sebagai mirror default.",
                )
                delay_val = st.number_input(
                    "Jeda Antar Unduhan (Detik):",
                    min_value=0.5,
                    max_value=10.0,
                    value=2.0,
                    step=0.5,
                    disabled=is_running,
                    help="Jeda waktu aman antar artikel untuk menjaga stabilitas sesi.",
                )

            total_found = len(extracted_dois)
            st.metric("Total DOI Terdeteksi", f"{total_found} Artikel")
            if target_subfolder:
                st.caption(f"Folder Output: `{ARTIKEL_DIR}/{sanitize_filename(target_subfolder)}/`")

            if total_found > 0:
                preview_data: Dict[str, Any] = {
                    "No": range(1, total_found + 1),
                    "DOI": [f"https://doi.org/{d}" for d in extracted_dois],
                }
                if any(v.get("folder") for v in item_meta.values()):
                    preview_data["Folder"] = [item_meta.get(d.lower(), {}).get("folder") or "-" for d in extracted_dois]
                if any(v.get("filename") for v in item_meta.values()):
                    preview_data["Nama File"] = [item_meta.get(d.lower(), {}).get("filename") or "(Otomatis)" for d in extracted_dois]
                preview_df = pd.DataFrame(preview_data)
                st.dataframe(
                    preview_df,
                    column_config=TABLE_COLUMN_CONFIG,
                    height=150,
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.info("Belum ada DOI terdeteksi. Unggah berkas atau tempel teks DOI di sebelah kiri.")

        st.markdown("<div style='height: 0.35rem;'></div>", unsafe_allow_html=True)
        if not is_running:
            if st.button(
                "Mulai Unduh Artikel",
                type="primary",
                use_container_width=True,
                disabled=len(extracted_dois) == 0,
            ):
                new_dl_job = ArticleDownloaderJob(
                    doi_list=extracted_dois,
                    subfolder_name=target_subfolder,
                    mirrors=sel_mirrors or DEFAULT_SCIHUB_MIRRORS,
                    delay_sec=delay_val,
                    item_meta=item_meta,
                )
                st.session_state.dl_job = new_dl_job
                st.session_state.dl_was_running = True
                new_dl_job.start()
                st.rerun()
        else:
            dl_paused = bool(dl_job and getattr(dl_job, "is_paused", False))
            c_dpause, c_dstop = st.columns(2)
            with c_dpause:
                if dl_paused:
                    if st.button("Lanjutkan", type="primary", use_container_width=True, key="btn_resume_dl"):
                        dl_job.resume()  # type: ignore[union-attr]
                        st.rerun()
                else:
                    if st.button("Jeda (Pause)", type="secondary", use_container_width=True, key="btn_pause_dl"):
                        dl_job.pause()  # type: ignore[union-attr]
                        st.rerun()
            with c_dstop:
                if st.button("Hentikan Pengunduhan", type="secondary", use_container_width=True, key="btn_stop_dl"):
                    if dl_job:
                        dl_job.stop()
                        st.session_state.dl_was_running = False
                        st.rerun()

    st.markdown("<div style='height: 0.5rem;'></div>", unsafe_allow_html=True)

    @st.fragment(run_every="1s" if is_running else None)
    def render_dl_live_monitor() -> None:
        current_job: Optional[ArticleDownloaderJob] = st.session_state.get("dl_job")
        if not current_job:
            st.info("Pilih berkas atau tempel daftar DOI di atas, lalu klik Mulai Unduh Artikel.")
            return

        if st.session_state.get("dl_was_running", False) and (not current_job.is_running or current_job.stop_requested):
            st.session_state.dl_was_running = False
            st.rerun(scope="app")

        if getattr(current_job, "is_captcha", False):
            render_captcha_alert(
                "Verifikasi Robot (CAPTCHA) Terdeteksi di Sci-Hub",
                "Sci-Hub meminta verifikasi robot. Buka jendela Google Chrome di komputer Anda dan selesaikan verifikasi. "
                "Sistem akan otomatis melanjutkan pengunduhan begitu verifikasi selesai.",
            )

        c1, c2, c3, c4 = st.columns(4)
        with c1:
            st_text = (
                "Berhenti"
                if current_job.stop_requested
                else ("Dijeda" if getattr(current_job, "is_paused", False) else ("Berjalan" if current_job.is_running else "Selesai"))
            )
            st.metric("Status", st_text)
        with c2:
            st.metric("Progres", f"{current_job.current_idx} / {current_job.total_items}")
        with c3:
            succ = sum(1 for r in current_job.results if r["Status"] == "Berhasil")
            st.metric("Berhasil Diunduh", succ)
        with c4:
            fail = sum(1 for r in current_job.results if r["Status"] != "Berhasil")
            st.metric("Tidak Ditemukan", fail)

        pct = min(1.0, max(0.0, current_job.current_idx / max(1, current_job.total_items))) if current_job.total_items > 0 else 0.0
        st.progress(pct, text=f"{int(pct * 100)}% ({current_job.current_idx}/{current_job.total_items}) — {current_job.status}")

        render_log_console(
            current_job.logs,
            title="Log Aktivitas Pengunduhan",
            expanded=bool(current_job.is_running and not current_job.stop_requested),
            height=155,
        )

        if current_job.results:
            st.markdown(f"#### Hasil Pengunduhan Artikel ({len(current_job.results)} Item)")
            st.caption(f"Lokasi penyimpanan: `{current_job.output_dir}`")
            res_df = pd.DataFrame(current_job.results)
            has_folder = "Folder" in res_df.columns and (res_df["Folder"] != "-").any()
            display_cols = (
                ["No", "DOI", "Judul Artikel", "Folder", "Sumber", "Status", "Ukuran", "Nama File"]
                if has_folder
                else ["No", "DOI", "Judul Artikel", "Sumber", "Status", "Ukuran", "Nama File"]
            )
            display_cols = [c for c in display_cols if c in res_df.columns]
            st.dataframe(
                res_df[display_cols],
                column_config=TABLE_COLUMN_CONFIG,
                height=280,
                use_container_width=True,
                hide_index=True,
            )

            col_a1, col_a2 = st.columns(2)
            with col_a1:
                downloaded_keys = tuple(
                    (r["Path"], os.path.getmtime(r["Path"]))
                    for r in current_job.results
                    if r.get("Path") and os.path.exists(r["Path"])
                )
                if downloaded_keys and not current_job.is_running:
                    zip_bytes = build_articles_zip_cached(downloaded_keys, current_job.output_dir)
                    st.download_button(
                        label=f"Unduh {len(downloaded_keys)} Artikel PDF (.zip)",
                        data=zip_bytes,
                        file_name=f"{current_job.clean_folder_name}.zip",
                        mime="application/zip",
                        type="primary",
                        use_container_width=True,
                        key="btn_download_zip_articles",
                    )
                elif downloaded_keys:
                    st.button(
                        f"Menyiapkan Arsip ZIP ({len(downloaded_keys)} PDF)...",
                        disabled=True,
                        use_container_width=True,
                        key="btn_download_zip_wait",
                    )
            with col_a2:
                if st.button("Buka Folder Artikel", key="btn_open_article_dir", use_container_width=True):
                    open_output_folder(current_job.output_dir)
                    st.toast(f"Folder '{current_job.output_dir}' telah dibuka.")

    render_dl_live_monitor()


def render_footer() -> None:
    """Menampilkan footer copyright aplikasi dengan tautan repositori."""
    st.markdown(
        """
    <div class="footer-box">
        Ikhlas Beramal by <a href="https://github.com/ilyasbp/scraper_publikasi_dosen" target="_blank" rel="noopener noreferrer">@ilyasbp</a>
    </div>
    """,
        unsafe_allow_html=True,
    )


# ==============================================================================
# 6. TITIK MASUK UTAMA APLIKASI
# ==============================================================================

def main() -> None:
    """Fungsi utama bootstrap antarmuka aplikasi Streamlit."""
    init_session_state()
    apply_custom_styles()
    render_header()

    tab_scraper, tab_analytics, tab_downloader = st.tabs([
        "Publikasi",
        "Analisis",
        "Unduh Artikel",
    ])

    with tab_scraper:
        render_scraper_tab()

    with tab_analytics:
        render_analytics_tab()

    with tab_downloader:
        render_downloader_tab()

    render_footer()


if __name__ == "__main__":
    main()
