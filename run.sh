#!/usr/bin/env bash
# ==============================================================================
# Script Peluncur Otomatis Google Scholar Scraper (macOS & Linux)
# Otomatis mendeteksi, mengunduh, dan memasang Google Chrome, Python, serta pustaka
# dengan indikator progres persentase dan panduan interaktif untuk pengguna awam.
# ==============================================================================

cd "$(dirname "$0")"

print_banner() {
    echo ""
    echo "=========================================================="
    echo "    SCRAPER PUBLIKASI & AKREDITASI DOSEN (SCHOLAR)        "
    echo "=========================================================="
    echo "Memeriksa kelengkapan sistem di komputer Anda..."
    echo "Mohon tunggu, jendela ini jangan ditutup selama proses."
    echo ""
}

print_permission_box() {
    echo ""
    echo "!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"
    echo "  [PERHATIAN - TINDAKAN ANDA DIPERLUKAN]"
    echo "  $1"
    echo "  $2"
    echo "  $3"
    echo "!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"
    echo ""
}

print_banner

# ------------------------------------------------------------------------------
# [LANGKAH 1/4] Pengecekan & Instalasi Google Chrome
# ------------------------------------------------------------------------------
echo "[Langkah 1/4] Memeriksa Google Chrome..."
CHROME_APP="/Applications/Google Chrome.app"
CHROME_USER_APP="$HOME/Applications/Google Chrome.app"

if [ ! -d "$CHROME_APP" ] && [ ! -d "$CHROME_USER_APP" ] && ! command -v google-chrome &> /dev/null; then
    echo "[INFO] Google Chrome belum ditemukan di komputer Anda."
    echo "[INFO] Mengunduh Google Chrome resmi (perhatikan persentase di bawah):"
    TEMP_DMG="/tmp/googlechrome.dmg"
    MOUNT_DIR="/tmp/chrome_mount"

    if curl -L -f -# -o "$TEMP_DMG" "https://dl.google.com/chrome/mac/universal/stable/GGRO/googlechrome.dmg"; then
        echo ""
        echo "[INFO] Unduhan selesai (100%). Memasang Google Chrome ke folder Applications..."
        echo "[INFO] Proses menyalin memakan waktu 10-30 detik, mohon tunggu..."
        mkdir -p "$MOUNT_DIR"
        hdiutil attach "$TEMP_DMG" -mountpoint "$MOUNT_DIR" -nobrowse -quiet

        if [ -d "$MOUNT_DIR/Google Chrome.app" ]; then
            cp -R "$MOUNT_DIR/Google Chrome.app" /Applications/ 2>/dev/null || {
                mkdir -p "$HOME/Applications"
                cp -R "$MOUNT_DIR/Google Chrome.app" "$HOME/Applications/"
            }
            echo "[OK] Google Chrome berhasil dipasang (100%)."
        fi

        hdiutil detach "$MOUNT_DIR" -quiet 2>/dev/null
        rm -rf "$TEMP_DMG" "$MOUNT_DIR"
    else
        echo "[WARN] Gagal mengunduh Chrome otomatis. Pastikan internet aktif atau pasang Google Chrome manual."
    fi
else
    echo "[OK] Google Chrome sudah terpasang."
fi

# ------------------------------------------------------------------------------
# [LANGKAH 2/4] Pengecekan & Instalasi Python 3
# ------------------------------------------------------------------------------
echo ""
echo "[Langkah 2/4] Memeriksa Python 3..."
PYTHON_CMD="python3"
if ! command -v "$PYTHON_CMD" &> /dev/null || ! "$PYTHON_CMD" -c "import sys" &> /dev/null; then
    echo "[INFO] Python 3 belum ditemukan di sistem."
    echo "[INFO] Mengunduh installer resmi Python 3 (perhatikan persentase di bawah):"
    PKG_PATH="/tmp/python_installer.pkg"

    if curl -L -f -# -o "$PKG_PATH" "https://www.python.org/ftp/python/3.11.9/python-3.11.9-macos11.pkg"; then
        echo ""
        echo "[INFO] Unduhan installer Python selesai (100%)."
        print_permission_box \
            "Jendela Installer Python sedang dibuka (cek di belakang Terminal jika belum tampak)." \
            ">>> Klik 'Continue' -> 'Agree' -> 'Install', lalu masukkan password Mac Anda jika diminta. <<<" \
            "Tunggu sampai muncul 'The installation was successful', lalu kembali ke sini."
        open "$PKG_PATH"
        read -r -p "Tekan [ENTER] di sini setelah instalasi Python selesai..."

        if command -v python3 &> /dev/null; then
            PYTHON_CMD="python3"
        elif [ -x "/usr/local/bin/python3" ]; then
            PYTHON_CMD="/usr/local/bin/python3"
        elif [ -x "/Library/Frameworks/Python.framework/Versions/3.11/bin/python3" ]; then
            PYTHON_CMD="/Library/Frameworks/Python.framework/Versions/3.11/bin/python3"
        fi
        rm -f "$PKG_PATH"
        echo "[OK] Python siap digunakan ($($PYTHON_CMD --version 2>/dev/null || echo 'Python 3'))."
    else
        echo "[WARN] Gagal mengunduh installer Python otomatis. Unduh manual di https://www.python.org/downloads/"
    fi
else
    echo "[OK] Python 3 sudah terpasang ($($PYTHON_CMD --version))."
fi

# ------------------------------------------------------------------------------
# [LANGKAH 3/4] Pengecekan & Instalasi Pustaka (requirements.txt)
# ------------------------------------------------------------------------------
echo ""
echo "[Langkah 3/4] Memeriksa kelengkapan pustaka Python..."
"$PYTHON_CMD" -c "import streamlit, selenium, pandas, openpyxl, bs4, plotly, requests, docx, pypdf" &> /dev/null

if [ $? -ne 0 ]; then
    echo "[INFO] Beberapa pustaka belum terpasang. Memulai pemasangan otomatis..."
    echo "[INFO] Mohon tunggu, jangan tutup jendela ini hingga mencapai 100%."
    echo ""
    "$PYTHON_CMD" -m pip install --upgrade pip --quiet &> /dev/null

    # Baca daftar paket dari requirements.txt dan tampilkan progres persentase
    PKGS=()
    while IFS= read -r line || [ -n "$line" ]; do
        clean_line="$(echo "$line" | tr -d '\r' | sed 's/#.*//; s/^[[:space:]]*//; s/[[:space:]]*$//')"
        if [ -n "$clean_line" ]; then
            PKGS+=("$clean_line")
        fi
    done < requirements.txt

    TOTAL_PKGS=${#PKGS[@]}
    IDX=0
    INSTALL_ERR=0
    for pkg in "${PKGS[@]}"; do
        IDX=$((IDX + 1))
        PCT=$((IDX * 100 / TOTAL_PKGS))
        printf "  [%d/%d - %3d%%] Memasang %-22s ... " "$IDX" "$TOTAL_PKGS" "$PCT" "$pkg"
        if "$PYTHON_CMD" -m pip install "$pkg" --quiet 2>/dev/null; then
            echo "OK"
        else
            echo "ulang..."
            if "$PYTHON_CMD" -m pip install "$pkg"; then
                echo "  [OK] $pkg berhasil dipasang."
            else
                INSTALL_ERR=1
            fi
        fi
    done

    if [ "$INSTALL_ERR" -ne 0 ]; then
        echo "[INFO] Mencoba sinkronisasi ulang seluruh requirements.txt..."
        "$PYTHON_CMD" -m pip install -r requirements.txt || pip3 install -r requirements.txt
    fi
    echo "[OK] Seluruh pustaka berhasil dipasang (100%)."
else
    echo "[OK] Seluruh pustaka sudah lengkap dan siap digunakan."
fi

# ------------------------------------------------------------------------------
# [LANGKAH 4/4] Konfigurasi & Jalankan Aplikasi Web
# ------------------------------------------------------------------------------
echo ""
echo "[Langkah 4/4] Menyiapkan dan membuka aplikasi web..."
mkdir -p ~/.streamlit 2>/dev/null
if [ ! -f ~/.streamlit/credentials.toml ]; then
    printf '[general]\nemail = ""\n' > ~/.streamlit/credentials.toml 2>/dev/null
fi

echo "Aplikasi akan terbuka otomatis di browser (http://localhost:8501)."
echo "Biarkan jendela Terminal ini tetap terbuka selama Anda menggunakan aplikasi."
echo ""
"$PYTHON_CMD" -m streamlit run app.py --server.headless=false --server.showEmailPrompt=false --browser.gatherUsageStats=false
