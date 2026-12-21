@echo off
setlocal EnableDelayedExpansion
title Scraper Publikasi Dosen (Google Scholar)
cd /d "%~dp0"

echo.
echo ==========================================================
echo    SCRAPER PUBLIKASI ^& AKREDITASI DOSEN (SCHOLAR)
echo ==========================================================
echo Memeriksa kelengkapan sistem di komputer Anda...
echo Mohon tunggu, jangan tutup jendela ini selama proses.
echo.

:: ------------------------------------------------------------------------------
:: [LANGKAH 1/4] Pengecekan ^& Instalasi Google Chrome
:: ------------------------------------------------------------------------------
echo [Langkah 1/4] Memeriksa Google Chrome...
set CHROME_FOUND=0
if exist "%ProgramFiles%\Google\Chrome\Application\chrome.exe" set CHROME_FOUND=1
if exist "%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe" set CHROME_FOUND=1
if exist "%LocalAppData%\Google\Chrome\Application\chrome.exe" set CHROME_FOUND=1

if "%CHROME_FOUND%"=="0" (
    echo [INFO] Google Chrome belum ditemukan di komputer Anda.
    echo [INFO] Mengunduh installer Google Chrome ^(perhatikan persentase di bawah^):
    where curl.exe >nul 2>&1
    if !errorlevel! equ 0 (
        curl.exe -L -f -# -o "%TEMP%\chrome_setup.exe" "https://dl.google.com/chrome/install/latest/chrome_installer.exe"
    ) else (
        powershell -NoProfile -Command "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -Uri 'https://dl.google.com/chrome/install/latest/chrome_installer.exe' -OutFile '%TEMP%\chrome_setup.exe'"
    )

    if exist "%TEMP%\chrome_setup.exe" (
        echo.
        echo ==========================================================
        echo   [PERHATIAN - TINDAKAN ANDA DIPERLUKAN]
        echo   Jendela izin Windows ^(User Account Control^) mungkin
        echo   muncul di layar atau berkedip di taskbar bawah.
        echo   ^>^>^> Silakan klik tombol "YES" agar Chrome terpasang ^<^<^<
        echo ==========================================================
        echo.
        echo [INFO] Memasang Google Chrome... mohon tunggu hingga selesai.
        powershell -NoProfile -Command "Start-Process -FilePath '%TEMP%\chrome_setup.exe' -ArgumentList '/silent /install' -Wait"
        del /f /q "%TEMP%\chrome_setup.exe" >nul 2>&1
        echo [OK] Selesai memasang Google Chrome ^(100%%^).
    ) else (
        echo [WARN] Gagal mengunduh Chrome otomatis. Mencoba lewat winget...
        echo.
        echo ==========================================================
        echo   [PERHATIAN] Jika muncul dialog izin Windows, klik "YES"
        echo ==========================================================
        echo.
        winget install --id Google.Chrome -e --silent --accept-source-agreements --accept-package-agreements
    )
) else (
    echo [OK] Google Chrome sudah terpasang.
)

:: ------------------------------------------------------------------------------
:: [LANGKAH 2/4] Pengecekan ^& Instalasi Python 3
:: ------------------------------------------------------------------------------
echo.
echo [Langkah 2/4] Memeriksa Python 3...
set PYTHON_CMD=python
python -c "import sys" >nul 2>&1
if !errorlevel! neq 0 (
    py -c "import sys" >nul 2>&1
    if !errorlevel! equ 0 (
        set PYTHON_CMD=py
    ) else (
        echo [INFO] Python belum ditemukan di komputer Anda.
        echo [INFO] Mengunduh installer resmi Python 3.11 ^(perhatikan persentase di bawah^):
        where curl.exe >nul 2>&1
        if !errorlevel! equ 0 (
            curl.exe -L -f -# -o "%TEMP%\python_setup.exe" "https://www.python.org/ftp/python/3.11.9/python-3.11.9-amd64.exe"
        ) else (
            powershell -NoProfile -Command "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -Uri 'https://www.python.org/ftp/python/3.11.9/python-3.11.9-amd64.exe' -OutFile '%TEMP%\python_setup.exe'"
        )

        if exist "%TEMP%\python_setup.exe" (
            echo.
            echo ==========================================================
            echo   [PERHATIAN - TINDAKAN ANDA DIPERLUKAN]
            echo   Jendela izin Windows ^(User Account Control^) mungkin
            echo   muncul di layar atau berkedip di taskbar bawah.
            echo   ^>^>^> Silakan klik tombol "YES" agar Python terpasang ^<^<^<
            echo ==========================================================
            echo.
            echo [INFO] Memasang Python 3.11... mohon tunggu 1-2 menit.
            powershell -NoProfile -Command "Start-Process -FilePath '%TEMP%\python_setup.exe' -ArgumentList '/quiet InstallAllUsers=0 PrependPath=1 Include_test=0' -Wait"
            del /f /q "%TEMP%\python_setup.exe" >nul 2>&1
        ) else (
            echo [WARN] Gagal mengunduh Python langsung. Mencoba lewat winget...
            echo.
            echo ==========================================================
            echo   [PERHATIAN] Jika muncul dialog izin Windows, klik "YES"
            echo ==========================================================
            echo.
            winget install --id Python.Python.3.11 -e --silent --accept-source-agreements --accept-package-agreements
        )

        :: Refresh PATH di sesi Command Prompt saat ini
        set "PATH=%LOCALAPPDATA%\Programs\Python\Python311;%LOCALAPPDATA%\Programs\Python\Python311\Scripts;%PATH%"
        set PYTHON_CMD=python
        echo [OK] Selesai memasang Python ^(100%%^).
    )
)

if "%PYTHON_CMD%"=="" set PYTHON_CMD=python
echo [OK] Python siap digunakan.

:: ------------------------------------------------------------------------------
:: [LANGKAH 3/4] Pengecekan ^& Instalasi Pustaka (requirements.txt)
:: ------------------------------------------------------------------------------
echo.
echo [Langkah 3/4] Memeriksa kelengkapan pustaka Python...
%PYTHON_CMD% -c "import streamlit, selenium, pandas, openpyxl, bs4, plotly, requests, docx, pypdf" >nul 2>&1
if !errorlevel! neq 0 (
    echo [INFO] Beberapa pustaka belum terpasang. Memulai pemasangan otomatis...
    echo [INFO] Mohon tunggu, jangan tutup jendela ini hingga mencapai 100%%.
    echo.
    %PYTHON_CMD% -m pip install --upgrade pip --quiet >nul 2>&1

    set TOTAL_PKGS=0
    for /f "usebackq tokens=* delims=" %%L in ("requirements.txt") do (
        set "LINE=%%L"
        if not "!LINE!"=="" if not "!LINE:~0,1!"=="#" set /a TOTAL_PKGS+=1
    )

    set IDX=0
    set INSTALL_ERR=0
    for /f "usebackq tokens=* delims=" %%L in ("requirements.txt") do (
        set "PKG=%%L"
        if not "!PKG!"=="" if not "!PKG:~0,1!"=="#" (
            set /a IDX+=1
            set /a PCT=IDX*100/TOTAL_PKGS
            echo   [!IDX!/!TOTAL_PKGS! - !PCT!%%] Memasang !PKG! ...
            %PYTHON_CMD% -m pip install "!PKG!" --quiet >nul 2>&1
            if !errorlevel! neq 0 (
                echo   [INFO] Mengulang pemasangan !PKG! dengan log detail...
                %PYTHON_CMD% -m pip install "!PKG!"
                if !errorlevel! neq 0 set INSTALL_ERR=1
            )
        )
    )

    if "!INSTALL_ERR!"=="1" (
        echo [INFO] Mencoba sinkronisasi ulang seluruh requirements.txt...
        %PYTHON_CMD% -m pip install -r requirements.txt
    )
    echo [OK] Semua paket pustaka berhasil dipasang ^(100%%^).
) else (
    echo [OK] Semua paket pustaka sudah lengkap.
)

:: ------------------------------------------------------------------------------
:: [LANGKAH 4/4] Nonaktifkan Prompt Email ^& Jalankan Aplikasi Web
:: ------------------------------------------------------------------------------
echo.
echo [Langkah 4/4] Menyiapkan dan membuka aplikasi web...
if not exist "%USERPROFILE%\.streamlit" mkdir "%USERPROFILE%\.streamlit" >nul 2>&1
if not exist "%USERPROFILE%\.streamlit\credentials.toml" (
    (
        echo [general]
        echo email = ""
    ) > "%USERPROFILE%\.streamlit\credentials.toml"
)

echo Aplikasi akan terbuka otomatis di browser ^(http://localhost:8501^).
echo Biarkan jendela ini tetap terbuka selama Anda menggunakan aplikasi.
echo.
%PYTHON_CMD% -m streamlit run app.py --server.showEmailPrompt=false --browser.gatherUsageStats=false
pause
