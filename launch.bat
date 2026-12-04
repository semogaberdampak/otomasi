@echo off
chcp 65001 >nul
setlocal
rem ================================================================
rem  SATU BERKAS untuk pasang pertama kali, perbarui, dan jalankan.
rem  Cukup klik dua kali berkas ini setiap kali mau memakai aplikasi.
rem
rem  Cara kerja:
rem    1. Unduh paket program terbaru (AutoNota.zip) dari GitHub Releases
rem    2. Ekstrak ke folder ini, HANYA berkas program yang ditimpa
rem    3. Pasang pustaka Python (sekali per versi, perlu internet)
rem    4. Jalankan aplikasi
rem
rem  Data lokal TIDAK disentuh: pengaturan.json, progres_automasi.json,
rem  automasi.log, log-hasil-*.csv, debug\, log-xlsx\.
rem ================================================================
set "REPO=semogaberdampak/otomasi"
set "ASSET=AutoNota.zip"
set "URL=https://github.com/%REPO%/releases/latest/download/%ASSET%"
cd /d "%~dp0"

echo ==========================================
echo    Automasi Nota - periksa pembaruan
echo ==========================================
echo.

if exist "_baru" rd /s /q "_baru"
mkdir "_baru"

set "ADA_ZIP=0"
echo [i] Mengunduh versi terbaru dari GitHub...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ProgressPreference='SilentlyContinue'; try { Invoke-WebRequest -Uri '%URL%' -OutFile '_baru\%ASSET%' -UseBasicParsing } catch { exit 1 }"
if not errorlevel 1 set "ADA_ZIP=1"

if "%ADA_ZIP%"=="1" goto ekstrak

if exist "%ASSET%" (
    echo [!] Gagal mengunduh, memakai %ASSET% yang ada di folder ini.
    copy /Y "%ASSET%" "_baru\%ASSET%" >nul
    set "ADA_ZIP=1"
    goto ekstrak
)

echo [!] Gagal mengunduh (periksa koneksi internet atau alamat rilis).
if exist "app_automasi.py" (
    echo [i] Melanjutkan dengan versi yang sudah ada di folder ini.
    rd /s /q "_baru"
    goto cek_python
)
echo [!] Belum ada aplikasi di folder ini, jadi tidak ada yang bisa dijalankan.
rd /s /q "_baru"
pause
exit /b 1

:ekstrak
echo [i] Memasang berkas program (data lama dipertahankan)...
powershell -NoProfile -ExecutionPolicy Bypass -Command "Expand-Archive -LiteralPath '_baru\%ASSET%' -DestinationPath '_baru\isi' -Force"
if errorlevel 1 (
    echo [!] Paket unduhan rusak atau tidak lengkap.
    echo     Hapus %ASSET% di folder ini, lalu klik berkas ini lagi.
    rd /s /q "_baru"
    if exist "app_automasi.py" goto cek_python
    pause
    exit /b 1
)
rem Salin semua berkas dari dalam zip KECUALI berkas .bat yang sedang berjalan
rem (menimpa berkas .bat yang sedang dieksekusi membuat prosesnya kacau).
powershell -NoProfile -ExecutionPolicy Bypass -Command "$src = Join-Path (Get-Location) '_baru\isi'; $dst = (Get-Location).Path; $saya = '%~nx0'; Get-ChildItem -LiteralPath $src -File | Where-Object { $_.Name -ne $saya } | ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $dst $_.Name) -Force }"
if errorlevel 1 (
    echo [!] Gagal menyalin berkas baru.
    echo     Tutup jendela Automasi Nota yang sedang terbuka, lalu klik berkas ini lagi.
    rd /s /q "_baru"
    pause
    exit /b 1
)
rd /s /q "_baru"
echo [ok] Berkas program sudah diperbarui.
echo.

:cek_python
set "PY="
set "PYW="
where py >nul 2>&1
if not errorlevel 1 set "PY=py -3"
if not defined PY (
    where python >nul 2>&1
    if not errorlevel 1 set "PY=python"
)
if not defined PY (
    echo [!] Python belum terpasang di komputer ini.
    echo     Pasang Python 3 dari situs yang baru terbuka, centang
    echo     "Add python.exe to PATH", lalu klik berkas ini lagi.
    start "" https://www.python.org/downloads/windows/
    pause
    exit /b 1
)
where pyw >nul 2>&1
if not errorlevel 1 set "PYW=pyw -3"
if not defined PYW (
    where pythonw >nul 2>&1
    if not errorlevel 1 set "PYW=pythonw"
)

set "VERSI="
for /f "delims=" %%v in ('%PY% -c "import versi;print(versi.__versi__)" 2^>nul') do set "VERSI=%%v"
if not defined VERSI set "VERSI=tidak-diketahui"
echo [i] Versi terpasang: %VERSI%

set "TANDA=siap-%VERSI%.txt"
if exist "%TANDA%" goto jalankan

rem pip kadang belum ikut terpasang pada instalasi Python yang minimal.
%PY% -m pip --version >nul 2>&1
if errorlevel 1 %PY% -m ensurepip --upgrade >nul 2>&1
echo [i] Menyiapkan pustaka Python (sekali per versi, perlu internet)...
rem pyinstaller hanya dipakai untuk membangun .exe, tidak perlu di komputer pengguna.
findstr /v /i "pyinstaller" requirements.txt > "_kebutuhan.txt"
%PY% -m pip install --disable-pip-version-check --quiet -r "_kebutuhan.txt"
if errorlevel 1 (
    echo [!] Sebagian pustaka gagal dipasang. Periksa koneksi internet.
    echo     Aplikasi tetap dicoba dijalankan.
    del "_kebutuhan.txt" >nul 2>&1
    pause
    goto jalankan
)
del "_kebutuhan.txt" >nul 2>&1
echo ok> "%TANDA%"
echo [ok] Pustaka siap.
echo.

:jalankan
echo [i] Menjalankan Automasi Nota...
if defined PYW (
    start "" %PYW% "app_automasi.py"
    exit /b 0
)
echo [i] Jendela konsol ini dipakai aplikasi; jangan ditutup selama dipakai.
%PY% "app_automasi.py"
if errorlevel 1 (
    echo.
    echo [!] Aplikasi berhenti dengan pesan di atas. Kirim tangkapan layar ini.
    pause
)
exit /b 0
