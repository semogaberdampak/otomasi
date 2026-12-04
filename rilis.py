"""Rilis satu perintah.

Pemakaian:
    python rilis.py patch     # 1.0.0 -> 1.0.1  (perbaikan kecil)
    python rilis.py minor     # 1.0.0 -> 1.1.0  (fitur baru)
    python rilis.py major     # 1.0.0 -> 2.0.0  (perubahan besar)
    python rilis.py patch --tanpa-unggah   # naikkan versi + changelog + push saja

Yang dilakukan:
  1. Naikkan nomor di versi.py
  2. Tulis entri CHANGELOG.md dari pesan commit sejak rilis sebelumnya
  3. Commit "Rilis vX.Y.Z" + git tag vX.Y.Z, lalu push
  4. Bungkus kode program menjadi AutoNota.zip dan, bila GitHub CLI `gh` ada,
     unggah ke Releases. Pengguna mengunduhnya lewat launch.bat.

Nama aset sengaja tetap "AutoNota.zip" (tanpa nomor versi) supaya alamat
    https://github.com/<repo>/releases/latest/download/AutoNota.zip
selalu menunjuk ke versi terbaru. Nomor versi dibaca dari versi.py di dalam zip.
"""

import re
import shutil
import subprocess
import sys
import zipfile
from datetime import date
from pathlib import Path

from versi import REPO_GITHUB as REPO

ROOT = Path(__file__).resolve().parent
VERSI_PY = ROOT / "versi.py"
CHANGELOG = ROOT / "CHANGELOG.md"
NAMA_ZIP = "AutoNota.zip"

# Berkas yang ikut dikirim ke komputer pengguna. Data lokal (pengaturan.json,
# progres_automasi.json, automasi.log, log-hasil-*.csv, debug/, log-xlsx/)
# TIDAK ikut, supaya tidak menimpa milik pengguna saat pembaruan.
ISI_ZIP = [
    "app_automasi.py",
    "auto_jasper_print.py",
    "isi_stok_opname.py",
    "isi_input_kredit.py",
    "log_x_xlsx.py",
    "pdf_ke_excel.py",
    "kelola_progres.py",
    "konversi_thermal.py",
    "mesin_pintar.py",
    "pembaca_layar.py",
    "pembaruan.py",
    "versi.py",
    "AutomasiNota.spec",
    "requirements.txt",
    "launch.bat",
    "kalibrasi.json",
    "tombol_preview.png",
    "tombol_next.png",
    "CHANGELOG.md",
    "CATATAN_LANJUTAN.md",
    "PANDUAN_PENGGUNA.md",
]


def jalankan(*perintah, cek=True):
    hasil = subprocess.run(
        perintah, cwd=ROOT, capture_output=True, text=True, encoding="utf-8"
    )
    if cek and hasil.returncode != 0:
        sys.exit(f"Gagal: {' '.join(perintah)}\n{hasil.stderr or hasil.stdout}")
    return hasil.stdout.strip()


def versi_sekarang():
    return re.search(r'__versi__ = "([^"]+)"', VERSI_PY.read_text("utf-8")).group(1)


def naikkan(versi, jenis):
    a, b, c = (int(x) for x in versi.split("."))
    return {
        "major": f"{a + 1}.0.0",
        "minor": f"{a}.{b + 1}.0",
        "patch": f"{a}.{b}.{c + 1}",
    }[jenis]


def catatan_commit():
    tag_terakhir = jalankan("git", "describe", "--tags", "--abbrev=0", cek=False)
    rentang = f"{tag_terakhir}..HEAD" if tag_terakhir else "HEAD"
    log = jalankan("git", "log", rentang, "--pretty=%s")
    baris = [b for b in log.splitlines() if b and not b.startswith("Rilis v")]
    return baris or ["Perbaikan dan penyempurnaan."]


def buat_zip(tujuan=None):
    """Bungkus berkas program menjadi AutoNota.zip. Kembalikan path hasilnya."""
    tujuan = Path(tujuan) if tujuan else ROOT / NAMA_ZIP
    hilang = [n for n in ISI_ZIP if not (ROOT / n).exists()]
    if hilang:
        sys.exit(f"Berkas yang harus ada di zip tidak ditemukan: {', '.join(hilang)}")
    with zipfile.ZipFile(tujuan, "w", zipfile.ZIP_DEFLATED) as z:
        for nama in ISI_ZIP:
            z.write(ROOT / nama, nama)
    return tujuan


def main():
    if len(sys.argv) < 2 or sys.argv[1] not in ("major", "minor", "patch"):
        sys.exit(__doc__)
    jenis, tanpa_unggah = sys.argv[1], "--tanpa-unggah" in sys.argv

    if jalankan("git", "status", "--porcelain", "--untracked-files=no"):
        sys.exit("Ada perubahan yang belum di-commit. Commit dulu, lalu jalankan lagi.")

    lama = versi_sekarang()
    baru = naikkan(lama, jenis)
    catatan = catatan_commit()

    # 1. versi.py
    VERSI_PY.write_text(
        VERSI_PY.read_text("utf-8").replace(
            f'__versi__ = "{lama}"', f'__versi__ = "{baru}"'
        ),
        encoding="utf-8",
    )

    # 2. CHANGELOG.md (entri terbaru di atas)
    entri = f"## [{baru}] - {date.today():%Y-%m-%d}\n" + "\n".join(
        f"- {c}" for c in catatan
    )
    isi = CHANGELOG.read_text("utf-8")
    titik = isi.index("## [")
    CHANGELOG.write_text(isi[:titik] + entri + "\n\n" + isi[titik:], encoding="utf-8")

    # 3. commit + tag + push
    jalankan("git", "add", "versi.py", "CHANGELOG.md")
    jalankan("git", "commit", "-m", f"Rilis v{baru}")
    jalankan("git", "tag", "-a", f"v{baru}", "-m", f"Versi {baru}")
    jalankan("git", "push", "origin", "HEAD", "--follow-tags")
    print(f"Versi {lama} -> {baru} tercatat dan di-push.")

    if tanpa_unggah:
        return

    # 4. paket zip + unggah ke Releases
    zip_path = buat_zip()
    ukuran = f"{zip_path.stat().st_size / 1024:.0f} KB"
    print(f"Paket program dibuat: {zip_path.name} ({ukuran}).")
    if shutil.which("gh"):
        jalankan(
            "gh", "release", "create", f"v{baru}",
            str(zip_path), str(ROOT / "launch.bat"),
            "--title", f"v{baru}", "--notes", "\n".join(f"- {c}" for c in catatan),
        )
        print(f"Rilis v{baru} dipublikasikan di GitHub Releases.")
        print(
            "Pengguna mengunduh launch.bat dari "
            f"https://github.com/{REPO}/releases/latest/download/launch.bat"
        )
    else:
        print(
            "GitHub CLI (gh) tidak ditemukan. Unggah secara manual ke "
            f"GitHub > Releases > tag v{baru}, dengan nama aset persis "
            f"{zip_path.name} dan launch.bat."
        )


if __name__ == "__main__":
    main()
