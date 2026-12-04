#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Mengubah log hasil input (CSV) menjadi file Excel (.xlsx) yang rapi.

Dipakai oleh tombol "EKSPOR LOG ke XLSX" pada tab Input Konsi dan Input Kredit.

Log CSV tetap menjadi sumber kebenaran (dipakai untuk melanjutkan proses);
file xlsx hanya salinan enak dibaca/dicetak, jadi boleh dihapus kapan saja.

Nama file hasil  : <nama log>.xlsx     -> log-hasil-AO.csv  ->  log-hasil-AO.xlsx
Folder hasil     : <folder file xlsx>/log-xlsx/  (dibuat otomatis)

Cara pakai dari cmd:
    python log_x_xlsx.py "D:\\folder\\log-hasil-AO.csv"
    python log_x_xlsx.py --folder "D:\\folder" --jenis kredit
"""
import argparse
import csv
import os
import re

DEBUG_DIR = ""            # tidak dipakai, hanya penanda modul satu keluarga
FOLDER_KELUARAN = "log-xlsx"

KEPALA_BAKU = ["waktu", "id", "nama", "total", "status", "catatan"]

# Awalan nama file log per metode input. Kunci di sini supaya ekspor satu metode
# tidak pernah ikut mengambil log metode lain.
AWALAN = {
    "konsi": "log-hasil-",
    "kredit": "log-hasil-kredit-",
}

# Lebar kolom (karakter) dan judul yang lebih enak dibaca di Excel.
LEBAR = {"waktu": 20, "id": 14, "nama": 44, "total": 8, "status": 14, "catatan": 70}
JUDUL = {
    "waktu": "Waktu",
    "id": "Produk ID",
    "nama": "Nama Produk",
    "total": "Total",
    "status": "Status",
    "catatan": "Catatan",
}


def awalan_untuk(jenis):
    """Awalan nama file log untuk metode input ('konsi' atau 'kredit')."""
    return AWALAN[jenis]


def baca_log(csv_path):
    """Baca satu file log CSV. Return (kolom, daftar baris dict)."""
    with open(csv_path, encoding="utf-8-sig", newline="") as f:
        pembaca = csv.DictReader(f)
        kolom = [k for k in (pembaca.fieldnames or []) if k]
        baris = [r for r in pembaca]
    return kolom, baris


def nama_sheet(kode):
    """Nama sheet Excel: maksimal 31 karakter, tanpa karakter terlarang."""
    bersih = re.sub(r"[\\/*?:\[\]]", "-", str(kode).strip() or "Log")
    return bersih[:31]


def ekspor(csv_path, folder_keluaran=None, nama_sheet_manual=None):
    """Ubah satu file log CSV menjadi xlsx. Return path file xlsx hasilnya."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    if not os.path.isfile(csv_path):
        raise FileNotFoundError(f"Log tidak ditemukan: {csv_path}")

    folder = folder_keluaran or os.path.join(
        os.path.dirname(os.path.abspath(csv_path)), FOLDER_KELUARAN
    )
    os.makedirs(folder, exist_ok=True)

    kolom, baris = baca_log(csv_path)
    kolom = kolom or list(KEPALA_BAKU)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = nama_sheet(nama_sheet_manual or _kode_dari_nama(csv_path))

    kepala_fill = PatternFill("solid", fgColor="1F4E78")
    kepala_font = Font(bold=True, color="FFFFFF")
    fill_status = {
        "OK": PatternFill("solid", fgColor="C6EFCE"),
        "PERLU DICEK": PatternFill("solid", fgColor="FFEB9C"),
    }

    for c, nama in enumerate(kolom, 1):
        sel = ws.cell(row=1, column=c, value=JUDUL.get(nama, nama))
        sel.fill = kepala_fill
        sel.font = kepala_font
        sel.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(c)].width = LEBAR.get(nama, 18)

    for r, isi in enumerate(baris, 2):
        for c, nama in enumerate(kolom, 1):
            nilai = isi.get(nama, "")
            if nama == "total":
                try:
                    nilai = int(str(nilai).strip())
                except (TypeError, ValueError):
                    pass
            sel = ws.cell(row=r, column=c, value=nilai)
            if nama == "catatan":
                sel.alignment = Alignment(wrap_text=True, vertical="top")
        status = str(isi.get("status", "")).strip().upper()
        if status in fill_status:
            for c in range(1, len(kolom) + 1):
                ws.cell(row=r, column=c).fill = fill_status[status]

    ws.freeze_panes = "A2"
    if baris:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(kolom))}{len(baris) + 1}"

    tujuan = os.path.join(folder, _nama_keluaran(csv_path))
    wb.save(tujuan)
    return tujuan


def ekspor_semua(folder_csv, jenis="konsi", folder_keluaran=None):
    """Ekspor semua log satu metode di folder_csv. Return daftar (csv, xlsx)."""
    awalan = awalan_untuk(jenis)
    pola = re.compile(r"^" + re.escape(awalan) + r"[A-Za-z0-9]{2}\.csv$")
    hasil = []
    for nama in sorted(os.listdir(folder_csv)):
        if not pola.match(nama):
            continue
        csv_path = os.path.join(folder_csv, nama)
        hasil.append((csv_path, ekspor(csv_path, folder_keluaran)))
    return hasil


def _nama_keluaran(csv_path):
    dasar = os.path.splitext(os.path.basename(csv_path))[0]
    return dasar + ".xlsx"


def _kode_dari_nama(csv_path):
    m = re.search(r"([A-Za-z0-9]{2})$", os.path.splitext(os.path.basename(csv_path))[0])
    return f"Log {m.group(1).upper()}" if m else "Log"


def main():
    ap = argparse.ArgumentParser(description="Ekspor log input ke xlsx")
    ap.add_argument("log", nargs="?", help="satu file log CSV")
    ap.add_argument("--folder", help="folder berisi file log (ekspor semua)")
    ap.add_argument(
        "--jenis",
        choices=sorted(AWALAN),
        default="konsi",
        help="metode input log yang diekspor saat memakai --folder",
    )
    ap.add_argument("--keluaran", help=f"folder hasil (bawaan: {FOLDER_KELUARAN})")
    args = ap.parse_args()

    if args.log:
        tujuan = ekspor(args.log, args.keluaran)
        print("XLSX dibuat:", tujuan)
    elif args.folder:
        hasil = ekspor_semua(args.folder, args.jenis, args.keluaran)
        if not hasil:
            print("Tidak ada file log yang cocok di folder itu.")
        for csv_path, tujuan in hasil:
            print(f"{os.path.basename(csv_path)} -> {tujuan}")
    else:
        ap.error("isi salah satu: file log, atau --folder")


if __name__ == "__main__":
    main()
