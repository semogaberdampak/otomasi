#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Input otomatis lewat form INPUT KREDIT di aplikasi Java "Sales AND Distribution PT Takom".

DUPLIKAT dari isi_stok_opname.py (metode Input Konsi / Stok Opname Konsinyasi).
Metode input produknya BERBEDA, jadi filenya sengaja dipisah supaya:

  * log progres tidak tercampur  -> log-hasil-kredit-<KODE>.csv
  * jendela yang dicari berbeda: "STOK OPNAME", sedangkan Input Konsi memakai
    "Update Stok Opname Konsinyasi" (yang otomatis dikecualikan di sini)
  * kolom tujuan angka bisa berbeda (kolom Qty kredit, bukan Fisik)

Alur per produk (sementara, disamakan dulu dengan alur konsi):
  1. ketik Kode Produk di kolom Kode Prod -> Enter
  2. muncul popup "PENCARIAN BARANG DAGANGAN"
  3. panah bawah 1x -> Ctrl+C -> baca isi baris dari clipboard dan cocokkan
     dengan Excel. Clipboard gagal -> OCR sebagai cadangan.
       - cocok  -> Enter (pilih produk)
       - tidak  -> tandai "PERLU DICEK" di log + screenshot, SKRIP BERHENTI
  4. ketik angka dari kolom Total (F) -> Enter
  5. (opsional) verifikasi baris di tabel lewat OCR

Bagian yang PALING mungkin perlu disesuaikan ada di blok PENGATURAN di bawah
(TITLE_DIALOG, KOLOM_ANGKA, TAB_SEBELUM_ANGKA, KUNCI_SELESAI). Semua pengaturan
khusus kredit diberi tanda [KREDIT] agar mudah dicari.

Jendela target: "STOK OPNAME" (Nomor / Tanggal / Jenis Produk, grid 'Kode Prod.',
field Total di kanan bawah). Di jendela ini tombol SIMPAN ditekan manual.

Skrip TIDAK menekan SIMPAN. Periksa hasilnya dulu, lalu simpan manual.
Darurat: gerakkan mouse ke POJOK KIRI-ATAS layar -> skrip berhenti.

Cara pakai:
    python isi_input_kredit.py stok-opname.xlsx --kode JR --limit 5
"""
import argparse
import csv
import ctypes
import difflib
import os
import re
import shutil
import subprocess
import sys
import time
from datetime import datetime

# ====================== PENGATURAN (sesuaikan bila perlu) ======================
TESSERACT_CMD = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# [KREDIT] Judul jendela form input kredit: di aplikasi Java form ini berjudul
# "STOK OPNAME" (header Nomor / Tanggal / Jenis Produk, grid 'Kode Prod.',
# field Total di kanan bawah). Pencocokan memakai "mengandung".
TITLE_DIALOG = "STOK OPNAME"
# Jendela konsi juga mengandung "Stok Opname", jadi HARUS dikecualikan agar
# tab Input Kredit tidak mengambil jendela milik Input Konsi (dan sebaliknya).
TITLE_DIALOG_KECUALI = ("konsinyasi",)
TITLE_POPUP = "PENCARIAN BARANG DAGANGAN"

# [KREDIT] Nama sheet Excel. Sheet "Input Kredit" dipakai lebih dulu bila ada,
# kalau tidak ada dipakai "Stok Opname" (format kolom sama: Produk ID / Nama
# Produk / Total).
SHEET_KREDIT = "Input Kredit"
SHEET_CADANGAN = "Stok Opname"

# [KREDIT] Kolom tujuan angka pada form kredit. Bila setelah produk dipilih
# kursor belum berada di kolom angka, isi TAB_SEBELUM_ANGKA dengan jumlah Tab.
KOLOM_ANGKA = "Qty"        # hanya untuk pesan/log
TAB_SEBELUM_ANGKA = 0
KUNCI_SELESAI = "enter"    # tombol penutup setelah angka diketik

COUNTDOWN_DETIK = 8        # waktu untuk klik sel Kode Prod pertama (baris kosong)
POPUP_TIMEOUT = 8          # tunggu popup muncul (detik)
HASIL_TIMEOUT = 7          # tunggu hasil pencarian terisi (detik)
POPUP_TUNGGU = 1.2         # jeda setelah popup muncul sebelum panah bawah (detik)
THRESHOLD_NAMA_CLIPBOARD = 0.75  # ID harus SAMA PERSIS; nama cukup mirip (typo transkripsi)
THRESHOLD_ID = 0.85        # kemiripan ID (toleransi salah baca OCR)
THRESHOLD_NAMA = 0.85      # kemiripan nama produk
PANJANG_NAMA_BANDING = 28  # nama panjang bisa terpotong di kolom -> bandingkan awalnya saja

# Area baca (pecahan 0..1 dari ukuran jendela, jadi tidak tergantung resolusi)
# (kiri, atas, kanan, bawah)
AREA_POPUP_BARIS = (0.00, 0.17, 1.00, 0.32)   # header + baris hasil pertama
AREA_TABEL_DIALOG = (0.00, 0.28, 0.95, 0.88)  # tabel Kode/Nama/Qty/...
# ===============================================================================

DEBUG_DIR = "debug"
# [KREDIT] Awalan log dibedakan dari Input Konsi supaya progres kedua metode
# tidak saling dianggap "sudah OK".
AWALAN_LOG = "log-hasil-kredit"

# Folder kerja (folder file xlsx). Kosong = folder saat skrip dijalankan.
# Diisi oleh GUI agar log dan debug tersimpan di samping file xlsx.
FOLDER_KERJA = ""


def _path(nama):
    return os.path.join(FOLDER_KERJA, nama) if FOLDER_KERJA else nama


class Berhenti(Exception):
    pass


# Diisi True oleh GUI saat tombol HENTIKAN ditekan. Tidak pernah memutus paksa
# langkah yang sedang berjalan; hanya dihentikan di titik aman (lihat cek_berhenti).
DIMINTA_BERHENTI = False


def cek_berhenti():
    """Lempar Berhenti bila GUI/tombol meminta penghentian."""
    if DIMINTA_BERHENTI:
        raise Berhenti("dihentikan pengguna (tombol HENTIKAN)")


# ----------------------------- fungsi murni (bisa diuji) ----------------------
def norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def best_ratio(needle, hay):
    """Kemiripan terbaik needle di dalam hay (jendela geser)."""
    needle, hay = norm(needle), norm(hay)
    if not needle:
        return 0.0
    if needle in hay:
        return 1.0
    n = len(needle)
    best = 0.0
    for w in (n - 1, n, n + 1):
        if w <= 0 or w > len(hay):
            continue
        for i in range(0, len(hay) - w + 1):
            r = difflib.SequenceMatcher(None, needle, hay[i:i + w]).ratio()
            if r > best:
                best = r
    if best == 0.0:
        best = difflib.SequenceMatcher(None, needle, hay).ratio()
    return best


SUMBER_ANGKA = ("total", "fisik")

# Nama kolom yang mungkin dipakai di file Excel (hasil konversi PDF memakai
# nama yang sama dengan judul kolom pada PDF).
ALIAS_KOLOM = {
    "produk id": ("produk id", "kode produk", "kode barang", "kode"),
    "nama produk": ("nama produk", "nama prod", "nama barang", "nama"),
    "harga": ("harga", "harga satuan"),
    "fisik": ("fisik", "stock fisik", "stok fisik", "jumlah fisik", "qty fisik"),
    "total": ("total", "jumlah", "total stok"),
    "no": ("no", "nomor", "no."),
}


def _angka_sel(teks):
    """Angka dari satu sel Excel: 12, "12", "1.200", "12,5"."""
    if isinstance(teks, bool):
        return None
    if isinstance(teks, (int, float)):
        return int(teks) if float(teks).is_integer() else round(float(teks), 2)
    teks = str(teks or "").strip()
    if not teks:
        return None
    if re.fullmatch(r"-?\d{1,3}(?:\.\d{3})+", teks):   # 1.200 (ribuan)
        return int(teks.replace(".", ""))
    try:
        nilai = float(teks.replace(",", "."))
    except ValueError:
        return None
    return int(nilai) if nilai.is_integer() else round(nilai, 2)


def _hitung_ekspresi(teks):
    """Hitung "12+3", "10-2", "2x5" (kali/bagi didahulukan). None bila bukan hitungan."""
    teks = teks.replace(" ", "").replace(",", ".")
    if not re.fullmatch(r"\d+(?:\.\d+)?(?:[-+*/]\d+(?:\.\d+)?)+", teks):
        return None
    angka = [float(n) for n in re.findall(r"\d+(?:\.\d+)?", teks)]
    operator = re.findall(r"[-+*/]", teks)
    nilai = [angka[0]]
    sisa = []
    for op, n in zip(operator, angka[1:]):
        if op == "*":
            nilai[-1] *= n
        elif op == "/":
            if not n:
                return None
            nilai[-1] /= n
        else:
            sisa.append(op)
            nilai.append(n)
    total = nilai[0]
    for op, n in zip(sisa, nilai[1:]):
        total = total + n if op == "+" else total - n
    if abs(total - round(total)) < 1e-9:
        return int(round(total))
    return round(total, 2)


def hitung_fisik(nilai):
    """Angka kolom Fisik, termasuk tulisan hitung hasil tulis tangan.

    Contoh yang dikenali: 12, "12+3", "10 - 2", "2 x 5", "12+3=15",
    "12:3". Bila ada tanda "=", angka di belakangnya dipakai (itulah hasil
    hitung yang ditulis tangan); bila tidak ada, ekspresinya dihitung sendiri.
    """
    if isinstance(nilai, (int, float)) and not isinstance(nilai, bool):
        return _angka_sel(nilai)
    teks = str(nilai or "").strip()
    if not teks:
        return None
    teks = (
        teks.replace("×", "*")
        .replace("÷", "/")
        .replace("x", "*")
        .replace("X", "*")
        .replace(":", "/")
    )
    kiri, _, kanan = teks.partition("=")
    if kanan.strip():
        hasil = _angka_sel(kanan)
        if hasil is not None:
            return hasil
    hasil = _hitung_ekspresi(kiri)
    if hasil is not None:
        return hasil
    return _angka_sel(teks)


def _cocok_nama(head, kunci):
    """Indeks kolom untuk `kunci` (dicari lewat ALIAS_KOLOM), atau None."""
    for nama in ALIAS_KOLOM.get(kunci, (kunci,)):
        if nama in head:
            return head[nama]
    return None


def cari_kepala(ws, perlu=("produk id", "nama produk"), maks_baris=40):
    """Cari baris judul kolom di beberapa baris teratas sheet.

    Excel hasil konversi PDF menaruh judul tabel ("Halaman 1 - Tabel 1") di
    atas judul kolom, jadi judul kolom tidak selalu baris pertama.
    Return (nomor_baris, dict nama->indeks) atau (None, {}).
    """
    for nomor, baris in enumerate(
        ws.iter_rows(min_row=1, max_row=maks_baris, values_only=True), 1
    ):
        head = {
            str(nilai).strip().lower(): i
            for i, nilai in enumerate(baris)
            if nilai is not None
        }
        if all(_cocok_nama(head, k) is not None for k in perlu):
            return nomor, head
    return None, {}


def baca_excel(path, kode, sumber="total"):
    """Baca baris dari file xlsx.

    `sumber` = "total" (kolom Total) atau "fisik" (kolom Fisik; tulisan
    hitung seperti "12+3" ikut dihitung lewat hitung_fisik).
    """
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    if SHEET_KREDIT in wb.sheetnames:
        ws = wb[SHEET_KREDIT]
    elif SHEET_CADANGAN in wb.sheetnames:
        ws = wb[SHEET_CADANGAN]
    else:
        ws = wb.worksheets[0]
    kolom = "fisik" if str(sumber).strip().lower().startswith("f") else "total"
    nomor_kepala, head = cari_kepala(
        ws, ("produk id", "nama produk", kolom)
    )
    if nomor_kepala is None:
        raise ValueError(
            f"Kolom 'Produk ID', 'Nama Produk', dan '{kolom.title()}' tidak "
            "ditemukan di 40 baris pertama sheet ini."
        )
    ci = _cocok_nama(head, "produk id")
    cn = _cocok_nama(head, "nama produk")
    ca = _cocok_nama(head, kolom)
    out = []
    for row in ws.iter_rows(min_row=nomor_kepala + 1, values_only=True):
        pid = row[ci] if ci < len(row) else None
        nama = row[cn] if cn < len(row) else ""
        angka = row[ca] if ca < len(row) else None
        if not pid or not str(pid).strip():
            continue
        pid = str(pid).strip()
        if kode and pid[4:6].upper() != kode.upper():
            continue
        nilai = hitung_fisik(angka) if kolom == "fisik" else _angka_sel(angka)
        if nilai in (None, ""):
            continue            # kolom angka kosong -> dilewati (tidak diinput)
        out.append({"id": pid, "nama": str(nama).strip(), "total": int(nilai)})
    return out


def log_untuk(kode):
    """Satu kode = satu file log, terpisah dari log metode Input Konsi."""
    return _path(f"{AWALAN_LOG}-{str(kode).strip().upper()}.csv")


def sudah_ok(log_file):
    done = set()
    if os.path.exists(log_file):
        with open(log_file, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                if r.get("status") == "OK":
                    done.add(r["id"])
    return done


# Status log untuk baris yang sengaja dilewati (tombol LEWATI); baris itu akan
# diinput manual oleh pengguna dan tidak dicoba lagi saat LANJUTKAN.
STATUS_LEWAT = "LEWAT"


def status_per_id(log_file):
    """Status TERAKHIR tiap ID di log (dict id -> status)."""
    hasil = {}
    if os.path.exists(log_file):
        with open(log_file, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                if r.get("id"):
                    hasil[r["id"]] = r.get("status")
    return hasil


def sudah_selesai(log_file):
    """ID yang sudah OK atau sengaja dilewati (status LEWAT)."""
    return {
        i for i, s in status_per_id(log_file).items()
        if s in ("OK", STATUS_LEWAT)
    }


def tulis_log(row, log_file):
    baru = not os.path.exists(log_file)
    with open(log_file, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        if baru:
            w.writerow(["waktu", "id", "nama", "total", "status", "catatan"])
        w.writerow(row)


# ----------------------------- fungsi GUI -------------------------------------
G = {}


def cari_tesseract(path_manual=None):
    """Cari tesseract.exe yang BENAR-BENAR bisa dijalankan. Return (path, catatan)."""
    kandidat = []
    if path_manual:
        kandidat.append(path_manual)
    kandidat.append(TESSERACT_CMD)
    for env in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        base = os.environ.get(env)
        if base:
            kandidat.append(os.path.join(base, "Tesseract-OCR", "tesseract.exe"))
            kandidat.append(os.path.join(base, "Programs", "Tesseract-OCR", "tesseract.exe"))
    w = shutil.which("tesseract.exe")
    if w:
        kandidat.append(w)
    catatan, dilihat = [], set()
    for c in kandidat:
        if not c or c.lower() in dilihat:
            continue
        dilihat.add(c.lower())
        if not os.path.isfile(c):
            continue
        try:
            r = subprocess.run([c, "--version"], capture_output=True, text=True, timeout=15)
            if r.returncode == 0:
                return c, catatan
            catatan.append(f"{c}: kode keluar {r.returncode} {r.stderr.strip()[:120]}")
        except Exception as e:
            catatan.append(f"{c}: {e}")
    return None, catatan


def init_gui(path_tesseract=None):
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)   # koordinat = pixel asli
    except Exception:
        pass
    import pyautogui
    import pygetwindow
    import pytesseract
    from PIL import ImageOps
    exe, catatan = cari_tesseract(path_tesseract)
    if not exe:
        print("\n!!! Tesseract OCR tidak bisa dijalankan.")
        for c in catatan:
            print("    -", c)
        print("    Install Tesseract (build 64-bit, mis. dari UB Mannheim), lalu jalankan lagi,")
        print("    atau tunjukkan lokasinya:  --tesseract \"C:\\...\\tesseract.exe\"")
        sys.exit(4)
    pytesseract.pytesseract.tesseract_cmd = exe
    print("Tesseract OK:", exe)
    pyautogui.FAILSAFE = True
    pyautogui.PAUSE = 0.05
    G.update(pg=pyautogui, gw=pygetwindow, tess=pytesseract, ops=ImageOps)
    os.makedirs(_path(DEBUG_DIR), exist_ok=True)


def cari_jendela(bagian_judul, kecuali=()):
    for w in G["gw"].getAllWindows():
        judul = (w.title or "").lower()
        if bagian_judul.lower() not in judul:
            continue
        if any(k.lower() in judul for k in kecuali):
            continue
        if w.width > 50 and w.visible:
            return w
    return None


def cari_dialog():
    """Jendela form input kredit (bukan jendela konsinyasi)."""
    return cari_jendela(TITLE_DIALOG, TITLE_DIALOG_KECUALI)


def tunggu_jendela(judul, timeout, ada=True, kecuali=()):
    t0 = time.time()
    while time.time() - t0 < timeout:
        cek_berhenti()
        w = cari_jendela(judul, kecuali)
        if bool(w) == ada:
            return w
        time.sleep(0.2)
    return None


def fokus(w):
    try:
        w.activate()
    except Exception:
        pass            # pygetwindow kadang error walau fokus berhasil
    time.sleep(0.3)


def ambil(w, area):
    fx0, fy0, fx1, fy1 = area
    left, top, wd, ht = w.left, w.top, w.width, w.height
    region = (int(left + fx0 * wd), int(top + fy0 * ht),
              max(1, int((fx1 - fx0) * wd)), max(1, int((fy1 - fy0) * ht)))
    img = G["pg"].screenshot(region=region)
    img = img.convert("L")
    img = img.resize((img.width * 3, img.height * 3))
    return G["ops"].autocontrast(img)


def ocr_baris(img):
    txt = G["tess"].image_to_string(img, config="--psm 6")
    return [l.strip() for l in txt.splitlines() if l.strip()]


def baris_header(line):
    kata = sum(1 for k in ("nama", "isbn", "kategori", "price", "status") if k in line.lower())
    return kata >= 2


SENTINEL = "__KOSONG_INPUT_KREDIT__"


def baca_clipboard_baris():
    """Ctrl+C pada baris terpilih di popup. Return list kolom, atau None bila gagal."""
    import pyperclip
    pyperclip.copy(SENTINEL)
    time.sleep(0.1)
    G["pg"].hotkey("ctrl", "c")
    for _ in range(6):
        time.sleep(0.2)
        txt = pyperclip.paste()
        if txt and txt != SENTINEL:
            kolom = [k.strip() for k in re.split(r"[\t\r\n]+", txt) if k.strip()]
            return kolom
    return None


def cek_baris_clipboard(kolom, rec):
    """ID harus sama persis (abaikan spasi/huruf besar), nama cukup mirip."""
    if len(kolom) < 2:
        return False, f"isi clipboard tidak lengkap: {kolom}"
    sid, snama = kolom[0], kolom[1]
    if norm(sid) != norm(rec["id"]):
        return False, f"ID di baris terpilih '{sid}' != Excel '{rec['id']}' (nama sistem: '{snama}')"
    r_nm = best_ratio(rec["nama"][:PANJANG_NAMA_BANDING], snama)
    if r_nm < THRESHOLD_NAMA_CLIPBOARD:
        return False, (f"ID sama tapi nama beda: sistem='{snama}' vs Excel='{rec['nama']}' "
                       f"(mirip {r_nm:.2f})")
    return True, f"sistem: {snama} | " + " | ".join(kolom[2:])


def cek_baris_pertama_popup(pop, rec):
    img = ambil(pop, AREA_POPUP_BARIS)
    try:
        img.save(_path(os.path.join(DEBUG_DIR, "popup_crop_terakhir_kredit.png")))
    except Exception:
        pass
    lines = [l for l in ocr_baris(img) if not baris_header(l)]
    if not lines:
        return False, "(hasil pencarian kosong)"
    line = lines[0]
    r_id = best_ratio(rec["id"], line)
    r_nm = best_ratio(rec["nama"][:PANJANG_NAMA_BANDING], line)
    ok = r_id >= THRESHOLD_ID and r_nm >= THRESHOLD_NAMA
    return ok, f"OCR='{line}' | mirip ID={r_id:.2f} nama={r_nm:.2f}"


def cek_tabel_dialog(dlg, rec, cek_angka=True):
    img = ambil(dlg, AREA_TABEL_DIALOG)
    lines = ocr_baris(img)
    cocok = [l for l in lines if best_ratio(rec["id"], l) >= THRESHOLD_ID]
    if not cocok:
        return False, "baris produk tidak terbaca di tabel"
    line = cocok[-1]
    if cek_angka:
        angka = re.findall(r"(?<![\w.])-?\d{1,4}(?![\w])", line)
        if str(rec["total"]) not in angka:
            return False, f"angka {KOLOM_ANGKA} {rec['total']} tidak terbaca di baris: '{line}'"
    return True, line


def simpan_debug(nama, w):
    try:
        G["pg"].screenshot().save(_path(os.path.join(DEBUG_DIR, nama + ".png")))
    except Exception:
        pass


def masalah(rec, urut, pesan, log_file):
    simpan_debug(f"kredit_{urut:04d}_{rec['id']}", None)
    tulis_log([datetime.now().isoformat(timespec="seconds"), rec["id"], rec["nama"],
               rec["total"], "PERLU DICEK", pesan], log_file)
    try:
        import winsound
        winsound.Beep(1000, 600)
    except Exception:
        pass
    print(f"\n!!! PERLU DICEK  {rec['id']} - {rec['nama']}\n    {pesan}")
    print("    Skrip berhenti. Layar dibiarkan apa adanya supaya bisa Anda periksa.")
    raise Berhenti(pesan)


def proses(rec, urut, args, log_file):
    try:
        _proses(rec, urut, args, log_file)
    except (Berhenti, G["pg"].FailSafeException):
        raise
    except Exception as e:            # error tak terduga -> catat dan berhenti rapi
        masalah(rec, urut, f"error tak terduga: {type(e).__name__}: {e}", log_file)


def _proses(rec, urut, args, log_file):
    cek_berhenti()
    dlg = cari_dialog()
    if not dlg:
        masalah(rec, urut, f"jendela '{TITLE_DIALOG}' tidak ditemukan", log_file)
    fokus(dlg)

    # 1) ketik kode produk -> Enter
    G["pg"].write(rec["id"], interval=0.03)
    G["pg"].press("enter")

    # 2) tunggu popup pencarian barang
    pop = tunggu_jendela(TITLE_POPUP, POPUP_TIMEOUT)
    if not pop:
        masalah(rec, urut, "popup 'PENCARIAN BARANG DAGANGAN' tidak muncul", log_file)

    # 3) pilih baris pertama (panah bawah 1x), baca isinya, verifikasi, baru Enter
    pop = cari_jendela(TITLE_POPUP) or pop
    fokus(pop)
    time.sleep(POPUP_TUNGGU)
    G["pg"].press("down")
    time.sleep(0.25)
    kolom = baca_clipboard_baris()
    if kolom is None:
        time.sleep(1.0)                      # mungkin hasil belum selesai dimuat
        kolom = baca_clipboard_baris()
    if kolom is not None:
        ok, info = cek_baris_clipboard(kolom, rec)
        metode = "clipboard"
    else:                                    # cadangan: OCR (kurang akurat)
        pop = cari_jendela(TITLE_POPUP) or pop
        ok, info = cek_baris_pertama_popup(pop, rec)
        metode = "OCR"
        info = "(clipboard gagal, pakai OCR) " + info
    if not ok:
        masalah(rec, urut, "baris hasil tidak cocok / tidak ditemukan. " + info, log_file)
    G["pg"].press("enter")
    catatan_sistem = info if metode == "clipboard" else info[:120]
    if tunggu_jendela(TITLE_POPUP, 6, ada=False) is not None:
        masalah(rec, urut, "popup tidak menutup setelah memilih produk", log_file)
    time.sleep(0.3)

    # 4) kolom angka (Qty kredit) -> ketik angka -> kunci selesai
    #    [KREDIT] Bila kursor belum di kolom angka, atur TAB_SEBELUM_ANGKA.
    for _ in range(TAB_SEBELUM_ANGKA):
        G["pg"].press("tab")
    G["pg"].write(str(rec["total"]), interval=0.03)
    G["pg"].press(KUNCI_SELESAI)
    time.sleep(0.5)

    # 5) verifikasi baris di tabel
    if args.verifikasi_tabel:
        dlg = cari_dialog()
        if not dlg:
            masalah(rec, urut, "jendela input kredit hilang setelah input", log_file)
        ok, info = cek_tabel_dialog(dlg, rec, cek_angka=not args.no_cek_fisik)
        if not ok:
            masalah(rec, urut, "verifikasi tabel gagal: " + info, log_file)

    tulis_log([datetime.now().isoformat(timespec="seconds"), rec["id"], rec["nama"],
               rec["total"], "OK", catatan_sistem], log_file)


def main():
    ap = argparse.ArgumentParser(description="Input kredit otomatis")
    ap.add_argument("xlsx")
    ap.add_argument("--kode", required=True, help="kode produk 2 huruf, mis. JR")
    ap.add_argument("--sumber", choices=SUMBER_ANGKA, default="total",
                    help="kolom angka yang dibaca: total (bawaan) atau fisik")
    ap.add_argument("--limit", type=int, default=0, help="uji coba: hanya N baris")
    ap.add_argument("--no-cek-fisik", action="store_true",
                    help="jangan cek angka lewat OCR (jika OCR angka sering salah)")
    ap.add_argument("--verifikasi-tabel", action="store_true",
                    help="(opsional) cek baris di tabel lewat OCR setelah input")
    ap.add_argument("--tesseract", help="lokasi tesseract.exe bila tidak terdeteksi otomatis")
    args = ap.parse_args()

    log_file = log_untuk(args.kode)
    semua = baca_excel(args.xlsx, args.kode, args.sumber)
    selesai = sudah_selesai(log_file)
    todo = [r for r in semua if r["id"] not in selesai]
    if args.limit:
        todo = todo[:args.limit]
    print(f"Kode {args.kode}: {len(semua)} baris punya {args.sumber.title()}, "
          f"{len(selesai & {r['id'] for r in semua})} sudah OK di log, "
          f"{len(todo)} akan diproses.")
    print(f"Log kredit kode ini: {log_file}")
    if not todo:
        return

    init_gui(args.tesseract)
    print(f"\nKlik sel 'Kode Prod' di BARIS KOSONG pertama pada form Input Kredit. "
          f"Mulai dalam {COUNTDOWN_DETIK} detik... (mouse ke pojok kiri-atas = berhenti)")
    for s in range(COUNTDOWN_DETIK, 0, -1):
        print(f"  {s}", end="\r", flush=True)
        time.sleep(1)

    try:
        for i, rec in enumerate(todo, 1):
            print(f"[{i}/{len(todo)}] {rec['id']}  {rec['nama']}  -> {rec['total']}")
            proses(rec, i, args, log_file)
        print("\nSelesai. Periksa tabel, lalu tekan SIMPAN secara manual.")
    except Berhenti:
        sys.exit(2)
    except G["pg"].FailSafeException:
        print("\nDihentikan lewat fail-safe (mouse di pojok layar).")
        sys.exit(3)


if __name__ == "__main__":
    main()
