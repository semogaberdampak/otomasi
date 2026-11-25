"""Uji regresi pembacaan nota PDF untuk konversi_thermal.

Membuat PDF nota sintetis (A4) lalu memastikan parser mengambil nomor,
tanggal, pelanggan, item, dan total dengan benar.

Jalankan: python uji_regresi_nota.py
"""

import os
import tempfile
import unittest

import pymupdf

import konversi_thermal as kt

LEBAR = 595.0  # lebar A4 dalam poin


def _tulis(halaman, x, y, teks, ukuran=9):
    halaman.insert_text((x, y), teks, fontname="helv", fontsize=ukuran)


def buat_pdf_nota(path):
    """Membuat nota A4 sintetis dengan tata letak kolom seperti Takom."""
    dokumen = pymupdf.open()
    halaman = dokumen.new_page(width=LEBAR, height=842)

    # Kop dan data nota
    _tulis(halaman, 40, 50, "PT UJI COBA", 12)
    _tulis(halaman, 40, 65, "Jl. Contoh No. 1")
    _tulis(halaman, 0.55 * LEBAR, 50, "Nomor : 12345")
    _tulis(halaman, 0.55 * LEBAR, 65, "Tanggal : 24-11-26")
    _tulis(halaman, 0.55 * LEBAR, 80, "Kepada : BUDI SANTOSO")

    # Judul kolom tabel
    y = 120
    _tulis(halaman, 40, y, "Kode")
    _tulis(halaman, 0.20 * LEBAR, y, "Barang")
    _tulis(halaman, 0.55 * LEBAR, y, "Harga")
    _tulis(halaman, 0.66 * LEBAR, y, "Qty")
    _tulis(halaman, 0.72 * LEBAR, y, "Disc")
    _tulis(halaman, 0.80 * LEBAR, y, "PPN")
    _tulis(halaman, 0.90 * LEBAR, y, "Subtotal")

    # Baris item 1: nama barang memuat angka ("80") yang bukan harga.
    y += 20
    _tulis(halaman, 40, y, "A001")
    for i, kata in enumerate(("KERTAS", "A4", "80", "GR")):
        _tulis(halaman, 0.20 * LEBAR + i * 45, y, kata)
    _tulis(halaman, 0.55 * LEBAR, y, "12.000")
    _tulis(halaman, 0.66 * LEBAR, y, "2")
    _tulis(halaman, 0.72 * LEBAR, y, "0")
    _tulis(halaman, 0.80 * LEBAR, y, "0")
    _tulis(halaman, 0.90 * LEBAR, y, "24.000")

    # Baris item 2: qty desimal dengan koma.
    y += 20
    _tulis(halaman, 40, y, "B002")
    for i, kata in enumerate(("PULPEN", "BIRU")):
        _tulis(halaman, 0.20 * LEBAR + i * 50, y, kata)
    _tulis(halaman, 0.55 * LEBAR, y, "12.000")
    _tulis(halaman, 0.66 * LEBAR, y, "1,5")
    _tulis(halaman, 0.72 * LEBAR, y, "0")
    _tulis(halaman, 0.80 * LEBAR, y, "0")
    _tulis(halaman, 0.90 * LEBAR, y, "18.000")

    # Total pembayaran
    y += 30
    _tulis(halaman, 40, y, "Total")
    _tulis(halaman, 0.85 * LEBAR, y, "42.000")
    y += 18
    _tulis(halaman, 40, y, "Pembayaran")
    _tulis(halaman, 0.85 * LEBAR, y, "50.000")
    y += 18
    _tulis(halaman, 40, y, "Kembalian")
    _tulis(halaman, 0.85 * LEBAR, y, "8.000")
    y += 18
    _tulis(halaman, 40, y, "Terima kasih")

    dokumen.save(path)
    dokumen.close()


class UjiAngka(unittest.TestCase):
    def test_format_ribuan_dan_desimal(self):
        kasus = {
            "72.072": 72072,
            "80,000": 80000,
            "12,5": 12.5,
            "1.234,56": 1234.56,
            "1,234.56": 1234.56,
            "12.345.678": 12345678,
            "-5.000": -5000,
            "0": 0,
        }
        for teks, harapan in kasus.items():
            with self.subTest(teks=teks):
                self.assertEqual(kt._angka(teks), harapan)

    def test_nilai_tidak_valid(self):
        for teks in ("", "abc", None, "-", ","):
            with self.subTest(teks=teks):
                self.assertIsNone(kt._angka(teks))


class UjiBacaNota(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.mkdtemp(prefix="uji_nota_")
        self.path = os.path.join(self.folder, "nota.pdf")
        buat_pdf_nota(self.path)
        self.nota = kt.baca_nota(self.path)

    def test_header(self):
        self.assertEqual(self.nota["judul"], "PT UJI COBA")
        self.assertEqual(self.nota["nomor"], "12345")
        self.assertEqual(self.nota["tanggal"], "24-11-26")
        self.assertEqual(self.nota["pelanggan"], "BUDI SANTOSO")

    def test_item_angka_di_nama_barang(self):
        self.assertEqual(len(self.nota["items"]), 2)
        item = self.nota["items"][0]
        self.assertEqual(item["kode"], "A001")
        self.assertEqual(item["nama"], "KERTAS A4 80 GR")
        self.assertEqual(item["harga"], 12000)
        self.assertEqual(item["qty"], 2)
        self.assertEqual(item["sub"], 24000)

    def test_qty_desimal(self):
        item = self.nota["items"][1]
        self.assertEqual(item["nama"], "PULPEN BIRU")
        self.assertEqual(item["qty"], 1.5)
        self.assertEqual(item["sub"], 18000)

    def test_total_bayar_kembali(self):
        self.assertEqual(self.nota["total"], 42000)
        self.assertEqual(self.nota["bayar"], 50000)
        self.assertEqual(self.nota["kembali"], 8000)

    def test_susun_baris_tidak_error(self):
        baris = kt.susun_baris(self.nota, {})
        teks = "\n".join(t for t, _ in baris)
        self.assertIn("KERTAS A4 80 GR", teks)
        self.assertIn("42.000", teks)


class UjiNamaHasil(unittest.TestCase):
    def test_tabrakan_nama_diberi_akhiran(self):
        folder = os.path.join("hasil")
        terpakai = set()
        pertama = kt.nama_hasil(os.path.join("a", "nota.pdf"), folder, terpakai)
        kedua = kt.nama_hasil(os.path.join("b", "nota.pdf"), folder, terpakai)
        self.assertEqual(pertama, os.path.join(folder, "nota_thermal.pdf"))
        self.assertEqual(kedua, os.path.join(folder, "nota_thermal_2.pdf"))

    def test_tanpa_set_tetap_seperti_dulu(self):
        hasil = kt.nama_hasil(os.path.join("a", "nota.pdf"), "hasil")
        self.assertEqual(hasil, os.path.join("hasil", "nota_thermal.pdf"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
