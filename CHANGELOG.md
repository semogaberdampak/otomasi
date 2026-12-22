# Changelog

Format mengikuti [Keep a Changelog](https://keepachangelog.com/) dan
[Semantic Versioning](https://semver.org/lang/id/). Entri baru ditambahkan
otomatis oleh `python rilis.py`.

## [1.12.1] - 2026-12-22
- Tab **Changelog** dipindah ke samping tab **Pengaturan**.

## [1.12.0] - 2026-12-22
- Tambah tab **Changelog** di samping tab Automasi Jasper. Tab ini membaca
  `CHANGELOG.md` dan menampilkan seluruh riwayat versi dari build pertama
  sampai terbaru, dengan versi terbaru paling atas (urut menurun).

## [1.11.0] - 2026-12-22
- Tab **Automasi Jasper**: tambah **FORCE OVERWRITE**. File PDF lama dengan
  nama yang sama dihapus lebih dulu sebelum proses simpan, sehingga file hasil
  proses yang sedang berjalan selalu menang dan file lama hilang.
- Dialog timpa Windows (bila tetap muncul, misalnya file lama sedang dibuka)
  kini ditunggu dan diterima otomatis.

## [1.10.0] - 2026-12-22
- Tab **Automasi Jasper**: pagination otomatis kini memakai maksimal 20 baris
  per halaman. Tanggal transaksi (kolom ke-2) diperiksa sebelum tiap baris
  diproses; proses berhenti bila tanggal target sudah habis.
- Setelah klik tombol NEXT, aplikasi menekan TAB 3x untuk memilih transaksi
  pertama halaman baru, lalu menunggu sampai halaman baru benar-benar muncul.
  Bila halaman baru tidak muncul (koneksi lambat sekalipun), proses berhenti.

## [1.9.2] - 2026-12-17
- Perbaiki import file Excel di tab **Input Konsi**: semua kode kategori dari
  karakter ke-5 dan ke-6 Produk ID kembali muncul di pilihan kode (tidak lagi
  hanya kode `00`). Pilihan **Kode Lama** tetap ada sebagai fitur tambahan
  untuk Produk ID 6 digit angka.

## [1.9.1] - 2026-12-09
- Perbaiki LANJUTKAN agar meneruskan dari baris gagal, bukan mengulang dari awal

## [1.9.0] - 2026-12-09
- Tambah tombol **LEWATI** di tab Input Konsi dan Input Kredit. Tombol ini
  aktif saat proses berhenti karena satu baris gagal (`PERLU DICEK`);
  menekannya mencatat status **LEWAT** di log, sehingga baris itu tidak
  dicoba lagi oleh LANJUTKAN dan dapat diinput manual di aplikasi Java.
- Status dan jumlah baris yang dilewati ikut ditampilkan; opsi "Proses ulang
  semua baris" tetap memproses ulang baris yang dilewati.

## [1.8.1] - 2026-12-09
- Perbaiki pengecekan **Kode Lama** di tab Input Konsi: aplikasi Java
  menampilkan ID lengkap (mis. `1012011045`) sedangkan Excel berisi kode lama
  6 digit (`011045`). Kode lama kini dicocokkan sebagai **akhiran** ID sistem,
  sehingga baris yang benar tidak lagi berhenti dengan pesan "ID di baris
  terpilih ... != Excel ...". Produk ID biasa tetap harus sama persis.

## [1.8.0] - 2026-12-09
- Tombol **LANJUTKAN** pada tab Input Konsi dan Input Kredit kini
  **melanjutkan (resume) dari proses terakhir** yang dihentikan/gagal: baris
  yang sudah berstatus OK di log dilewati, dan status menampilkan jumlah baris
  yang sudah OK serta yang belum diproses. LANJUTKAN aktif otomatis bila masih
  ada sisa baris, termasuk setelah aplikasi ditutup di tengah proses.
- Tombol **MULAI INPUT** pada kedua tab diseragamkan (label, warna, dan
  perilaku saat berjalan).
- Tab **Input Konsi** hanya menampilkan kode **00** (digit ke-5 dan ke-6
  Produk ID), dengan pilihan tambahan **Kode Lama** bila di file xlsx terdapat
  Produk ID berupa 6 digit angka. Log kode lama disimpan sebagai
  `log-hasil-LAMA.csv`.
- Kembalikan format hasil Konversi PDF ke Excel ke 6 kolom
  (NO, PRODUK ID, NAMA PROD, HARGA, FISIK, TOTAL) sesuai
  "FORMAT otomasi.xlsx".

## [1.7.1] - 2026-12-04
- Luruskan halaman scan yang miring sebelum disusun jadi tabel

## [1.7.0] - 2026-12-04
- Samakan hasil konversi PDF ke Excel dengan format kolom tetap pengguna

## [1.6.0] - 2026-12-04
- Tambah rentang halaman konversi dan pilihan kolom Fisik di Input Konsi/Kredit
- Rinci catatan rilis 1.5.0 untuk pengguna

## [1.5.0] - 2026-12-04
- **Konversi PDF ke Excel** kini juga membaca **PDF hasil scan** (halaman
  berupa gambar/foto). OCR dijalankan otomatis hanya pada halaman yang tidak
  punya teks, lalu baris dan kolomnya disusun dari posisi teks: judul dan kaki
  halaman dibuang, sel yang terlipat dua baris disambung, dan tabel yang
  berlanjut ke halaman berikutnya tetap tidak mengulang judul kolom.
- Pustaka OCR (`rapidocr-onnxruntime`) dipasang lewat pip, jadi tidak perlu
  memasang program tambahan. Proses lebih lama daripada PDF berteks biasa.
- Pesan gagal dibedakan: OCR belum terpasang, atau OCR sudah mencoba tetapi
  tabel tidak dikenali (scan kurang tajam/miring).
- Rinci catatan rilis 1.4.1 untuk pengguna

## [1.4.1] - 2026-12-04
- Perbaikan **Konversi PDF ke Excel** yang gagal dengan pesan "tidak ada
  tabel yang terdeteksi" pada PDF yang tabelnya tidak bergaris (umum pada
  cetakan aplikasi gudang/Jasper). Tabel kini dicari dengan tiga cara
  berurutan: garis tegas, semua garis, lalu susunan teks.
- Halaman berisi paragraf biasa tidak lagi dipecah menjadi tabel palsu
  (tabel harus punya minimal 2 kolom dan 2 baris).
- Pesan gagal dibedakan: PDF hasil scan (perlu OCR) atau PDF yang teksnya
  terbaca tetapi susunan kolomnya belum bisa dikenali.

## [1.4.0] - 2026-12-04
- Tab **Pengaturan** kini punya **Konversi PDF ke Excel**: pilih satu atau
  beberapa berkas PDF, lalu simpan hasilnya sebagai `.xlsx`. Satu sheet per
  berkas PDF, judul kolom tebal dan dibekukan, garis tipis, lebar kolom
  mengikuti isi, angka diformat ribuan/desimal, dan tabel yang terpotong ke
  halaman berikutnya disambung tanpa mengulang judul kolom.
- Modul baru `pdf_ke_excel.py` (memakai PyMuPDF + openpyxl yang sudah ada, jadi
  tidak ada pustaka baru yang perlu dipasang).

## [1.3.0] - 2026-12-04
- Tab **Pengaturan** berisi pilihan **Always On Top** (jendela selalu di depan
  jendela lain). Pilihan langsung berlaku, disimpan ke `pengaturan.json`, dan
  dipakai lagi saat aplikasi dibuka berikutnya.
- Jendela aplikasi dilebarkan ke 640 px agar lima tab tetap terbaca utuh.

## [1.2.0] - 2026-12-04
- Distribusi tanpa .exe: satu berkas `launch.bat` mengunduh
  `AutoNota.zip` dari GitHub Releases, menimpa berkas program saja (data lokal
  seperti pengaturan, log, dan `debug/` tetap aman), memasang
  `requirements.txt` sekali per versi, lalu menjalankan aplikasi.
- `rilis.py` kini membungkus kode menjadi `AutoNota.zip` dengan nama aset tetap
  dan mengunggahnya ke Releases, sehingga alamat `releases/latest/download`
  selalu menunjuk versi terbaru. Build .exe tidak lagi diperlukan.

## [1.1.0] - 2026-12-04
- Tab **Input Kredit**: duplikasi alur input stok opname untuk form Stok
  Opname metode kredit, dengan log progres terpisah
  (`log-hasil-kredit-<KODE>.csv`).
- Tombol **HENTIKAN** dan **LANJUTKAN** pada tab Input Konsi dan Input Kredit
  (berhenti di langkah aman; lanjut melewati baris yang sudah OK).
- Tombol **EKSPOR LOG ke XLSX** pada kedua tab, hasil di folder `log-xlsx/`
  (`log_x_xlsx.py`).
- Opsi **Proses ulang semua baris** pada kedua tab: abaikan status OK di log
  bila input sebelumnya belum tersimpan di aplikasi Java.
- Perbaikan `tulis_log() missing 1 required positional argument` saat baris
  perlu dicek.
- Nomor versi ditampilkan di title bar dan footer jendela.

## [1.0.0] - 2026-11-24
- Versi awal yang diberi nomor: automasi Jasper, Bulk Print thermal 80 mm,
  editor format nota, folder PDF per tanggal.
