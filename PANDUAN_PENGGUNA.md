# Panduan Singkat untuk Pengguna

Hanya ada **satu berkas** yang perlu Anda klik: `launch.bat`.
Berkas ini dipakai untuk memasang pertama kali, memperbarui, sekaligus
menjalankan aplikasi Automasi Nota.

---

## 1. Pasang Python (sekali saja)

Aplikasi ini butuh Python 3 di komputer. Bila komputer belum pernah dipakai
untuk Automasi Nota, lakukan sekali:

1. Buka https://www.python.org/downloads/windows/
2. Klik **Download Python 3.x.x** (versi terbaru).
3. Buka berkas yang terunduh, lalu **sebelum klik Install**, centang
   **"Add python.exe to PATH"** di bagian bawah jendela pemasang.
   *(Penting — kalau tidak dicentang, aplikasi tidak bisa dijalankan.)*
4. Klik **Install Now** dan tunggu sampai selesai.

Bila lupa mencentang, jalankan pemasangnya lagi, pilih **Modify**, dan pastikan
opsi "Add Python to environment variables" ikut terpasang.

---

## 2. Unduh berkasnya dan siapkan satu folder

1. Unduh `launch.bat` dari tautan berikut:

   **https://github.com/semogaberdampak/otomasi/releases/latest/download/launch.bat**

   Tautan itu langsung mengunduh berkasnya. Bila browser malah menampilkan
   isinya sebagai tulisan, klik kanan tautannya lalu pilih **Save link as...**
   dan simpan dengan nama `launch.bat`.
   (Bila berkasnya dikirim lewat WhatsApp atau USB, tidak perlu mengunduh lagi.)
2. Buat folder khusus, misalnya `D:\AutomasiNota`, lalu simpan `launch.bat`
   di dalam folder itu.
3. Selalu pakai folder yang sama. Jangan pindah-pindah folder, karena
   pengaturan dan catatan progres tersimpan di folder tersebut.

---

## 3. Klik dua kali berkasnya

Jendela hitam akan terbuka dan menampilkan prosesnya:

| Tulisan yang muncul | Artinya |
|---|---|
| `Mengunduh versi terbaru dari GitHub` | sedang mengambil program terbaru |
| `Berkas program sudah diperbarui` | program siap |
| `Menyiapkan pustaka Python` | memasang kebutuhan tambahan (hanya sekali per versi, butuh internet, bisa beberapa menit) |
| `Pustaka siap` | kebutuhan sudah lengkap |
| `Menjalankan Automasi Nota` | jendela aplikasi akan terbuka |

Tunggu sampai jendela aplikasi Automasi Nota muncul, lalu tutup jendela hitamnya.

**Pemakaian berikutnya:** klik dua kali berkas yang sama. Bila tidak ada versi
baru, prosesnya hanya beberapa detik karena program sudah tersimpan.

---

## 4. Hal yang sering terjadi

**Muncul peringatan "Windows protected your PC" atau "file dari internet".**
Ini peringatan biasa untuk berkas yang diunduh. Klik **More info** →
**Run anyway** (atau **Yes**).

**Tidak ada internet.** Aplikasi tetap bisa dipakai dengan versi yang sudah
terpasang. Jendela hitam akan menulis "Melanjutkan dengan versi yang sudah ada".

**Muncul tulisan `Python belum terpasang`.** Ulangi langkah 1, pastikan
"Add python.exe to PATH" dicentang, lalu klik berkasnya lagi.

**Muncul tulisan `Gagal mengunduh`.** Periksa koneksi internet. Bila sedang
tidak ada internet dan aplikasi sudah pernah dipasang, abaikan saja — aplikasi
tetap dijalankan.

**Jendela aplikasi tidak muncul.** Buka berkas `automasi.log` di folder yang
sama; pesan terakhir di bagian bawah biasanya menjelaskan penyebabnya. Bila
perlu, kirimkan berkas itu.

**Jendela hitam tertutup sendiri saat masih memasang pustaka.** Klik ulang
berkasnya; pemasangan akan dilanjutkan, tidak perlu mengulang dari awal.

---

## 5. Berkas yang jangan dihapus

Berkas berikut menyimpan pekerjaan Anda dan tidak akan tertimpa saat pembaruan:

- `pengaturan.json` — pengaturan aplikasi
- `progres_automasi.json` — catatan sampai mana proses berjalan
- `automasi.log` — catatan kejadian, berguna saat ada masalah
- `log-hasil-*.csv` — catatan hasil input stok opname (konsi dan kredit)
- folder `debug\` dan `log-xlsx\` — tangkapan layar dan hasil ekspor log

Selain itu, berkas program (`app_automasi.py`, `isi_stok_opname.py`, dan
lain-lain) akan diganti otomatis setiap ada versi baru.
