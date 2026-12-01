# Laporan Nilai Tryout Siswa

Dashboard statis (HTML) hasil generate dari file Excel nilai. Halaman awal (`index.html`) menampilkan pilihan kategori: **TKA** atau **UTBK**.

## Struktur

```
data_nilai/
  TKA/    file .xlsx tryout TKA   -> tka.html
  UTBK/   file .xlsx tryout UTBK  -> utbk.html
categories.py       daftar kategori, mapel/subtes, dan kelompoknya
generate_report.py  generator
index.html          halaman pilihan kategori (hasil generate)
```

Kategori yang foldernya belum berisi file `.xlsx` tampil di halaman pilihan sebagai "Belum ada data".

## Cara menjalankan

```bash
pip install pandas numpy openpyxl
python3 generate_report.py            # baca data_nilai/, tulis ke folder ini
python3 generate_report.py <data_root> <output_dir>   # opsional
```

## Format file

Nama file menentukan metadata: mengandung `BIASA` atau `IRT` (jenis nilai) dan angka tryout ke-berapa, contoh `BIASA WAJIB 3.xlsx`.
Kolom wajib: `NIS`, `NAMA`; kolom lain yang namanya terdaftar di `categories.py` dibaca sebagai nilai mapel. Kolom tak dikenal dilaporkan sebagai peringatan saat generate.

## Menambah / menyesuaikan kategori

Edit `CATEGORIES` di `categories.py`. Daftar subtes UTBK di sana masih **sementara**; sesuaikan nama kolom dan kelompoknya dengan file Excel UTBK yang sebenarnya.
