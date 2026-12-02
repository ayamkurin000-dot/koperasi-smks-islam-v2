# koperasi-smks-islam-1-blitar
Koperasi Guru dan Karyawan STMI Blitar


## Akun admin + dropdown nama

Login sekarang memakai dropdown "No. Anggota – Nama"; anggota tinggal memilih nama lalu mengisi PIN.
Pilihan terakhir "🔑 Pengurus (Admin)" membuka mode admin: setelah memasukkan kata sandi admin, pengurus bisa memilih anggota mana pun dari dropdown.

Aktivasi (sekali, atau ulangi setiap data diperbarui):

1. Buat `pin.csv` (jangan di-upload ke GitHub): satu baris per anggota, `no_anggota,PIN`
2. `pip install cryptography`
3. `python3 tambah_admin.py pin.csv` (akan diminta kata sandi admin, minimal 10 karakter)
4. Upload `index.html` hasilnya ke GitHub.

## Ganti PIN anggota (4 karakter)

PIN adalah kunci enkripsi data tiap anggota, jadi mengganti PIN berarti mengenkripsi ulang `data.js`.

1. Buat `pin_baru.csv` (jangan di-upload ke GitHub): `no_anggota,PIN_BARU`, PIN tepat 4 karakter (huruf/angka).
2. Lewat GitHub: simpan isinya di Secrets dengan nama `PIN_CSV_BARU` (kata sandi admin memakai secret `ADMIN_PASS` yang sudah ada), lalu jalankan workflow **Ganti PIN anggota**.
   Atau di komputer: `pip install cryptography` lalu `python3 ganti_pin.py pin_baru.csv`.
3. Setelah itu, perbarui secret `PIN_CSV` ke PIN baru supaya workflow "Tambah akun admin" tetap bisa dipakai.
4. Upload `index.html` versi terbaru (kolom PIN dibatasi 4 karakter) SETELAH data.js selesai diganti.

## Laporan: Neraca Lajur dan Rugi-Laba (tab "Laporan", khusus admin)

Tampilan laporan di web dibuat dari file Excel (sheet `N Lajur` dan `Rugi-Laba`). Angka tidak dihitung ulang di web; yang tampil adalah angka yang tersimpan di Excel.

1. Buka file Excel, tunggu selesai menghitung, lalu **simpan** (Ctrl+S).
2. Di komputer: `pip install openpyxl cryptography pillow`, lalu `python3 buat_laporan.py 2026.xlsm` (di folder yang berisi `data.js`). Masukkan kata sandi admin.
3. Upload `laporan.js` yang dihasilkan ke GitHub (bersama `index.html` bila ada perubahan). **Jangan upload file Excelnya.**
4. Buka aplikasi sebagai admin, tab **Laporan**, pilih laporan, lalu **Cetak / PDF**. Pilih "Simpan sebagai PDF" di jendela cetak.

`laporan.js` terenkripsi dengan kata sandi admin yang sama dengan `data.js`. Jika kata sandi admin diganti lewat "Tambah akun admin", buat ulang `laporan.js`.

