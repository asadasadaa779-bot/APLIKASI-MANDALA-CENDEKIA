# Mandala Cendekia – Sistem Absensi & Jurnal OSIS

Repository ini berisi source code aplikasi Mandala Cendekia yang menggunakan **Google Apps Script** sebagai backend dan HTML sebagai antarmuka.

## Struktur repository

- `Code.gs` — backend Google Apps Script (Spreadsheet, Drive, autentikasi, absensi, jurnal, dispensasi, dan fitur lainnya).
- `Index.html` — antarmuka aplikasi.

## Penting: cara menjalankan

Aplikasi ini **bukan aplikasi statis GitHub Pages**. Frontend memanggil backend melalui `google.script.run`, sehingga aplikasi harus dideploy sebagai Web App Google Apps Script.

### 1. Siapkan Google Apps Script

1. Buka [Google Apps Script](https://script.google.com/).
2. Buat project baru.
3. Salin seluruh isi `Code.gs` ke file script bernama `Code`.
4. Buat file HTML bernama **Index** (tanpa ekstensi `.html` pada editor Apps Script).
5. Salin seluruh isi `Index.html` ke file HTML tersebut.
6. Periksa ID Spreadsheet dan konfigurasi lain di `Code.gs`. Pastikan akun yang menjalankan aplikasi memiliki akses ke Spreadsheet dan folder Drive yang digunakan.

### 2. Deploy sebagai Web App

1. Klik **Deploy → New deployment**.
2. Pilih jenis **Web app**.
3. Atur **Execute as** sesuai kebutuhan pengelola aplikasi.
4. Atur siapa yang dapat mengakses aplikasi sesuai kebijakan sekolah dan keamanan data.
5. Klik **Deploy**, selesaikan otorisasi, lalu buka URL Web App.

### 3. Upload ke GitHub

1. Buat repository baru di GitHub.
2. Klik **Add file → Upload files**.
3. Unggah `Code.gs`, `Index.html`, dan `README.md` dari repository ini.
4. Klik **Commit changes**.

## Catatan keamanan

- Source code ini mempertahankan konfigurasi dan logika dari file sumber yang diberikan.
- Sebelum repository dibuat **Public**, tinjau `Code.gs` dan hapus/pindahkan ID Spreadsheet, ID folder Drive, token, atau informasi konfigurasi privat bila ada.
- Jangan menyimpan password asli, token, atau kredensial rahasia di repository publik.
- Batasi akses Web App dan Spreadsheet sesuai kebutuhan sekolah. Jangan menganggap URL Web App sebagai pengganti autentikasi.
- GitHub Pages tidak dapat menjalankan layanan server Google Apps Script dan tidak menyediakan `google.script.run`.

## Pembaruan aplikasi

Setelah mengubah source di GitHub, salin perubahan terkait ke project Google Apps Script dan buat deployment version baru melalui **Deploy → Manage deployments → Edit → New version**.
