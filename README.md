# Koperasi STM Islam Blitar — database Google Sheet

## Pasang (sekali)
1. Upload `database-koperasi.xlsx` ke Google Drive, buka, lalu **File > Simpan sebagai Google Spreadsheet**. Jangan dibagikan dan jangan di-upload ke GitHub.
2. Di tab **Anggota**, isi kolom `pin` (4 karakter). Di tab **Pengurus**, isi kolom `password` (minimal 10 karakter).
3. **Extensions > Apps Script**: tempel isi `Code.gs`, simpan, jalankan fungsi `siapkan`, lalu izinkan aksesnya. PIN/password otomatis diacak dan kolom aslinya dikosongkan.
4. **Deploy > New deployment > Web app**: Execute as **Me**, Who has access **Anyone**. Salin URL-nya.
5. Di `gs-db.js`, ganti `TEMPEL_URL_WEB_APP_DI_SINI` dengan URL itu.
6. Upload isi folder ini ke repo GitHub baru, lalu aktifkan GitHub Pages.

## Sehari-hari
- Masuk sebagai `bendahara@koperasi.id` untuk mencatat. Nama `admin` hanya bisa membaca.
- Ganti PIN/password atau anggota baru: isi di tab, lalu menu **Koperasi > Amankan PIN & password**.
- Tahun baru: tab `Transaksi_2027` dibuat otomatis, saldo awal diambil dari saldo akhir 2026. Data lama tidak dihapus.
- Kalau `Code.gs` diubah: **Deploy > Manage deployments > Edit > New version** (URL tetap).
