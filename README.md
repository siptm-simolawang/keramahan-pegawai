# Penilaian Keramahan - Puskesmas Simolawang

Aplikasi web berbasis satu file (`index.html`) untuk penilaian keramahan petugas oleh Pasien, Sesama Pegawai, dan Kepala Puskesmas, dilengkapi rekap bulanan, export `.xlsx` (2 sheet via SheetJS), serta sinkronisasi ke Google Sheets via Apps Script.

## Struktur Berkas
- `index.html` — Aplikasi utama (hasil rename dari `index-v2.html`).
- `Code.gs` — Arsip backend Google Apps Script (`Votes` & `Employees`).

## Catatan Keamanan
- Ganti password default (`admin`, `kapus`, dan pegawai) setelah login pertama.
- Verifikasi `GAS_ENDPOINT` mengarah ke deployment Web App `/exec` yang aktif.
