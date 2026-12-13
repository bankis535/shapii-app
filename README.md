# SHAPII — Ekosistem Niaga & Jasa Digital

## Struktur Berkas
- `Code.gs` — Backend Google Apps Script (mengelola sheet `Users`, `Products`, `Orders`, `Kurir`, `Messages`, `Settings`, `SagaLedger`, `MiningSessions`, `MerchantSubscriptions`, `LockService`, SHA-256 password hash, dan pembacaan `PropertiesService`).
- `index.html` — Antarmuka aplikasi web (video iklan lanskap maks. 30 detik berlogo + audio toggle, 5 kategori `Makanan`, `Minuman`, `Warung`, `Digital`, `Layanan Jasa`, langganan merchant `1 Bulan`, `3 Bulan`, `6 Bulan`, `1 Tahun`, Koin Saga & Mining, keranjang & ongkir GPS, pelacakan pesanan, panel kurir, chat admin, dan profil).
- `build.js` — Skrip build untuk menyusun berkas ke `public/` dan menyuntikkan `BACKEND_API_URL`.
- `vercel.json` — Konfigurasi deployment dan routing Vercel.
- `manifest.json` & `sw.js` — Konfigurasi PWA dan cache service worker.
- `logo.png` — Aset logo utama aplikasi.

## Langkah Deploy
1. **Google Apps Script:**
   - Buka proyek Apps Script yang terhubung ke Google Spreadsheet Anda (atau atur `SPREADSHEET_ID` di **Project Settings > Script Properties**).
   - Tempelkan isi `Code.gs`, jalankan `setupDatabaseSheets()` satu kali untuk memastikan seluruh tab dan pengaturan siap, lalu **Deploy > New deployment > Web app** (`Execute as: Me`, `Who has access: Anyone`) dan salin URL `/exec`.
2. **Vercel:**
   - Tambahkan environment variable `BACKEND_API_URL` berisi URL `/exec` Web App Google Apps Script Anda.
   - Deploy proyek ke Vercel (`npm run build` akan menghasilkan folder `public/`).
