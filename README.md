# KopiKita POS

Frontend `index.html` (GitHub Pages) + backend `apps-script/Code.gs` (Google Sheets).

## Pasang
1. Di Google Sheets: Ekstensi > Apps Script, ganti isi `Code.gs`, jalankan `setupDatabase`.
2. Di sheet `Users`, ganti password `admin123` dan `kasir123` (yang bawaan ditolak).
3. Deploy > Web app. Execute as: **Me**, Who has access: **Anyone**. Kalau sudah pernah deploy: Manage deployments > Edit > New version.
4. Isi `const API_URL` di `index.html` dengan URL `/exec`.
5. GitHub: Settings > Pages > Deploy from a branch.
