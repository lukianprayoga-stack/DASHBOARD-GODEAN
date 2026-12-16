# Dashboard Sales Monitoring RA

Website dashboard penjualan yang membaca data **Item DSR Report** dari Google Sheet.

```
GitHub Pages (index.html)  ──fetch JSON──▶  Apps Script Web App (Code.gs)  ──▶  Google Sheet
```

| File | Fungsi |
|---|---|
| `index.html` | Website dashboard (di-host gratis di GitHub Pages) |
| `config.js` | Isi `API_URL` dengan URL Web App Apps Script |
| `apps-script/Code.gs` | Backend: baca sheet, API JSON (`?action=data`), upload DSR (`doPost`) |
| `apps-script/Index.html` | Versi dashboard yang berjalan langsung di Apps Script (opsional) |

## 1. Pasang backend di Google Apps Script

1. Buka Google Sheet → **Extensions → Apps Script**.
2. Ganti isi `Code.gs` dengan `apps-script/Code.gs` dari repo ini. Buat file HTML bernama `Index` dan isi dengan `apps-script/Index.html`.
3. (Disarankan) Isi `ACCESS_KEY` di `CONFIG`, mis. `'godean2026'`. Tanpa kunci, siapa pun yang tahu URL Web App bisa membaca data penjualan.
4. **Deploy → New deployment → Web app**
   - Execute as: **Me**
   - Who has access: **Anyone** (wajib, agar website GitHub bisa mengambil data)
5. Salin URL yang berakhiran `/exec`.

> Setiap kali `Code.gs` diubah, buat versi baru: **Deploy → Manage deployments → Edit → Version: New version**. URL tetap sama.

## 2. Hubungkan website

Pilih salah satu:
- Isi `API_URL` di `config.js` dengan URL `/exec` lalu commit, **atau**
- Buka website, klik tombol **⚙**, tempel URL (dan kunci akses), lalu **Simpan & muat**. Pengaturan disimpan di browser masing-masing.

Kunci akses tidak pernah ditulis di repo; tiap pengguna mengisinya sendiri lewat tombol ⚙.

## 3. Aktifkan GitHub Pages

1. Di GitHub buka **Settings → Pages**.
2. Source: **Deploy from a branch**, pilih branch utama dan folder **/ (root)**, klik **Save**.
3. Tunggu 1–2 menit. Website tersedia di `https://lukianprayoga-stack.github.io/dashboard-godean/`.

> Catatan: GitHub Pages gratis hanya untuk repo **public** (repo private butuh GitHub Pro). Data penjualan tidak ada di repo, jadi repo public tetap aman selama `ACCESS_KEY` dipakai.

## Fitur

- KPI: Net/Gross Sales, Diskon, Transaksi, Qty, ATV, UPT, ASP, Achievement vs target (sheet `TARGET`).
- Grafik tren harian, per jam, per Category Lv.3 / Lv.4.
- Tabel Sales Person, Lokasi, Top SKU, Promo, detail transaksi.
- Filter periode, lokasi, kategori, sales, transaction type, bill status, cari SKU.
- **Upload DSR**: pilih file `.xlsx` Item DSR Report, data langsung masuk ke sheet (invoice yang sudah ada dilewati).
