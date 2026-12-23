# Alfuluz Pro (web + Supabase)

Aplikasi keuangan rumah tangga, hasil konversi dari versi Google Apps Script/Google Sheets.
Situs statis (GitHub Pages atau Netlify) + database Supabase. Dua login, dua peran: **Pengelola** (ubah data) dan **Pemantau** (hanya lihat).

## Struktur
| Berkas | Fungsi |
|---|---|
| `index.html` | Seluruh antarmuka asli (HTML, CSS, JS) |
| `config.js` | URL proyek dan kunci publishable Supabase (aman publik) |
| `assets/js/backend.js` | Seluruh logika backend asli (saldo, tagihan, laporan, skor, AI…) yang berjalan di browser di atas tiruan Google Sheets |
| `assets/js/store.js` | Login Supabase, salinan data di memori, antrean simpan, manajemen anggota/peran |
| `assets/js/run.js` | Pengganti `google.script.run` + gerbang peran |
| `supabase/schema.sql` | Tabel, Row Level Security, peran, fungsi keep-alive (dijalankan sekali di SQL Editor) |
| `.github/workflows/pages.yml` | Deploy otomatis ke GitHub Pages |
| `.github/workflows/keepalive.yml` | Memanggil `ping()` tiap 3 hari agar project Free tidak dijeda |

## Cara pakai
1. Ikuti **SETUP_SUPABASE.md** (proyek, skema SQL, akun, `config.js`, keep-alive).
2. Upload semua berkas ke repositori GitHub (branch `main`). Settings → Pages → **Source: GitHub Actions** (atau hubungkan repo ke Netlify).
3. Buka situsnya, login sebagai Pengelola.
4. Data dari versi Appwrite: unduh Cadangan (JSON) di versi lama, lalu Pengaturan → Pulihkan dari cadangan di versi ini.

## Cara kerja singkat
Saat login, semua data rumah tangga dimuat dari Supabase ke memori browser; seluruh perhitungan berjalan lokal (cepat).
Setiap perubahan langsung tampil lalu disimpan ke Supabase di latar belakang (indikator "Menyimpan… / Tersimpan ✓" di kiri bawah).
Baris baru dan penghapusan massal dikirim berkelompok. Perubahan dari perangkat lain tampil saat Anda kembali ke tab (jika >1 menit) atau menekan tombol refresh.

## Batasan yang perlu Anda ketahui
- **Supabase Free menjeda project** yang sepi aktivitas database selama 7 hari. Keep-alive di atas mencegahnya, tetapi workflow terjadwal GitHub bisa mati bila repo tidak ada aktivitas 60 hari. Unduh cadangan JSON berkala.
- **Harga pasar (saham/kripto)** diambil dari CoinGecko dan Yahoo Finance lewat `marketProxy` di `config.js` (dengan cadangan layanan perantara publik); bergantung pada layanan itu.
- **Auto-bayar tagihan hanya berjalan saat Pengelola membuka aplikasi** (tidak ada penjadwal server). Pemantau tidak memicunya.
- **Tombol tulis untuk Pemantau disembunyikan**, dan database menolak penulisan dari akun Pemantau (Row Level Security), jadi aman walau tombol dipaksa muncul.
- **Dua Pengelola mengedit baris yang sama bersamaan**: perubahan terakhir menang (tidak ada penguncian antar perangkat).
- **Fitur AI** memanggil OpenRouter langsung dari browser dengan kunci pribadi tiap akun (disimpan di baris `user_props` yang hanya terbaca pemiliknya); layar bisa terasa membeku beberapa detik selama jawaban AI.
- **Migrasi dari URL Google Sheets** tidak tersedia; gunakan berkas cadangan JSON.
- **Foto/logo** tetap disimpan di dalam baris (batas ±99 ribu karakter per baris), belum di Storage.
- Data yang sangat besar (puluhan ribu transaksi) membuat pemuatan awal lebih lama karena dibaca 500 baris per permintaan.

## Keamanan
Repositori ini publik tetapi tidak berisi rahasia: `config.js` hanya memuat URL dan kunci publishable. Akses data dijaga oleh Row Level Security di database.
Jangan pernah meng-commit kunci `service_role`/`secret` Supabase atau kunci OpenRouter.
