# Alfuluz Pro (web + Appwrite)

Aplikasi keuangan rumah tangga, hasil konversi dari versi Google Apps Script/Google Sheets.
Situs statis (GitHub Pages) + database Appwrite. Dua login, dua peran: **Pengelola** (ubah data) dan **Pemantau** (hanya lihat).

## Struktur
| Berkas | Fungsi |
|---|---|
| `index.html` | Seluruh antarmuka asli (HTML, CSS, JS) tanpa perubahan tampilan |
| `config.js` | Endpoint, Project ID, Team ID Appwrite (aman publik) |
| `assets/js/backend.js` | Seluruh logika backend asli (saldo, tagihan, laporan, skor, AI…) yang kini berjalan di browser di atas tiruan Google Sheets |
| `assets/js/store.js` | Login Appwrite, salinan data di memori, antrean simpan, manajemen anggota/peran |
| `assets/js/run.js` | Pengganti `google.script.run` + gerbang peran |
| `scripts/setup-appwrite.mjs` | Membuat database & koleksi (dijalankan sekali di komputer Anda) |
| `.github/workflows/pages.yml` | Deploy otomatis ke GitHub Pages |

## Cara pakai
1. Ikuti **SETUP_APPWRITE.md** (proyek, platform Web, Team, koleksi) lalu isi `config.js`.
2. Upload semua berkas ke repositori GitHub (branch `main`). Settings → Pages → **Source: GitHub Actions**.
3. Buka `https://NAMAUSER.github.io/NAMAREPO/`, login sebagai Pengelola.
4. Data lama: di versi lama pakai Ekspor/Cadangan (JSON), lalu di versi ini Pengaturan → Pulihkan dari cadangan.

## Cara kerja singkat
Saat login, semua data rumah tangga dimuat dari Appwrite ke memori browser; seluruh perhitungan berjalan lokal (cepat).
Setiap perubahan langsung tampil lalu disimpan ke Appwrite di latar belakang (indikator "Menyimpan… / Tersimpan ✓" di kiri bawah).
Perubahan dari perangkat lain tampil saat Anda kembali ke tab (jika >1 menit) atau menekan tombol refresh.

## Batasan yang perlu Anda ketahui
- **Harga pasar (saham/kripto/emas) kosong.** Versi lama memakai `GOOGLEFINANCE` milik Google Sheets yang tidak ada di luar Sheets. Daftar pantau tetap ada, tetapi harga belum terisi sampai sumber harga lain dipasang.
- **Auto-bayar tagihan hanya berjalan saat Pengelola membuka aplikasi** (tidak ada penjadwal server). Pemantau tidak memicunya.
- **Tombol tulis untuk Pemantau tidak disembunyikan**; bila ditekan, server menolak dan muncul pesan "hanya dapat melihat". Izin Appwrite yang mengunci, bukan tampilan.
- **Dua Pengelola mengedit baris yang sama bersamaan**: perubahan terakhir menang (tidak ada penguncian antar perangkat).
- **Fitur AI** memanggil OpenRouter langsung dari browser dengan kunci pribadi tiap akun; layar bisa terasa membeku beberapa detik selama jawaban AI.
- **Migrasi dari URL Google Sheets** tidak tersedia; gunakan berkas cadangan JSON.
- **Foto/logo** tetap disimpan di dalam baris (batas ±49 ribu karakter seperti versi lama), belum di Storage.
- Data yang sangat besar (puluhan ribu transaksi) membuat pemuatan awal lebih lama karena dibaca 100 dokumen per permintaan.

## Keamanan
Repositori ini publik tetapi tidak berisi rahasia: `config.js` hanya memuat ID. Akses data dijaga oleh izin Team Appwrite.
Jangan pernah meng-commit API key Appwrite atau kunci OpenRouter.
