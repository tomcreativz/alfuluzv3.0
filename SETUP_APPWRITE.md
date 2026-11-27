# Panduan Setup Appwrite (Alfuluz Pro)

Hasil akhirnya: satu rumah tangga, dua akun, dua peran. **Pengelola** bisa mengubah data, **Pemantau** hanya melihat.
Nama menu Console bisa sedikit berbeda antar versi ("Collections/Attributes" vs "Tables/Columns").

## 1. Buat proyek
1. Daftar di https://cloud.appwrite.io (atau pakai Appwrite self-hosted).
2. **Create project**, nama `alfuluz`, pilih region terdekat.
3. Catat **Endpoint** (contoh `https://sgp.cloud.appwrite.io/v1`) dan **Project ID**.

## 2. Daftarkan situs (wajib, kalau tidak login gagal karena CORS)
Overview → **Add platform → Web**:
- Hostname `NAMAUSER.github.io` (domain GitHub Pages Anda, tanpa `https://` dan tanpa path)
- Tambah satu lagi: `localhost` untuk uji lokal.

## 3. Autentikasi
Auth → **Settings**: aktifkan **Email/Password**, matikan metode lain, dan set **Limit users = 2**
(agar orang luar tidak bisa mendaftar). Auth → **Users → Create user**: buat akun Anda dan pasangan.

## 4. Team "Rumah Tangga"
Auth → **Teams → Create team**, nama `Rumah Tangga`. Catat **Team ID**. Tambahkan kedua user:

| Orang | Roles (ketik persis) |
|---|---|
| Pengelola | `owner`, `pengelola` |
| Pemantau | `pemantau` |

Setelah itu peran bisa ditukar dari dalam aplikasi (tombol 👥), selama selalu ada minimal satu Pengelola.

## 5. Database dan koleksi (otomatis)
Buat **API key**: Overview → API keys → Create, scope: `databases.read`, `databases.write`,
`collections.read`, `collections.write`, `attributes.read`, `attributes.write`, `indexes.read`, `indexes.write`.
Jalankan skrip dari komputer Anda (butuh Node.js 18+). **Key ini jangan pernah masuk GitHub.**

```bash
cd scripts && npm install
APPWRITE_ENDPOINT=https://sgp.cloud.appwrite.io/v1 \
APPWRITE_PROJECT_ID=xxxx APPWRITE_API_KEY=xxxx APPWRITE_TEAM_ID=xxxx \
node setup-appwrite.mjs
```
Skrip membuat database `alfuluz` dan 16 koleksi (14 tabel data + `props` + `user_props`), masing-masing dengan
atribut `pos` (integer), `data` (string 100000), `createdBy` (string 36) dan indeks `idx_pos`.
Aman dijalankan ulang (koleksi yang sudah ada dilewati). Setelah selesai, hapus API key bila tidak dipakai lagi.

Izin yang dipasang: semua anggota Team boleh **membaca**; hanya peran `pengelola` yang boleh membuat/ubah/hapus.
`user_props` (bahasa, tema, nama, kunci AI, riwayat chat) hanya terbaca pemiliknya.

<details><summary>Cara manual (bila skrip tidak dipakai)</summary>

Di Databases buat database ID `alfuluz`. Untuk tiap ID berikut buat koleksi dengan ID yang sama persis:
`transactions, accounts, categories, goals, bills, investments, debts, recurring_incomes, assets, watchlist, budgets,
household_settings, health_history, networth_history, props, user_props`. Tiap koleksi: atribut `pos` (integer, tidak wajib),
`data` (string, size 100000, tidak wajib), `createdBy` (string, size 36, tidak wajib), dan index `idx_pos` (key, atribut `pos`, ASC).
Permissions untuk 15 koleksi pertama (Document security **mati**): Read `team:TEAMID`; Create/Update/Delete `team:TEAMID/pengelola`.
Untuk `user_props`: Document security **nyala**, Create = `users`.
</details>

## 6. Isi `config.js`
```js
window.ALF_CONFIG = { endpoint: 'https://…/v1', projectId: '…', databaseId: 'alfuluz', teamId: '…' };
```
Commit perubahan ini; GitHub Actions otomatis men-deploy ulang.
