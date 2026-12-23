# Panduan Setup Supabase (Alfuluz Pro)

Hasil akhirnya: satu rumah tangga, dua akun, dua peran. **Pengelola** bisa mengubah data, **Pemantau** hanya melihat.
Nama menu di dashboard Supabase bisa sedikit berbeda antar versi.

## 1. Buat proyek
1. Daftar di https://supabase.com, lalu **New project** (nama `alfuluz`, pilih region terdekat, mis. Singapore).
2. Simpan **Database password** di tempat aman (tidak dipakai aplikasi, tapi dibutuhkan untuk akses langsung ke database).

## 2. Buat tabel dan izin (satu kali)
**SQL Editor → New query**, tempel seluruh isi `supabase/schema.sql`, klik **Run**.
Ini membuat tabel `app_rows` (semua data), `members` (peran), aturan Row Level Security, fungsi `ping()` untuk keep-alive,
dan pemicu yang otomatis mendaftarkan akun baru: **akun pertama menjadi Pengelola, berikutnya Pemantau**.
Aman dijalankan ulang.

## 3. Autentikasi
- **Authentication → Providers → Email**: aktifkan Email, matikan konfirmasi email bila tidak ingin repot.
- **Authentication → Sign In / Providers** (atau Settings): **matikan "Allow new users to sign up"** agar orang luar tidak bisa mendaftar.
- **Authentication → Users → Add user → Create new user**: buat akun Anda lebih dulu (otomatis jadi Pengelola), lalu akun pasangan (Pemantau).
  Centang **Auto Confirm User**. Peran bisa ditukar kemudian dari dalam aplikasi (Menu → Pengaturan → anggota).

## 4. Isi `config.js`
**Project Settings → API** (atau **API Keys**): salin **Project URL** dan **publishable key** (di proyek lama bernama **anon key**).
```js
window.ALF_CONFIG = { supabaseUrl: 'https://xxxx.supabase.co', supabaseAnonKey: 'sb_publishable_...' };
```
Kunci ini aman dipublikasikan karena data dijaga Row Level Security. **Jangan pernah** memakai `service_role` / `secret` key di sini.
Commit perubahan; situs otomatis di-deploy ulang. Tidak perlu mendaftarkan domain (tidak ada langkah CORS seperti di Appwrite).

## 5. Pindahkan data dari versi Appwrite
1. Di versi lama (Appwrite) buka **Pengaturan → Cadangan** dan unduh berkas JSON. Bila project Appwrite sudah dijeda, buka Console Appwrite untuk resume dulu.
2. Di versi baru, login sebagai Pengelola → **Pengaturan → Pulihkan dari cadangan** → pilih berkas tadi.

## 6. Keep-alive agar project Free tidak dijeda
Supabase Free menjeda project yang sepi aktivitas database selama 7 hari. Dua lapis pengaman:
1. **GitHub Actions** (`.github/workflows/keepalive.yml`) memanggil `ping()` tiap 3 hari. Di repo: **Settings → Secrets and variables → Actions → New repository secret**:
   `SUPABASE_URL` = Project URL, `SUPABASE_KEY` = publishable key. Jalankan sekali manual lewat tab **Actions → Keep-alive Supabase → Run workflow** untuk mengujinya.
   Catatan: GitHub mematikan workflow terjadwal di repo publik yang tidak ada aktivitasnya selama 60 hari. Bila itu terjadi, aktifkan lagi dari tab Actions.
2. Cadangan: layanan cron gratis (mis. cron-job.org) yang memanggil `POST https://PROJECT.supabase.co/rest/v1/rpc/ping` dengan header `apikey: <publishable key>` dan body `{}`.

Tetap unduh **cadangan JSON** berkala: paket Free tidak menyediakan backup otomatis.

## Menambah atau mengganti akun
Buat di **Authentication → Users**. Akun baru otomatis Pemantau; jadikan Pengelola dari dalam aplikasi oleh Pengelola yang ada.
Menghapus akun tidak menghapus data keuangan bersama.
