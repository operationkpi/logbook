# Servis.in: Maintenance (web)

Web untuk tab **Logbook Perbaikan Mesin** di sheet **MTN - LAPORAN HARIAN 2026**. Cara kerjanya sama seperti
Timeline Produksi dan Observasi Produksi: halaman `index.html` ada di GitHub Pages, sedangkan
`apps-script/Code.gs` membaca dan menulis sheet.

Alamat web: **https://operationkpi.github.io/logbook/**

Menu: Catat (default), Laporan harian (tab BNA dan LSM - Form Laporan Harian: kegiatan per tanggal,
rekap jenis perawatan dan jam, tambah kegiatan, perbarui status), Riwayat (cari, filter status/cabang, perbarui status), Mesin (kartu per mesin dari Data Master),
Ringkasan (perbaikan, service, biaya per bulan, mesin paling sering ditangani, daftar belum selesai).

Web hanya menulis kolom input di tab Logbook (B, C, F sampai O) pada baris kosong berikutnya mulai baris 15.
Kolom rumus (A No, D Cabang, E Posisi), kolom bantu R:T dan tab Data Master tidak pernah diubah.
Setiap baris dari web diberi catatan (note) di kolom C berisi email dan waktu input.
Laporan harian: web menulis B (tanggal, hanya di baris pertama tiap hari, sama seperti kebiasaan di sheet),
D sampai N, P dan Q pada baris berikutnya. A (No) dan R (Paraf) tidak diisi. Kalau kolom C (Hari) atau O (Durasi)
di baris itu belum berisi rumus, web memasang rumus yang sama seperti baris di atasnya.
Tombol Hapus hanya untuk catatan yang baru disimpan oleh orang yang sama, maksimal 1 jam.

## 1. Tab Users (di sheet MTN - LAPORAN HARIAN 2026)
Tab `Users` sudah dibuat dengan judul `Email` di A1. Isi satu email Google per baris mulai A2 untuk orang yang boleh
memakai web. Pemilik Apps Script selalu boleh masuk walau tidak ada di daftar.

## 2. Pasang Apps Script (satu kali)
1. Buka https://script.google.com dengan akun pemilik sheet MTN, klik **New project**, beri nama `Logbook Mesin KPI`.
   (Project terpisah, jadi tidak mengganggu script lain yang mungkin sudah ada di sheet.)
2. Hapus isi `Code.gs`, tempel isi file `apps-script/Code.gs` dari folder ini, lalu simpan.
3. **Project Settings (ikon gerigi) > Script properties > Add script property**:
   `OAUTH_CLIENT_ID` = `504185838603-hnatj6j8iaqldfai0uv8p1l3jgrs5v6l.apps.googleusercontent.com`
4. Pilih fungsi `testSetup`, klik **Run**, izinkan semua akses. Hasilnya muncul di Execution log; semua baris harus OK.
5. **Deploy > New deployment > Select type: Web app**. Execute as: **Me**, Who has access: **Anyone**. Klik **Deploy**.
6. Salin **Web app URL** (berakhiran `/exec`).

Alamat `https://operationkpi.github.io` sudah diizinkan di Client ID (dipakai juga oleh Timeline Produksi dan
Observasi Produksi), jadi tidak perlu diubah.

## 3. Isi API_URL
Di `index.html`, cari `API_URL` di bagian atas script, lalu tempel Web app URL tadi
(atau kirim URL-nya ke Claude). GitHub Pages memperbarui halaman dalam 1-2 menit.

## Perubahan nanti
- Server: tempel `Code.gs` baru, lalu **Deploy > Manage deployments > Edit (pensil) > Version: New version > Deploy**. URL tetap sama.
- Halaman: ganti `index.html`, pertahankan nilai `API_URL`.
- Mesin baru cukup ditambahkan di tab Data Master; daftar di web ikut bertambah.

## Keamanan
- URL Apps Script terlihat di kode halaman, tapi server hanya menjawab permintaan yang membawa login Google
  yang masih berlaku. Sejak 23-12-2026 semua akun Google terverifikasi boleh masuk (tab Users tidak dipakai lagi),
  jadi siapa pun yang punya link dan akun Google bisa melihat dan menambah catatan.
- Script berjalan sebagai pemilik, jadi teknisi tidak perlu akses edit ke sheet.
