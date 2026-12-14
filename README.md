# Validasi Kunjungan Industri – Kelas XI Angkatan 34

Web statis (GitHub Pages) + Google Sheets/Drive via Apps Script. Login siswa: NIS + password (awal = NIS).
Siswa mengunggah 1 laporan PDF, 1 foto kampus, 1 foto perusahaan, lalu mencetak lembar validasi
(foto kecil → QR link PDF → baris validasi guru pendamping).

## Pasang (±15 menit)

1. Buka spreadsheet **Database Kunjungan Industri XI Angkatan 34** (DOKUMEN / Custom Website; sudah berisi sheet Siswa, Guru, Pengumpulan, Riwayat) → Extensions → Apps Script → hapus isi, tempel `apps-script/Code.gs`.
2. Jalankan fungsi `setup` (beri izin). Tiga sheet terbuat: `Siswa`, `Guru`, `Pengumpulan`. Tidak ada folder baru di Drive: upload masuk ke `DOKUMEN / Custom Website` (ID di `DEFAULT_FOLDER_ID`), nama file berawalan `KI34_`.
3. Project Settings → Script properties → ubah `ADMIN_PASSWORD` (jangan biarkan `GANTI-INI`).
4. Isi sheet `Siswa` (NIS, Nama, Kelas; kolom A format teks) dan `Guru` (Kelas; nama guru bisa diisi lewat web panitia). Hapus data contoh.
5. Deploy → New deployment → Web app → Execute as **Me**, Access **Anyone** → salin URL `/exec`.
6. Isi `API_URL` di `config.js`, unggah `index.html` + `config.js` ke repo GitHub, aktifkan Pages.

Setiap mengubah `Code.gs`, buat **New version** pada deployment agar berlaku.

## Catatan

- Tanpa `API_URL` web berjalan **mode demo** (login 2400001/2400001, panitia `admin`).
- File upload di Drive dibagikan "siapa saja dengan link" (agar QR dan foto bisa dibuka). Jika akun Google Workspace sekolah memblokir berbagi eksternal, aktifkan dulu di Admin Console.
- Password awal = NIS sesuai permintaan; kurang aman. Opsi ke depan: fitur ganti password.
- Laporan yang sudah divalidasi dikunci dari unggah ulang. Panitia bisa membatalkan validasi.
- Kuota Apps Script harian cukup untuk ±700 siswa, tapi sarankan jadwal unggah bertahap per kelas.
