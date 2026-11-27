# LMS CBT Akuntansi UNY

    Browser  ->  Netlify (folder public/)  ->  Apps Script (API)  ->  Google Spreadsheet

GitHub menyimpan kode, Netlify menayangkan tampilan. Database tetap di spreadsheet.

## Langkah 0 - Amankan spreadsheet (wajib, lakukan pertama)
1. Buka spreadsheet > Bagikan > Akses umum > **Dibatasi**.
2. Di sheet `Users`, ganti password `admin123`.
3. Buat salinan cadangan: File > Buat salinan.

## Langkah 1 - Pasang API di Apps Script
1. Buka project Apps Script Anda. Simpan salinan `Code.gs` lama.
2. Ganti seluruh isi `Code.gs` dengan `apps-script/Code.gs`. File HTML lama tidak dipakai lagi.
3. Jika project TIDAK dibuat dari menu Ekstensi > Apps Script di spreadsheet, isi `SPREADSHEET_ID`
   (bagian di antara `/d/` dan `/edit` pada link spreadsheet).
4. Pilih fungsi `setupAwal` > Jalankan > setujui izin.
5. Deploy > **Deployment baru** > Aplikasi web.
   - Jalankan sebagai: **Saya**
   - Yang memiliki akses: **Siapa saja** (bukan "Siapa saja yang memiliki Akun Google")
6. Salin URL yang berakhiran `/exec`. Buka di browser: harus muncul `"API LMS CBT aktif"`.

## Langkah 2 - Isi alamat API
Buka `public/config.js`, ganti `PASTE_URL_WEB_APP_DI_SINI` dengan URL tadi.

## Langkah 3 - Unggah ke GitHub
1. github.com > **New repository** > nama `lms-cbt-uny` > **Private** > Create.
2. Klik **uploading an existing file**.
3. Ekstrak ZIP, lalu seret **isi** folder (`public`, `apps-script`, `netlify.toml`, `README.md`) > Commit changes.
   `netlify.toml` harus berada di halaman utama repository.

## Langkah 4 - Hubungkan Netlify
1. app.netlify.com > **Add new project** > **Import an existing project** > GitHub.
2. Pilih repository `lms-cbt-uny`.
3. Build command: kosong. Publish directory: `public`. Klik **Deploy**.

## Langkah 5 - Uji
- Login admin: dashboard, daftar pengguna, materi, bank soal, upload gambar.
- Login peserta: kerjakan ujian dengan token, cek nilai di Riwayat.
- Setelah semua berjalan: Deploy > Kelola deployment > **arsipkan deployment lama**.
  Deployment lama masih memakai kode tanpa pengaman.

## Memperbarui
- Tampilan: ubah file di GitHub, Netlify otomatis deploy ulang.
- `Code.gs`: tempel di Apps Script > Deploy > Kelola deployment > Edit > Versi: **Versi baru**
  (URL tetap sama). GitHub tidak otomatis memperbarui Apps Script.

## Yang berubah dari versi lama
- Setiap permintaan diperiksa sesi login dan perannya (berlaku 12 jam).
- Token ujian diperiksa dan nilai dihitung di server; kunci jawaban tidak dikirim ke peserta.
- Reset password mandiri dimatikan untuk akun admin dan akun buatan admin
  (jawaban keamanannya selalu "admin"). Ubah password mereka lewat sheet `Users`.
- Registrasi dan password baru minimal 6 karakter, juga diperiksa di server.
- 5 kali salah password/jawaban/token = tunggu 10 menit.
- Opsi jawaban berisi angka 0 tidak lagi tampil kosong.
- Jika pengiriman jawaban gagal, muncul tombol "Coba Kirim Lagi".

## Keterbatasan
- Password masih tersimpan apa adanya di sheet `Users`. Batasi siapa yang boleh membukanya.
- Waktu Mulai/Selesai ujian belum membatasi peserta (sama seperti versi lama). Tutup ujian dengan status "Selesai".
- Durasi dihitung di browser, dan peserta bisa mengulang ujian (sama seperti versi lama).
- Apps Script membatasi eksekusi bersamaan (sekitar 30). Uji dulu sebelum dipakai satu kelas besar.
- Sheet `Data_Ujian`, `Materi`, `Bank_Soal`, `Hasil_Ujian` tidak dipakai kode.
