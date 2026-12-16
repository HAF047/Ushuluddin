# Ushuluddin Quiz — versi GitHub Pages

Kuis dan flashcard sistem Leitner 6 kotak untuk mahasiswa Ushuluddin:
1. Dha'if Jiddan (ضعيف جدا), 2. Dha'if (ضعيف), 3. Maqbul (مقبول),
4. Jayyid (جيد), 5. Jayyid Jiddan (جيد جدا), 6. Mumtaz (ممتاز).

Fitur: soal pilihan ganda, flashcard bolak-balik, isian, target harian,
streak, speed run, latihan soal lemah, review per level, pencarian kartu,
dan pengelolaan kitab/dars/kartu dari dalam aplikasi (mode admin, PIN
bawaan `123456`, ganti lewat Pengaturan).

Database: **Kitab al-Khithabah, bab al-madkhal** — 3 dars, 42 kartu
(lihat `data/seed-al-khithabah-madkhal.json`), dan **Al-Mantiq,
qism at-tashdiqat** (seluruh muqarrar 47 halaman: al-muqaddimah,
al-qadhaya, at-tanaqudh, al-'aks al-mustawi, al-qiyas) — 8 dars, 96 kartu
(lihat `data/seed-al-mantiq-tashdiqat.json`).

Ditambah 10 kitab dari rangkuman Arab ujian fashl awwal tingkat 2
(17 Desember 2026), dua versi per mata kuliah:

- **📖 Baca** (Falsafah Ammah, Fiqh Muamalat, Mantiq, Khithabah, Ulum
  al-Quran): rangkuman utuh per bab untuk dibaca santai — tanpa soal,
  tanpa timer, tanpa Leitner, tidak masuk statistik/jatuh tempo.
  Total 39 bab, 221 bagian bacaan (bab soal-jawab hanya di versi Latihan) (`data/seed-baca-*.json`).
- **✍️ Latihan** (lima mata kuliah yang sama): kartu Leitner seperti
  biasa, pertanyaan bahasa Arab, hanya dari isi rangkuman/kisi.
  Total 46 dars, 623 kartu (`data/seed-latihan-*.json`).

## Cara menjalankan

Situs statis murni, tanpa build:

- GitHub Pages: push repo ini, lalu Settings → Pages → deploy dari branch
  utama, folder root. File `.nojekyll` sudah disertakan.
- Lokal: `python3 -m http.server 8000` lalu buka `http://localhost:8000`.
  (Membuka `index.html` langsung sebagai file juga bisa, tetapi service
  worker PWA hanya bekerja lewat http/https.)

Tampilan memakai CDN (Tailwind, Font Awesome, Google Fonts), jadi muatan
pertama butuh internet.

## Cara progres dan data bekerja (penting)

Versi ini **tanpa server**: backend Apps Script template asli diganti
backend JavaScript lokal di dalam `index.html` yang mengimplementasikan
aksi-aksi yang sama (`getInitialData`, `getQuizQueue`, `recordAttempt`,
CRUD dars/kartu, speed run, pencarian, dan lain-lain).

- Soal seed tertanam di `index.html`; salinannya ada di `data/`.
- Semua perubahan pengguna — progres Leitner, kartu/dars tambahan,
  pengaturan, skor speed run — tersimpan di **localStorage perangkat**
  (kunci `ushuluddin_quiz_local_db_v1` dan `sadiyah_user_progress_v1`).
  Progres tidak berpindah antarperangkat dan hilang bila data situs
  dibersihkan. Satu link bisa dipakai banyak orang tanpa progres tercampur.
- Menghapus dars/kartu seed dicatat sebagai tombstone, jadi seed tidak
  tumbuh lagi pada muatan berikutnya.

## Menambah kitab / dars baru

Dua jalan:

1. **Lewat aplikasi**: masuk mode admin (PIN), lalu tambah kitab, dars, dan
   kartu, atau impor massal (Excel/JSON) dari menu yang tersedia. Data
   tersimpan di perangkat itu saja.
2. **Lewat seed (untuk semua pengguna)**: buat file seed baru di `data/`
   dengan format yang sama seperti `data/seed-al-khithabah-madkhal.json`:

   ```json
   {
     "kitabName": "Nama Kitab",
     "darsList": [
       {
         "bab": "Bab 1",
         "judul": "Judul pertemuan",
         "timerSec": 20,
         "cards": [
           { "type": "pg", "question": "...", "options": ["A", "B", "C", "D"],
             "answer": "0", "explanation": "..." },
           { "type": "flashcard", "question": "Istilah", "answer": "Definisi",
             "explanation": "" },
           { "type": "isian", "question": "Lengkapi: ...",
             "answer": "Jawaban", "explanation": "" }
         ]
       }
     ]
   }
   ```

   `answer` untuk `pg` adalah indeks pilihan benar sebagai string.
   Lalu tambahkan entri baru ke array `LOCAL_SEEDS` di `index.html`
   (cari `LOCAL_BACKEND_START`) dengan `id` unik, `version: 1`, dan
   `data` berisi isi file seed tersebut. Saat pengguna membuka versi
   baru, dars/kartu seed yang belum ada ditambahkan **tanpa menghapus
   progres lama**. Menaikkan `version` seed yang sudah ada akan
   memperbarui isi kartu seed (soal/jawaban/syarah) sambil mempertahankan
   level Leitner pengguna; suntingan manual pengguna pada kartu seed
   tersebut akan tertimpa pada pembaruan versi itu.

## AI Syarah

Chat AI Syarah (Gemini) **tidak aktif** di versi GitHub ini karena tidak
ada server untuk menyembunyikan API key. Syarah tertulis tiap kartu tetap
tampil. Tombol chat akan menampilkan pesan penjelasan tersebut.

## Opsi Apps Script (template asli)

Folder `apps-script/` berisi template asli apa adanya
(`Kode.js`, `Index.html`, `appsscript.json`) untuk yang ingin deploy
sendiri sebagai Google Apps Script + Google Sheets:

1. Buat Google Spreadsheet baru, catat ID-nya.
2. Buat proyek Apps Script standalone, salin tiga file tersebut.
3. Di `Kode.js` ganti `GANTI_DENGAN_ID_SPREADSHEET_KAMU` dengan ID itu.
4. Deploy sebagai Web App (Execute as: Me, Who has access: Anyone),
   setujui otorisasi sekali, catat URL `/exec`.
5. Di `Index.html` ganti `GANTI_DENGAN_URL_EXEC_DEPLOYMENT_KAMU`
   (konstanta `SCRIPT_URL`) dengan URL exec, deploy ulang sebagai versi
   baru pada deployment yang sama.
6. Isi soal lewat aplikasi atau POST JSON
   `{"action":"batchCreateDarsWithCards","payload":{"kitabName":"...","darsList":[...]}}`
   ke URL exec, formatnya seperti file seed di `data/`.

Jangan bagikan ID spreadsheet atau URL exec milikmu ke publik.
