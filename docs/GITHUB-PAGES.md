# Persiapan hosting frontend di GitHub Pages

## Status saat ini

| Bagian | Status |
|---|---|
| Frontend statis (build dari file client yang sama dengan Apps Script) | **Siap**, diuji lokal dari origin berbeda: login, unggah, proses, kelola template, pilih template, unduh DOCX |
| API backend untuk frontend di luar Apps Script (`doPost`) | **Siap di kode** dan sudah ter-deploy |
| URL API production | Tersimpan di `web.config.json` (bukan rahasia) |
| Workflow deploy GitHub Pages | **Siap**: setiap perubahan frontend di `main` dibangun, dites, lalu diterbitkan ke branch `gh-pages` |
| GitHub Pages di repository | **Perlu diaktifkan pemilik** (langkah 2) |
| Akses deployment Web App | **Perlu keputusan pemilik**: sekarang "Only myself"; GitHub Pages butuh "Anyone" (langkah 1) |

Alamat GitHub Pages setelah aktif: **https://adminsystemgaspi.github.io/gaspi-notetaker/**

## Arsitektur setelah migrasi

```
Browser ──> GitHub Pages (HTML, CSS, JS statis, config.js berisi URL API)
   │
   └── fetch POST text/plain ──> Apps Script Web App /exec (doPost)
                                      ├─ Google Sheets   (database)
                                      ├─ Google Drive    (rekaman, transkrip, DOCX, template)
                                      ├─ Gemini API      (transkripsi + ringkasan, key di Script Properties)
                                      └─ Trigger waktu   (antrean berjalan walau browser ditutup)
```

GitHub Pages hanya menyajikan file statis. Ia tidak bisa menyimpan file, menjalankan proses, atau menyimpan secret. Semua itu tetap di Apps Script.

### Kenapa backend tetap Apps Script

Opsi yang dievaluasi untuk backend gratis yang bisa dipanggil dari GitHub Pages:

| Opsi | Catatan |
|---|---|
| **Apps Script Web App (dipilih)** | Gratis, data sudah di Sheets/Drive, trigger untuk antrean, tidak perlu memindahkan data. Batas: 6 menit per eksekusi, kuota harian |
| Cloudflare Workers + D1 + R2 | Free tier cukup, tetapi seluruh data dan file harus dipindah, dan pemrosesan audio panjang tetap butuh antrean terpisah |
| Supabase, Firebase, VPS | Dikecualikan sejak awal proyek |

## Audit ketergantungan pada Apps Script

| Bagian kode | Ketergantungan | Perubahan |
|---|---|---|
| `src/client/js/Core.html` (`send`) | `google.script.run` | Dipakai hanya bila tersedia. Di luar Apps Script memakai `fetch` ke `window.GASPI_CONFIG.apiUrl` |
| `src/client/js/Main.html` (logout) | `google.script.run` langsung | Diganti `App.apiFireAndForget` (lewat transport yang sama) |
| `src/client/Index.html` | Scriptlet `<?!= include_() ?>` | Untuk Apps Script tetap. Untuk GitHub Pages, `tools/build-web.js` menggabungkan file yang sama menjadi satu `index.html` |
| `src/server/Api.js` `doGet` | HtmlService | Hanya untuk mode Apps Script. Tidak dipakai GitHub Pages |
| `src/server/Api.js` `doPost` | ContentService | Menerima `{action, token, payload}` (API aplikasi) dan `{apiKey, ...}` (AI Worker opsional) |
| Semua `src/server/*Service.js` | SpreadsheetApp, DriveApp, CacheService, LockService, UrlFetchApp, ScriptApp | Tetap. Ini backend-nya |
| Link di dalam aplikasi | Hash routing (`#/meetings`) | Berjalan sama di iframe Apps Script dan di GitHub Pages |
| Unduhan | Blob URL dari base64 | Berjalan sama di kedua mode |

## Endpoint API

Satu endpoint: `POST https://script.google.com/macros/s/<DEPLOYMENT_ID>/exec`

- Header: `Content-Type: text/plain;charset=utf-8`. Jangan memakai `application/json`, karena memicu preflight CORS yang tidak dijawab Apps Script.
- Body: `{"action": "...", "token": "<token sesi atau null>", "payload": {...}}`
- Respons selalu HTTP 200: `{"ok": true, "data": ...}` atau `{"ok": false, "error": {"code", "message"}}`
- Apps Script membalas dengan redirect 302 ke `script.googleusercontent.com`. `fetch` mengikutinya otomatis.

| Aksi | Akses | Fungsi |
|---|---|---|
| `app.config` | publik | Cek kesiapan server |
| `auth.login` | publik | Masuk, mendapat token sesi |
| `auth.me`, `auth.logout`, `auth.changePassword` | sesi | Akun sendiri |
| `dashboard.get` | user | Statistik, meeting terbaru, status pemrosesan |
| `meetings.list`, `meetings.get` | user (pemilik) | Riwayat dan detail |
| `meetings.startUpload`, `meetings.uploadChunk`, `meetings.cancelUpload` | user | Unggah rekaman bertahap (potongan 4 MB, base64) |
| `meetings.result`, `meetings.saveResult` | user (pemilik) | Lihat dan edit hasil MoM |
| `meetings.retry` | user (pemilik) | Coba lagi pemrosesan yang gagal |
| `meetings.download` | user (pemilik) | Unduh DOCX (`kind: "mom"`) atau transkrip (`kind: "transcript"`) |
| `users.*`, `templates.*`, `logs.list`, `settings.*` | superadmin | Pengelolaan |

## Konfigurasi

| Nama | Tempat | Rahasia? | Isi |
|---|---|---|---|
| `apiUrl` di `web.config.json` | Repository | Tidak | URL `/exec` Web App production (bisa ditimpa variable Actions `GASPI_API_URL`) |
| `GEMINI_FALLBACK_MODEL` | Script Properties | Tidak | Model cadangan saat model utama 503 |
| `GEMINI_API_KEY` | Script Properties Apps Script | **Ya** | API key dari aistudio.google.com |
| `GEMINI_MODEL` | Script Properties | Tidak | Opsional, default `gemini-3.5-flash-lite` |
| `WORKER_API_KEY` | Script Properties | **Ya** | Hanya untuk AI Worker opsional |
| Lainnya (`SPREADSHEET_ID`, folder ID) | Script Properties | Tidak | Dibuat otomatis oleh `setup` |

Tidak ada secret di frontend maupun repository. `config.js` hanya berisi URL publik Web App.

## Langkah aktivasi (sekali saja, oleh pemilik)

1. **Ubah akses deployment** Web App: Deploy > Manage deployments > edit (ikon pensil) > Who has access: **Anyone** > Deploy. Tanpa ini, browser di GitHub Pages diarahkan ke halaman login Google dan setiap panggilan API gagal. Setelah diubah, halaman login aplikasi bisa dibuka siapa pun yang tahu URL-nya; data tetap dilindungi login aplikasi (akun, kata sandi, batas percobaan, peran). Web App tetap berjalan sebagai akun pemilik ("Execute as: Me").
2. **Aktifkan GitHub Pages**: repository > Settings > Pages > Build and deployment > Source: **Deploy from a branch**, Branch: **gh-pages**, folder **/ (root)** > Save. Jangan pilih branch `main`: isinya kode sumber, sehingga yang tampil hanya README.
3. Branch `gh-pages` diperbarui otomatis oleh workflow setiap ada perubahan frontend di `main` (atau manual: Actions > "Deploy frontend ke GitHub Pages" > Run workflow). Workflow menjalankan semua tes, membangun `web/`, memastikan tidak ada secret atau localhost, lalu meng-commit hasilnya ke `gh-pages`. Branch itu hanya berisi hasil build; jangan diedit manual.
4. **Uji** https://adminsystemgaspi.github.io/gaspi-notetaker/ : masuk, unggah rekaman pendek, tunggu selesai, unduh MoM dengan beberapa template, buka di Word.

Alamat Web App Apps Script tetap berfungsi, jadi kedua alamat bisa dipakai bersamaan.

Bila URL deployment berubah (deployment baru), ubah `apiUrl` di `web.config.json` lalu push; workflow membangun ulang frontend.

## Mencoba secara lokal

```bash
npm run dev
# Mode Apps Script (iframe):    http://localhost:8080/frame
# Mode GitHub Pages (fetch):     http://localhost:8081
```

Server lokal memakai kode server yang sama dengan tiruan Sheets, Drive, dan Gemini di memori. Mode 8081 berjalan dari origin berbeda dan tidak menjawab preflight, sama seperti Apps Script.

## Keterbatasan

- Setiap panggilan API ke Apps Script butuh sekitar 1 sampai 4 detik. Login sekitar 2 detik karena hashing kata sandi.
- Token sesi tetap hanya di memori halaman: refresh berarti masuk lagi.
- Kuota Apps Script berlaku untuk semua pengguna bersama-sama.
