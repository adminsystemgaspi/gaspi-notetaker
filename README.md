# Gaspi AI Meeting Note Taker

Aplikasi internal untuk mengubah rekaman meeting menjadi Minutes of Meeting (MoM).

**Alur aplikasi:** Unggah rekaman → Menunggu → Sedang diproses → Selesai → Unduh DOCX.

Rekaman diproses otomatis oleh Apps Script memakai Gemini API (free tier Google AI Studio): transkrip, ringkasan, poin penting, keputusan, action items, lalu dokumen MoM DOCX dari template aktif. Hasil bisa diperiksa dan diedit sebelum diunduh. Pemrosesan butuh API key Gemini (lihat [bagian 7a](#7a-mengaktifkan-pemrosesan-ai-otomatis)). Tanpa key, rekaman tetap tersimpan di antrean.

Persiapan pindah hosting frontend ke GitHub Pages ada di [docs/GITHUB-PAGES.md](docs/GITHUB-PAGES.md).

Aplikasi berjalan sepenuhnya di akun Google Anda:

| Bagian | Teknologi | Biaya |
|---|---|---|
| Aplikasi web (tampilan + server) | Google Apps Script Web App | Gratis dalam kuota Apps Script |
| Database | Google Sheets | Gratis |
| File (rekaman, transkrip, template, MoM) | Google Drive | Gratis dalam kuota penyimpanan akun |
| Kode sumber | GitHub (repository ini) | Gratis |
| AI (transkripsi dan ringkasan) | Gemini API, free tier Google AI Studio | Gratis dalam batas kuota. Lihat catatan privasi di bagian 9 |

---

## Daftar isi

1. [Ringkasan file](#1-ringkasan-file)
2. [Struktur project](#2-struktur-project)
3. [Menghubungkan project dengan Google Apps Script](#3-menghubungkan-project-dengan-google-apps-script)
4. [Membuat Google Sheets dan Google Drive](#4-membuat-google-sheets-dan-google-drive)
5. [Script Properties](#5-script-properties)
6. [Deployment](#6-deployment)
7. [Membuat akun Superadmin pertama](#7-membuat-akun-superadmin-pertama)
   - [7a. Mengaktifkan pemrosesan AI otomatis](#7a-mengaktifkan-pemrosesan-ai-otomatis)
   - [7b. Template DOCX](#7b-template-docx)
8. [Menguji login dan role](#8-menguji-login-dan-role)
9. [Keterbatasan yang masih ada](#9-keterbatasan-yang-masih-ada)
10. [Untuk developer](#10-untuk-developer)

---

## 1. Ringkasan file

**Server (Apps Script, folder `src/server/`)**

| File | Isi |
|---|---|
| `Config.js` | Konstanta: role, status, batas akun, nama folder, struktur sheet, nama Script Properties |
| `Util.js` | Helper umum dan `AppError_` (error yang aman ditampilkan ke pengguna) |
| `Database.js` | Baca/tulis Google Sheets, kunci tulis (LockService), pembuatan sheet otomatis, `Props_` |
| `DriveService.js` | Simpan dan baca file Drive, unggah bertahap (resumable upload) |
| `PasswordService.js` | Hash kata sandi PBKDF2-SHA256 + salt, aturan kata sandi, kata sandi sementara |
| `AuthService.js` | Login, sesi, logout, ganti kata sandi, pembatasan percobaan login |
| `UserService.js` | Manajemen akun (buat, ubah, aktif/nonaktif, reset kata sandi), batas 10 akun |
| `MeetingService.js` | Unggah rekaman, riwayat, detail, unduhan, statistik dashboard, cek kepemilikan |
| `TemplateService.js` | Unggah template DOCX, template aktif, judul dokumen, logo |
| `SettingsService.js` | Pengaturan sistem di sheet SystemSettings |
| `LogService.js` | Activity log dengan penyaringan data sensitif |
| `AiService.js` | Klien Gemini API: unggah rekaman bertahap, transkrip per segmen, ringkasan terstruktur |
| `ProcessorService.js` | Pemrosesan antrean otomatis lewat trigger, coba ulang, status pemrosesan |
| `ResultService.js` | Simpan, baca, dan edit hasil MoM (JSON di Drive) |
| `DocxService.js` | Isi template DOCX dan template bawaan |
| `WorkerService.js` | Endpoint AI Worker opsional (Python lokal), tidak wajib lagi |
| `Api.js` | `doGet` (halaman web), `api` (semua permintaan dari browser), `doPost` (AI Worker) |
| `Setup.js` | Fungsi yang dijalankan dari editor: `setup`, `createFirstSuperadmin`, dan lainnya |

**Tampilan (folder `src/client/`)**

| File | Isi |
|---|---|
| `Index.html` | Kerangka halaman dan preloader |
| `css/Base.html` | Token desain (warna, tipografi, spasi), layout, responsif |
| `css/Components.html` | Tombol, form, tabel, dialog, status, state kosong/error, halaman login |
| `js/Core.html` | Panggilan API, sesi di memori, router, helper DOM aman |
| `js/Ui.html` | Ikon, toast, dialog konfirmasi, skeleton, input kata sandi |
| `js/Layout.html` | Sidebar dan menu mobile |
| `js/PageAuth.html` | Halaman masuk dan ganti kata sandi wajib |
| `js/PageDashboard.html` | Dashboard dan dialog unggah rekaman |
| `js/PageMeetings.html` | Riwayat meeting dan detail meeting |
| `js/PageAdmin.html` | Akun pengguna, template, log aktivitas, profil, pengaturan |
| `js/Main.html` | Alur utama aplikasi |

**Lainnya**

| File | Isi |
|---|---|
| `src/appsscript.json` | Manifest Apps Script: zona waktu, izin, pengaturan Web App |
| `.clasp.json.example` | Contoh konfigurasi clasp |
| `docs/AI-WORKER.md` | Protokol AI Worker opsional (tidak wajib sejak pemrosesan Gemini) |
| `docs/GITHUB-PAGES.md` | Audit dan langkah memindahkan frontend ke GitHub Pages |
| `tools/build-web.js`, `.github/workflows/pages.yml` | Build dan deploy frontend GitHub Pages (manual) |
| `tests/` | Tes otomatis kode server (Node.js) dengan tiruan Sheets/Drive |
| `tools/devserver/` | Server lokal untuk mencoba tampilan tanpa deploy |

## 2. Struktur project

```
gaspi-notetaker/
├── src/                      ← hanya folder ini yang dikirim ke Apps Script
│   ├── appsscript.json
│   ├── server/               ← kode server (.js, menjadi .gs di Apps Script)
│   └── client/               ← tampilan (HTML, CSS, JS dalam file .html)
├── docs/AI-WORKER.md
├── tests/
├── tools/devserver/
├── .clasp.json.example
└── package.json
```

Cara kerjanya:

- Pengguna membuka URL Web App. `doGet` mengirim halaman dari `src/client/Index.html`.
- Halaman memanggil server lewat `google.script.run.api({ action, token, payload })`. Semua pemeriksaan login, role, dan kepemilikan data dilakukan di `Api.js` dan service terkait.
- Data disimpan di Google Sheets. File disimpan di Google Drive milik akun yang men-deploy.
- AI Worker (fase berikutnya) memanggil `doPost` dengan API key.

Aturan penting di kode server: fungsi top-level yang **tidak** berakhiran garis bawah bisa dipanggil dari browser. Karena itu modul ditulis sebagai objek (`Db_`, `Auth_`, `Users_`, dan seterusnya) dan hanya `api`, `doGet`, `doPost`, serta fungsi setup yang terbuka. Fungsi setup dibuat aman bila dipanggil siapa pun (lihat bagian 7).

## 3. Menghubungkan project dengan Google Apps Script

Gunakan **satu akun Google khusus** untuk aplikasi ini (mis. akun admin sistem kantor). Semua rekaman dan data tersimpan di Drive akun ini.

### Cara A: dengan clasp (disarankan)

Butuh Node.js versi 20 atau lebih baru di komputer Anda.

1. Buka https://script.google.com/home/usersettings lalu aktifkan **Google Apps Script API**.
2. Pasang clasp dan masuk dengan akun Google tadi:
   ```bash
   npm install -g @google/clasp
   clasp login
   ```
3. Unduh repository ini, lalu buat project Apps Script baru:
   ```bash
   git clone https://github.com/adminsystemgaspi/gaspi-notetaker.git
   cd gaspi-notetaker
   clasp create --type standalone --title "Gaspi AI Meeting Note Taker" --rootDir src
   ```
   Perintah ini membuat file `.clasp.json` berisi `scriptId`. File tersebut tidak ikut ke GitHub.
4. Pastikan isi `.clasp.json` sama seperti `.clasp.json.example` (bagian `rootDir` dan `filePushOrder`), dengan `scriptId` milik Anda. Bila `clasp create` membuat `appsscript.json` baru di `src/`, kembalikan isinya ke versi repository (`git checkout src/appsscript.json`).
5. Kirim kode:
   ```bash
   clasp push
   ```
   Jawab **y** bila ditanya apakah manifest boleh ditimpa.
6. Buka project di browser:
   ```bash
   clasp open
   ```

### Cara B: tanpa clasp (salin manual)

1. Buka https://script.google.com lalu klik **Proyek baru**. Beri nama "Gaspi AI Meeting Note Taker".
2. Klik ikon roda gigi **Setelan project**, centang **Tampilkan file manifes "appsscript.json" di editor**. Salin isi `src/appsscript.json` ke file tersebut.
3. Untuk setiap file di `src/server/`, klik **+** lalu **Skrip**, beri nama yang sama tanpa `.js` (mis. `Config`), lalu salin isinya. Hapus file `Code.gs` bawaan.
4. Untuk setiap file di `src/client/`, klik **+** lalu **HTML**, beri nama **lengkap dengan foldernya** tanpa `.html`. Contoh: `client/Index`, `client/css/Base`, `client/js/Core`. Nama harus persis sama karena dipakai oleh `include_('client/js/Core')`.
5. Simpan semua file.

## 4. Membuat Google Sheets dan Google Drive

Spreadsheet dan folder dibuat otomatis oleh fungsi `setup`. Anda tidak perlu membuatnya manual.

1. Di editor Apps Script, buka file `Setup`.
2. Di toolbar, pilih fungsi **setup**, lalu klik **Run**.
3. Saat pertama kali, Google meminta izin. Pilih akun Anda, klik **Advanced** lalu **Go to Gaspi AI Meeting Note Taker (unsafe)**, lalu **Allow**. Peringatan "unsafe" muncul karena aplikasi ini belum diverifikasi Google; aplikasinya milik Anda sendiri. Izin yang diminta:
   - Google Sheets: menyimpan data aplikasi.
   - Google Drive: menyimpan rekaman, transkrip, template, dan MoM.
   - Koneksi eksternal: unggah rekaman bertahap ke Drive API.
4. Tunggu sampai log menampilkan hasil seperti `spreadsheetUrl` dan `rootFolderUrl`.

Hasilnya di Google Drive akun Anda:

```
Gaspi AI Meeting Note Taker/
├── Gaspi AI Meeting Note Taker - Database   (spreadsheet)
├── Recordings/
├── Transcripts/
├── Templates/
├── Generated MoM/
└── System Backups/
```

Spreadsheet berisi sheet `Users`, `Meetings`, `Templates`, `ActivityLogs`, `SystemSettings`, dan `ProcessingQueue` beserta header kolom.

`setup` aman dijalankan berulang. Ia hanya membuat yang belum ada dan tidak menggandakan sheet, folder, atau pengaturan. Bila struktur kolom bertambah di fase berikutnya, kolom baru ditambahkan di kanan tanpa mengubah data lama.

Semua folder dan file bersifat private. Aplikasi tidak pernah membuat link berbagi. Jangan bagikan folder ini secara manual; `setup` akan menampilkan peringatan bila menemukan folder yang dibagikan lewat link. Jangan mengedit isi spreadsheet secara manual kecuali untuk keperluan darurat, terutama kolom `passwordHash` dan `sessionVersion`.

## 5. Script Properties

Script Properties adalah tempat menyimpan konfigurasi rahasia di Apps Script. Buka **Setelan project** (ikon roda gigi), lalu bagian **Properti skrip**.

Dibuat otomatis oleh `setup`:

| Properti | Isi |
|---|---|
| `SPREADSHEET_ID` | ID spreadsheet database |
| `ROOT_FOLDER_ID`, `RECORDINGS_FOLDER_ID`, `TRANSCRIPTS_FOLDER_ID`, `TEMPLATES_FOLDER_ID`, `GENERATED_MOM_FOLDER_ID`, `BACKUPS_FOLDER_ID` | ID folder Drive |
| `WORKER_API_KEY` | Kunci untuk AI Worker. Rahasiakan. Untuk mengganti, hapus lalu jalankan `setup` lagi |

Anda isi sendiri bila diperlukan:

| Properti | Kapan dipakai |
|---|---|
| `BOOTSTRAP_SUPERADMIN_USERNAME` | Membuat Superadmin pertama (bagian 7) |
| `BOOTSTRAP_SUPERADMIN_PASSWORD` | Membuat Superadmin pertama. Otomatis dihapus setelah dipakai |
| `BOOTSTRAP_SUPERADMIN_FULL_NAME` | Opsional, nama Superadmin |
| `RESET_PASSWORD_USERNAME`, `RESET_PASSWORD_NEW_PASSWORD` | Darurat bila Superadmin lupa kata sandi. Jalankan fungsi `resetPasswordFromProperties`. Keduanya otomatis dihapus |
| `PASSWORD_HASH_ITERATIONS` | Opsional, jumlah iterasi hashing (minimal 1000, default 2000). Lihat bagian 9 |

Jangan pernah menulis nilai-nilai ini di kode atau di GitHub.

## 6. Deployment

1. Di editor, klik **Deploy** lalu **New deployment**.
2. Klik ikon roda gigi di samping "Select type", pilih **Web app**.
3. Isi:
   - **Description**: mis. `Phase 01`
   - **Execute as**: **Me** (akun Anda). Wajib, agar aplikasi bisa membaca spreadsheet dan folder private Anda.
   - **Who has access**: **Anyone**. Aplikasi punya login sendiri, dan AI Worker perlu memanggil URL ini tanpa akun Google.
4. Klik **Deploy**, lalu salin **Web app URL** (berakhiran `/exec`). Inilah alamat aplikasi untuk semua pengguna.

Dengan clasp, langkah yang sama bisa dilakukan lewat:

```bash
clasp push
clasp deploy --description "Phase 01"
```

Setelah mengubah kode, deployment lama **tidak** otomatis berubah. Pilih **Deploy**, lalu **Manage deployments**, edit deployment yang ada, pilih **Version: New version**, lalu **Deploy**. URL tetap sama.

### Pemecahan masalah deployment

| Gejala saat membuka Web app URL | Penyebab | Yang perlu dilakukan |
|---|---|---|
| Diarahkan ke halaman login Google | Deployment memakai akses "Anyone with Google account", "Only myself", atau akses domain | Lihat **Deploy > Manage deployments**. Aplikasi ini dirancang untuk **Anyone**. Dengan akses lain, AI Worker tidak bisa memanggil URL ini dan setiap pengguna wajib punya akun Google yang diizinkan |
| "Sorry, unable to open the file at this time" (404) | Akun Google yang sedang login di browser tidak punya akses ke deployment, atau browser login ke beberapa akun Google sekaligus | Buka di jendela samaran (incognito), atau keluar dari akun Google lain. Bila akses deployment "Only myself", hanya pemilik project yang bisa membuka |
| "Aplikasi belum disiapkan" | `setup` atau `createFirstSuperadmin` belum dijalankan, atau gagal | Jalankan keduanya dari editor dan periksa log eksekusi (menu **Executions**) |
| Perubahan kode tidak muncul | Deployment masih memakai versi lama | **Manage deployments**, edit deployment yang ada, pilih **New version** |

## 7. Membuat akun Superadmin pertama

1. Buka **Setelan project**, lalu **Properti skrip**, dan tambahkan:
   - `BOOTSTRAP_SUPERADMIN_USERNAME`: mis. `admin.gaspi` (huruf kecil, angka, titik, garis bawah, tanda hubung)
   - `BOOTSTRAP_SUPERADMIN_PASSWORD`: minimal 10 karakter, berisi huruf dan angka, tidak mengandung username
   - `BOOTSTRAP_SUPERADMIN_FULL_NAME`: opsional
2. Kembali ke editor, buka file `Setup`, pilih fungsi **createFirstSuperadmin**, klik **Run**.
3. Log menampilkan "Superadmin ... berhasil dibuat". Properti kata sandi otomatis dihapus.

Fungsi ini hanya bekerja satu kali. Bila sudah ada Superadmin, tidak ada akun baru yang dibuat.

Kenapa aman walau fungsi ini bisa dipanggil dari browser: fungsi hanya membaca username dan kata sandi dari Script Properties, yang hanya bisa diisi pemilik project dari editor. Orang lain yang memanggilnya tidak bisa menentukan akun apa yang dibuat.

## 7a. Mengaktifkan pemrosesan AI otomatis

1. Buka https://aistudio.google.com, masuk dengan akun Google, pilih **Get API key** lalu **Create API key**. Tidak perlu kartu kredit untuk free tier.
2. Di editor Apps Script: **Setelan project** > **Properti skrip** > tambahkan `GEMINI_API_KEY` dengan nilai key tadi. Jangan simpan key di kode, GitHub, atau chat.
3. Jalankan fungsi **checkAiConnection** (file `Setup`). Log harus berisi "API key valid. Model ... tersedia." Bila model tidak tersedia, log menampilkan model lain; isi Script Property `GEMINI_MODEL` dengan salah satunya.
4. Jalankan fungsi **installAutoProcessing**. Google akan meminta izin baru ("kelola trigger"), pilih **Allow**. Setelah itu antrean diperiksa setiap 5 menit, dan setiap rekaman baru langsung dijadwalkan dalam beberapa detik.
5. Dashboard menampilkan **Pemrosesan otomatis: Aktif**. Rekaman yang sudah menunggu di antrean ikut diproses.

Cara kerja di belakang layar (pengguna tidak perlu tahu): rekaman dikirim bertahap ke Gemini, ditranskrip per 10 menit, diringkas, lalu DOCX dibuat dari template aktif. Setiap tahap disimpan, jadi proses bisa berlanjut di eksekusi berikutnya. Gangguan sementara (kuota, jaringan) dicoba ulang otomatis sampai 5 kali. Kegagalan permanen ditampilkan dengan alasannya, dan pemilik meeting bisa menekan **Coba lagi**.

**Model cadangan (disarankan).** Pada jam sibuk Gemini kadang membalas "model sedang kelebihan beban" (HTTP 503). Sistem otomatis mencoba lagi (1, 3, 10, 30, 60 menit). Agar tidak menunggu, isi Script Property `GEMINI_FALLBACK_MODEL` dengan model flash lain yang tersedia (daftar tampil di log `checkAiConnection`); permintaan yang kena 503 langsung dikirim sekali ke model itu.

**Proses ulang satu meeting** (mis. setelah perbaikan sistem): isi Script Property `REPROCESS_MEETING_ID` dengan ID meeting, lalu jalankan fungsi **reprocessMeeting** (file `Setup`). Property dihapus otomatis setelah dipakai. Meeting yang hasilnya sudah diedit pengguna tidak diproses ulang, agar suntingan tidak hilang.

Transkrip per segmen diperiksa terhadap penanda waktunya. Baris yang berada di luar rentang segmen atau mengulang segmen sebelumnya dibuang; bila satu segmen seluruhnya salah rentang, segmen itu diminta ulang otomatis.

## 7b. Template DOCX

Superadmin bisa mengunggah **banyak template** di menu **Template**: unggah, beri nama dan deskripsi, lihat detail (isi dokumen dan pemetaan), aktifkan atau nonaktifkan, jadikan default, ganti file, analisis ulang, dan hapus. Pengguna memilih template setiap kali menekan **Unduh MoM** di halaman meeting; template default terpilih otomatis (atau template terakhir yang dipakai meeting itu bila masih aktif). Pilihan export tidak mengubah template default. Template nonaktif tampil tetapi tidak bisa dipilih. Menghapus template hanya menyembunyikannya dari daftar: file template dan dokumen MoM yang pernah dibuat tetap ada di Drive.

Setiap file diperiksa berdasarkan isinya, bukan ekstensi: tanda tangan ZIP, isi paket Office, content type dokumen Word (bukan Excel/PowerPoint/.docm), dan XML dokumen utama. File .doc lama atau DOCX yang dilindungi kata sandi ditolak dengan pesan yang menjelaskan cara memperbaikinya. Placeholder tidak wajib ada.

**Pemetaan oleh AI.** Saat template diunggah, diganti, atau dianalisis ulang, sistem membuat outline dokumen (judul bagian, paragraf, tabel per baris dan sel, label seperti "Date :") dan Gemini memetakan setiap bagian ke isi MoM secara semantik: ringkasan, poin pembahasan, catatan rinci, Activity / Development, keputusan, action item (PIC, deadline, hasil), follow-up, hal yang perlu dikonfirmasi, appendix, peserta, dan isian tanggal/waktu/tempat. Rencana pemetaan divalidasi (setiap bagian harus benar-benar ada dan bertipe cocok; yang tidak yakin dibiarkan) lalu disimpan per template, sehingga export tidak memanggil AI lagi. Bila AI tidak aktif atau gagal, pola struktur di bawah ini dipakai sebagai cadangan. Isi penting yang tidak punya tempat di template (pembahasan, keputusan, action item, follow-up) ditambahkan di akhir dokumen agar tidak hilang. Ringkasan pemetaan tampil di **Detail** template.

Template diisi langsung di dalam file DOCX tanpa konversi ke Google Docs. Logo, font, ukuran teks, warna, border, margin, header, footer (termasuk nomor halaman), dan tata letak tidak berubah. File template asli hanya dibaca; setiap export menghasilkan file DOCX baru di folder Generated MoM.

**A. Template berbentuk contoh MoM (seperti "Template MOM GTI").** Tidak perlu placeholder. Bagian dikenali dari strukturnya:

| Di template | Diisi dengan |
|---|---|
| Teks `[JUDUL ...]` | Judul meeting |
| `Date :` lalu teks `tanggal`, `Time : ...`, `Venue : ...` | Tanggal meeting, waktu dan tempat dari rekaman (atau **Perlu dikonfirmasi**) |
| Sel berisi `Nama` dan `[Jabatan]` | Peserta, 4 per baris; baris ditambah bila peserta lebih banyak |
| Tabel dengan header `No`, `Activity / Development`, `PIC`, `DOC`, `Remarks` | Satu baris per pokok bahasan. Baris contoh pertama dipakai sebagai cetakan format; jumlah baris mengikuti isi meeting, tidak dibatasi 12 |
| Judul bagian `Key Decisions` | Semua keputusan: judul tebal, uraian di sub-butir |
| Judul bagian `Follow-ups` | Semua action item (dengan PIC, Target, hasil yang diharapkan) lalu tindak lanjut lain |
| Judul bagian `Appendix` | Data pendukung dan daftar hal yang perlu dikonfirmasi |

Isi contoh di template ("Poin: isi.", "Nama PIC", dan sebagainya) dibuang dan diganti data. Baris tabel diberi pengaturan agar tidak terpotong di tengah saat pindah halaman.

**B. Template ber-placeholder.** Tulis placeholder persis, dengan kurung kurawal ganda:

| Placeholder | Isi |
|---|---|
| `{{JUDUL_DOKUMEN}}` | Judul dokumen dari pengaturan template |
| `{{JUDUL_MEETING}}`, `{{TANGGAL}}`, `{{WAKTU}}`, `{{TEMPAT}}`, `{{WAKTU_UNGGAH}}`, `{{PENGUNGGAH}}`, `{{MEETING_ID}}` | Informasi meeting |
| `{{PESERTA}}`, `{{RINGKASAN}}`, `{{ACTIVITIES}}`, `{{KEPUTUSAN}}`, `{{ACTION_ITEMS}}`, `{{FOLLOW_UPS}}`, `{{APPENDIX}}`, `{{PERLU_KONFIRMASI}}` | Daftar. Letakkan sendirian di satu paragraf (boleh bullet atau numbering): paragraf digandakan per butir dengan format yang sama. `{{POIN_PENTING}}` lama tetap berfungsi (= `{{ACTIVITIES}}`) |
| `{{ACT_NO}}`, `{{ACT_JUDUL}}`, `{{ACT_URAIAN}}`, `{{ACT_PIC}}`, `{{ACT_STATUS}}`, `{{ACT_REMARKS}}` | Di satu baris tabel: baris digandakan per pokok bahasan |
| `{{AI_NO}}`, `{{AI_TUGAS}}`, `{{AI_PIC}}`, `{{AI_DEADLINE}}`, `{{AI_HASIL}}` | Di satu baris tabel: baris digandakan per action item |

**C. Template lain.** Isi MoM ditambahkan di akhir dokumen. Bila belum ada template aktif, dipakai template bawaan sederhana.

PIC yang tidak disebut di rekaman ditulis **Belum ditentukan**; status, tenggat, waktu, dan tempat yang tidak disebut ditulis **Perlu dikonfirmasi**. Tidak ada yang dikarang.

**Memeriksa template.** Di editor Apps Script jalankan fungsi **checkTemplate** (file `Setup`). Log menampilkan file ID, tipe file di Drive, ukuran, tanda tangan file, isi paket DOCX, mode pengisian yang akan dipakai, dan hasil uji pengisian. Fungsi ini tidak mengubah apa pun.

**Isi hasil AI.** Analisis dilakukan dalam dua tahap atas seluruh transkrip: (1) waktu, tempat, ringkasan komprehensif per topik, peserta dengan jabatan, dan daftar Activity / Development; (2) keputusan dengan konteks dan implikasi, action item spesifik (PIC, target, hasil, ketergantungan), follow-up, appendix, dan hal yang perlu dikonfirmasi. Semua hasil tampil di halaman meeting dan bisa diedit; **Simpan dan buat ulang DOCX** membuat dokumen baru dari hasil yang sudah direvisi.

## 8. Menguji login dan role

Buka Web app URL, lalu lakukan uji berikut. Centang setiap baris yang berhasil.

**Login dan sesi**

- [ ] Halaman pertama menampilkan preloader, lalu halaman Masuk.
- [ ] Masuk dengan kata sandi salah menampilkan "Username atau kata sandi salah."
- [ ] Setelah 5 kali salah, muncul pesan untuk mencoba lagi dalam beberapa menit.
- [ ] Masuk sebagai Superadmin berhasil dan menampilkan Dashboard dengan menu Template, Akun pengguna, dan Log aktivitas.

**Akun**

- [ ] Di **Akun pengguna**, klik **Tambah akun**. Isi username, nama, jabatan. Catat kata sandi sementara yang muncul.
- [ ] Klik **Keluar**, lalu masuk dengan akun baru. Aplikasi meminta ganti kata sandi sebelum bisa dipakai.
- [ ] Setelah ganti kata sandi, menu hanya Dashboard, Riwayat meeting, dan Profil.
- [ ] Ubah alamat menjadi `.../exec#/users`. Muncul "Tidak ada akses". (Server juga menolak aksi Superadmin dari akun User walau dipanggil langsung; ini diuji di tes otomatis.)

**Kepemilikan data**

- [ ] Sebagai User A, unggah satu rekaman. Rekaman muncul di Drive folder `Recordings` dan di sheet `Meetings`.
- [ ] Masuk sebagai User B. Riwayat meeting B tidak menampilkan rekaman A.
- [ ] Masuk sebagai Superadmin. Riwayat menampilkan rekaman semua pengguna beserta nama pengunggah.

**Nonaktif dan reset**

- [ ] Saat User A sedang masuk di perangkat lain, Superadmin menonaktifkan A. Aksi berikutnya di perangkat A langsung kembali ke halaman Masuk.
- [ ] Reset kata sandi A menghasilkan kata sandi sementara baru dan kata sandi lama tidak berlaku.

**Log dan pengaturan**

- [ ] **Log aktivitas** menampilkan masuk, keluar, gagal masuk, pembuatan akun, perubahan akun, unggah meeting, dan perubahan template.
- [ ] Filter aktivitas dan tanggal berfungsi.
- [ ] Di sheet `ActivityLogs`, tidak ada kata sandi, token, atau isi meeting.
- [ ] Di **Profil**, Superadmin bisa mengubah pengaturan sistem dan perubahan tercatat di log.

**Tampilan**

- [ ] Buka di ponsel. Menu bisa dibuka lewat tombol garis tiga dan tabel berubah menjadi daftar.

## 9. Keterbatasan yang masih ada

Aplikasi ini cocok untuk penggunaan internal dengan jumlah akun kecil, tetapi **belum setara aplikasi production-grade** di server khusus. Keterbatasan yang perlu Anda ketahui:

**Keamanan**

- **Hash kata sandi lebih lemah dari standar ideal.** Apps Script tidak menyediakan Argon2 atau bcrypt. Aplikasi memakai PBKDF2-SHA256 dengan salt unik per akun, tetapi jumlah iterasinya (default 2.000) jauh di bawah rekomendasi OWASP (600.000) karena Apps Script lambat untuk komputasi ini. Bila spreadsheet bocor, kata sandi lemah bisa ditebak. Wajibkan kata sandi panjang. Jalankan `benchmarkPasswordHashing` di editor untuk melihat waktu hashing, lalu naikkan `PASSWORD_HASH_ITERATIONS` selama login masih terasa cepat. Hash lama diperbarui otomatis saat pengguna masuk berikutnya.
- **Tidak ada cookie HttpOnly.** Apps Script tidak bisa memasang cookie sesi. Token sesi disimpan di memori halaman saja, tidak di localStorage atau cookie. Konsekuensinya, **refresh halaman berarti harus masuk lagi**.
- **Sesi disimpan di CacheService.** Google bisa menghapus cache lebih awal, sehingga pengguna kadang perlu masuk lagi sebelum batas waktunya. Batas sesi: 60 menit tanpa aktivitas, maksimal 8 jam.
- **Pembatasan login hanya per username.** Apps Script tidak bisa melihat IP pengguna, jadi pembatasan percobaan login tidak bisa per IP. Pembatasan ini juga memakai cache dan tidak sepenuhnya presisi bila ada banyak permintaan bersamaan.
- **Siapa pun yang tahu URL bisa membuka halaman Masuk.** Akses Web App diatur "Anyone" agar login internal dan AI Worker berfungsi. Perlindungan sepenuhnya bergantung pada login aplikasi.
- **Pemilik akun Google punya akses penuh.** Siapa pun yang bisa masuk ke akun Google pemilik project dapat membaca spreadsheet, rekaman, dan Script Properties. Lindungi akun ini dengan verifikasi 2 langkah.
- **Fungsi setup bisa dipanggil dari browser.** Ini sifat Apps Script. Fungsi tersebut dibuat aman (hanya membuat yang belum ada, atau hanya bekerja dari nilai di Script Properties), tetapi tetap dicatat di sini.

**Kapasitas dan performa**

- Google Sheets bukan database sungguhan. Setiap permintaan membaca seluruh sheet terkait. Untuk 10 akun dan ribuan meeting masih wajar; log yang tumbuh sangat besar akan memperlambat halaman Log aktivitas. Pengarsipan log direncanakan di Phase 05.
- Rekaman besar diunggah per potongan 4 MB. File 500 MB berarti sekitar 125 panggilan dan bisa memakan waktu lama di koneksi lambat. Jangan tutup halaman selama unggah.
- Unduhan transkrip dan MoM lewat aplikasi dibatasi 25 MB per file, karena file dikirim melalui Apps Script agar folder Drive tetap private.
- Kuota Apps Script akun Google biasa (waktu eksekusi, UrlFetch, ukuran Drive) berlaku. Akun Google Workspace punya kuota lebih besar.
- Unduhan di dalam iframe Apps Script bergantung pada izin unduhan browser. Bila tombol unduh tidak memulai unduhan di browser tertentu, laporkan agar dibuat alternatifnya.

**Pemrosesan AI (Gemini free tier)**

- **Privasi:** pada free tier, Google menyatakan data yang dikirim dapat dipakai untuk meningkatkan produknya ("Used to improve our products: Yes"). Jangan memproses rapat yang sangat rahasia dengan free tier. Pilihannya: aktifkan billing di AI Studio (paid tier, data tidak dipakai, tetapi berbayar), atau gunakan AI Worker lokal.
- **Kuota:** free tier dibatasi jumlah permintaan per menit dan per hari per project. Satu rekaman 1 jam memakai sekitar 10 permintaan. Bila kuota habis, sistem menunggu dan mencoba lagi otomatis.
- **Kuota Apps Script:** trigger di akun gmail maksimal 90 menit per hari. Pemeriksaan antrean tiap 5 menit memakai sebagian kecil, sisanya untuk memproses rekaman.
- **Akurasi:** transkrip dan ringkasan bisa keliru, terutama nama orang, istilah teknis, dan audio berisik. Pembicara diberi label "Pembicara 1, 2, ..." kecuali namanya jelas disebut. Selalu periksa hasil sebelum dibagikan.
- **Model:** nama model Gemini bisa berubah. Jalankan `checkAiConnection` bila pemrosesan gagal dengan pesan model tidak ditemukan.

**Belum tersedia**

- Penghapusan otomatis rekaman setelah masa simpan. Angka masa simpan di dashboard adalah pengaturan, penghapusannya belum berjalan.
- Backup otomatis ke folder System Backups.
- Mengubah username dan menghapus akun. Akun nonaktif tetap dihitung dalam batas 10 akun.
- Antrean yang diambil worker lalu macet (worker mati di tengah proses) belum dikembalikan otomatis ke antrean.

**Font**

General Sans dimuat dari Fontshare (https://www.fontshare.com/fonts/general-sans, Indian Type Foundry, ITF Free Font License, gratis untuk penggunaan komersial). Bila jaringan memblokir `api.fontshare.com`, aplikasi otomatis memakai font sistem.

## 10. Untuk developer

```bash
npm test        # 49 tes otomatis, termasuk alur pemrosesan AI dan pembuatan DOCX kode server dengan tiruan Sheets, Drive, Cache, dan UrlFetch
npm run dev     # server lokal di http://localhost:8080, data di memori
```

Tes menjalankan file `src/server/*.js` yang sama dengan yang dikirim ke Apps Script, di dalam sandbox Node.js yang meniru layanan Google. Tiruan ini meniru perilaku penting (byte bertanda, formula di Sheets, resumable upload Drive), tetapi tetap tiruan. Uji di Apps Script asli tetap wajib sebelum dipakai (bagian 8).

Server lokal memakai tiruan Gemini API (`DEV_AI=0` untuk mematikan). Frontend versi GitHub Pages tersedia di `http://localhost:8081`.

Buka `http://localhost:8080/frame` untuk mencoba aplikasi di dalam iframe sandbox seperti di Apps Script asli. Perilaku link, riwayat halaman, dan unduhan bisa berbeda di dalam iframe, jadi uji juga di alamat ini.

`npm run dev` mencetak kata sandi Superadmin lokal dan `WORKER_API_KEY` lokal di terminal. Keduanya acak setiap kali dijalankan dan hanya berlaku di komputer Anda.

Konvensi kode:

- Fungsi top-level yang bisa dipanggil dari browser hanya `api`, `doGet`, `doPost`, dan fungsi setup. Fungsi lain berakhiran `_` atau berada di dalam objek modul.
- Modul tidak boleh memakai modul lain saat file dimuat, hanya di dalam fungsi, karena urutan file Apps Script tidak dijamin. Tes memuat file dalam urutan normal dan terbalik untuk memastikannya.
- Semua teks dari server ditampilkan lewat `textContent` (`App.el`), bukan `innerHTML`.
- Semua nilai yang ditulis ke Sheets melewati `Db_`, yang mencegah formula injection.
