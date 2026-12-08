'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const { createMock, toBuffer } = require('./helpers/gas-mock');
const zipLib = require('./helpers/zip');

const ADMIN_PASSWORD = 'KuatSekali2026x';
const plain = (v) => JSON.parse(JSON.stringify(v));

function boot({ withKey = true } = {}) {
  const m = createMock();
  m.gas.setup();
  Object.assign(m.state.properties, {
    BOOTSTRAP_SUPERADMIN_USERNAME: 'admin', BOOTSTRAP_SUPERADMIN_PASSWORD: ADMIN_PASSWORD, BOOTSTRAP_SUPERADMIN_FULL_NAME: 'Admin Gaspi'
  });
  m.gas.createFirstSuperadmin();
  if (withKey) m.state.properties.GEMINI_API_KEY = m.state.gemini.validKey = 'kunci-uji-' + crypto.randomBytes(8).toString('hex');
  m.adminToken = m.call('auth.login', { username: 'admin', password: ADMIN_PASSWORD }).data.token;
  return m;
}

function user(m, username) {
  const c = m.call('users.create', { username, fullName: 'Nama ' + username }, m.adminToken).data;
  const t = m.call('auth.login', { username, password: c.temporaryPassword }).data.token;
  return { id: c.user.id, token: m.call('auth.changePassword', { currentPassword: c.temporaryPassword, newPassword: 'SandiBaru2026x' }, t).data.token };
}

function upload(m, token, title, size = 300 * 1024, ext = 'm4a') {
  const data = crypto.randomBytes(size);
  const st = m.call('meetings.startUpload', { title, meetingDate: '2026-12-07', fileName: 'rapat.' + ext, mimeType: 'audio/mp4', sizeBytes: size }, token);
  assert.equal(st.ok, true, JSON.stringify(st));
  let r;
  for (let off = 0; off < size; off += st.data.chunkBytes) {
    r = m.call('meetings.uploadChunk', { uploadId: st.data.uploadId, offset: off, data: data.subarray(off, off + st.data.chunkBytes).toString('base64') }, token);
    assert.equal(r.ok, true, JSON.stringify(r));
  }
  return { meeting: r.data.meeting, bytes: data };
}

/** Jalankan pemroses seperti trigger, maju 1 menit tiap kali, sampai tidak ada pekerjaan. */
function drain(m, maxRuns = 50) {
  let runs = 0;
  for (; runs < maxRuns; runs++) {
    const r = m.gas.processQueue();
    if (r.ran && !r.remaining) return runs + 1;
    m.clock.offsetMs += 61 * 1000;
  }
  return runs;
}

function docxText(m, fileId) {
  const f = m.state.files.get(fileId);
  const parts = zipLib.unzip(toBuffer(f.blob._bytes));
  const doc = parts.find((p) => p.name === 'word/document.xml').data.toString('utf8');
  return { xml: doc, text: (doc.match(/<w:t[^>]*>[^<]*<\/w:t>/g) || []).map((t) => t.replace(/<[^>]+>/g, '')).join('|') };
}

test('tanpa API key: rekaman tetap masuk antrean dan status jujur "belum diaktifkan"', () => {
  const m = boot({ withKey: false });
  const u = user(m, 'ani');
  const { meeting } = upload(m, u.token, 'Rapat Tanpa Kunci');
  assert.equal(meeting.status, 'queued');
  assert.deepEqual(plain(m.gas.processQueue()), { ran: false, reason: 'not_configured' });
  const d = m.call('dashboard.get', {}, u.token).data;
  assert.equal(d.processing.state, 'not_configured');
  assert.equal(d.processing.waiting, 1);
  assert.equal(m.call('meetings.get', { id: meeting.id }, u.token).data.status, 'queued');
  assert.equal(m.state.triggers.length, 0, 'tanpa kunci tidak menjadwalkan apa pun');
});

test('alur lengkap: upload -> antrean -> transkrip -> ringkasan -> DOCX -> unduh', () => {
  const m = boot();
  assert.equal(m.gas.installAutoProcessing().ok, true);
  assert.equal(m.state.triggers.filter((t) => t.kind === 'every').length, 1);
  const u = user(m, 'budi');
  const { meeting, bytes } = upload(m, u.token, 'Rapat Distribusi');
  assert.equal(m.state.triggers.filter((t) => t.kind === 'after').length, 1, 'upload langsung menjadwalkan pemrosesan');

  const runs = drain(m);
  assert.ok(runs <= 3, 'selesai dalam ' + runs + ' eksekusi');
  const detail = m.call('meetings.get', { id: meeting.id }, u.token).data;
  assert.equal(detail.status, 'completed');
  assert.equal(detail.progressPercent, 100);
  assert.equal(detail.hasMom, true);

  // File yang dikirim ke AI sama persis dengan rekaman di Drive.
  assert.equal(Object.values(m.state.gemini.uploadedBytes)[0].equals(bytes), true);
  // Audio 1500 detik = 3 segmen 10 menit, masing-masing dipanggil sekali.
  assert.equal(m.state.gemini.segmentCalls, 3);
  // File di Gemini dihapus setelah selesai.
  assert.equal(Object.keys(m.state.gemini.files).length, 0);
  // API key tidak pernah di URL, selalu di header.
  assert.ok(m.state.gemini.requests.every((r) => r.url.startsWith('https://gemini.mock/') || r.hasKeyHeader));

  const res = m.call('meetings.result', { id: meeting.id }, u.token).data;
  assert.match(res.transcript, /detik 0 sampai 600[\s\S]*detik 600 sampai 1200[\s\S]*detik 1200 sampai 1500/);
  assert.equal(res.result.keputusan[0].uraian, 'Menambah satu armada mulai minggu depan');
  assert.deepEqual(plain(m.state.gemini.analysisCalls), ['overview', 'outcomes'], 'analisis dua bagian, masing-masing sekali');
  assert.equal(res.result.activities.length, 2);
  assert.equal(res.result.peserta[0].jabatan, 'Kepala Gudang');
  assert.equal(res.result.actionItems[1].pic, '', 'PIC kosong tidak diisi karangan');
  assert.equal(res.canEdit, true);
  const row = m.sheetObjects('Meetings')[0];
  assert.equal(m.state.files.get(row.transcriptFileId).parentId, m.state.properties.TRANSCRIPTS_FOLDER_ID);
  assert.equal(m.state.files.get(row.momFileId).parentId, m.state.properties.GENERATED_MOM_FOLDER_ID);

  const dl = m.call('meetings.download', { meetingId: meeting.id, kind: 'mom' }, u.token).data;
  assert.match(dl.fileName, /^MoM - Rapat Distribusi - 2026-12-07 - Template bawaan\.docx$/);
  const parts = zipLib.unzip(Buffer.from(dl.base64, 'base64'));
  const xml = parts.find((p) => p.name === 'word/document.xml').data.toString('utf8');
  for (const s of ['Rapat Distribusi', '07/12/2026', 'Menambah satu armada mulai minggu depan', 'Siapkan kontrak sewa armada', 'Budi', '15 Desember 2026', 'Perlu dikonfirmasi', 'Biaya sewa armada belum disebutkan', 'Tim sepakat menambah satu armada.']) {
    assert.ok(xml.includes(s), 'DOCX memuat: ' + s);
  }
  assert.ok(!xml.includes('{{'), 'tidak ada placeholder tersisa');
  const logs = JSON.stringify(m.sheet('ActivityLogs').rows);
  assert.ok(logs.includes('meeting.processed'));
  assert.ok(!logs.includes('isi pembicaraan'), 'isi transkrip tidak masuk log');
  assert.ok(!logs.includes(m.state.properties.GEMINI_API_KEY));
});

test('rekaman besar diunggah ke AI dalam beberapa potongan 8 MB', () => {
  const m = boot();
  const u = user(m, 'citra');
  const size = 20 * 1024 * 1024 + 12345;
  const { meeting, bytes } = upload(m, u.token, 'Rapat Panjang', size);
  drain(m);
  assert.equal(m.call('meetings.get', { id: meeting.id }, u.token).data.status, 'completed');
  assert.equal(Object.values(m.state.gemini.uploadedBytes)[0].equals(bytes), true);
  const chunkPosts = m.state.gemini.requests.filter((r) => r.url.startsWith('https://gemini.mock/upload/'));
  assert.equal(chunkPosts.length, 3);
});

test('kuota AI penuh (429): menunggu lalu lanjut otomatis tanpa mengulang segmen yang sudah selesai', () => {
  const m = boot();
  const u = user(m, 'dedi');
  const { meeting } = upload(m, u.token, 'Rapat Kuota');
  m.state.gemini.failures.push({ match: ':generateContent', code: 429 });
  m.gas.processQueue();
  const waiting = m.call('meetings.get', { id: meeting.id }, u.token).data;
  assert.equal(waiting.status, 'processing');
  assert.match(waiting.progressText, /Kuota layanan AI sedang penuh/);
  drain(m);
  assert.equal(m.call('meetings.get', { id: meeting.id }, u.token).data.status, 'completed');
  assert.equal(m.state.gemini.segmentCalls, 3, 'segmen yang gagal diulang, lainnya sekali');
  const transcript = m.call('meetings.result', { id: meeting.id }, u.token).data.transcript;
  assert.equal((transcript.match(/Pembicara 1/g) || []).length, 3, 'tidak ada duplikasi teks transkrip');
});

test('error permanen: status Gagal dengan alasan, lalu Coba lagi melanjutkan sampai selesai', () => {
  const m = boot();
  const u = user(m, 'eka');
  const { meeting } = upload(m, u.token, 'Rapat Gagal');
  const goodKey = m.state.properties.GEMINI_API_KEY;
  m.state.properties.GEMINI_API_KEY = 'kunci-salah';
  drain(m);
  const failed = m.call('meetings.get', { id: meeting.id }, u.token).data;
  assert.equal(failed.status, 'failed');
  assert.match(failed.errorMessage, /API key layanan AI tidak valid/);
  assert.equal(m.call('dashboard.get', {}, u.token).data.stats.failed, 1);

  const other = user(m, 'fani');
  assert.equal(m.call('meetings.retry', { id: meeting.id }, other.token).error.code, 'not_found');
  m.state.properties.GEMINI_API_KEY = goodKey;
  const retried = m.call('meetings.retry', { id: meeting.id }, u.token);
  assert.equal(retried.data.status, 'queued');
  assert.equal(m.call('meetings.retry', { id: meeting.id }, u.token).error.code, 'not_failed');
  drain(m);
  assert.equal(m.call('meetings.get', { id: meeting.id }, u.token).data.status, 'completed');
  assert.ok(m.sheetObjects('ActivityLogs').some((l) => l.action === 'meeting.retry'));
});

test('kegagalan sementara berulang berhenti setelah batas percobaan dengan pesan jelas', () => {
  const m = boot();
  const u = user(m, 'gita');
  const { meeting } = upload(m, u.token, 'Rapat Server Sibuk');
  for (let i = 0; i < 10; i++) m.state.gemini.failures.push({ match: '/upload/v1beta/files', code: 503 });
  for (let i = 0; i < 12; i++) { m.gas.processQueue(); m.clock.offsetMs += 61 * 60 * 1000; }
  // Sesi login sudah kedaluwarsa setelah jam-jam simulasi; periksa langsung di sheet.
  const d = m.sheetObjects('Meetings').find((x) => x.id === meeting.id);
  assert.equal(d.status, 'failed');
  assert.match(d.errorMessage, /sedang sibuk.*Sudah dicoba 5 kali/);
});

test('file di layanan AI kedaluwarsa: unggah ulang otomatis', () => {
  const m = boot();
  const u = user(m, 'hadi');
  const { meeting } = upload(m, u.token, 'Rapat Kedaluwarsa');
  m.state.gemini.failures.push({ match: ':generateContent', code: 404 });
  drain(m);
  assert.equal(m.call('meetings.get', { id: meeting.id }, u.token).data.status, 'completed');
  assert.equal(Object.keys(m.state.gemini.uploadedBytes).length, 2, 'rekaman diunggah ulang sekali');
});

test('beberapa rekaman diproses berurutan, satu pemroses aktif pada satu waktu', () => {
  const m = boot();
  const a = user(m, 'ira');
  const b = user(m, 'joni');
  const m1 = upload(m, a.token, 'Rapat Pertama').meeting;
  m.clock.offsetMs += 1000;
  const m2 = upload(m, b.token, 'Rapat Kedua').meeting;
  m.clock.offsetMs += 1000;
  const m3 = upload(m, a.token, 'Rapat Ketiga').meeting;
  m.state.properties.PROCESSOR_LEASE_UNTIL = String(Date.now() + m.clock.offsetMs + 60000);
  assert.deepEqual(plain(m.gas.processQueue()), { ran: false, reason: 'busy' });
  delete m.state.properties.PROCESSOR_LEASE_UNTIL;
  drain(m);
  for (const [mt, tok] of [[m1, a.token], [m2, b.token], [m3, a.token]]) {
    assert.equal(m.call('meetings.get', { id: mt.id }, tok).data.status, 'completed', mt.title);
  }
  assert.equal(m.state.gemini.segmentCalls, 9, 'tiap rekaman 3 segmen, tidak ada yang diproses dua kali');
  const order = m.sheetObjects('ActivityLogs').filter((l) => l.action === 'meeting.processed').map((l) => l.targetId);
  assert.deepEqual(order, [m1.id, m2.id, m3.id]);
});

test('hasil bisa diedit pemilik, DOCX dibuat ulang; orang lain tidak bisa melihat atau mengubah', () => {
  const m = boot();
  const u = user(m, 'kiki');
  const other = user(m, 'lala');
  const { meeting } = upload(m, u.token, 'Rapat Edit');
  drain(m);
  const before = m.sheetObjects('Meetings')[0].momFileId;
  assert.equal(m.call('meetings.result', { id: meeting.id }, other.token).error.code, 'not_found');
  assert.equal(m.call('meetings.saveResult', { meetingId: meeting.id, result: {} }, other.token).error.code, 'not_found');
  const res = m.call('meetings.result', { id: meeting.id }, u.token).data.result;
  res.actionItems[1].pic = 'Sari';
  res.actionItems[1].deadline = '20 Desember 2026';
  res.keputusan.push('=HYPERLINK("http://x")');
  const saved = m.call('meetings.saveResult', { meetingId: meeting.id, result: res }, u.token);
  assert.equal(saved.ok, true, JSON.stringify(saved));
  const after = m.sheetObjects('Meetings')[0].momFileId;
  assert.notEqual(after, before);
  assert.equal(m.state.files.get(before).trashed, true, 'DOCX lama dipindah ke trash');
  const { text } = docxText(m, after);
  assert.ok(text.includes('Sari') && text.includes('20 Desember 2026'));
  assert.ok(text.includes('=HYPERLINK(&quot;http://x&quot;)') || text.includes('=HYPERLINK'), 'teks apa adanya, aman di XML');
  assert.equal(m.call('meetings.result', { id: meeting.id }, u.token).data.resultSource, 'edited');
  assert.ok(m.sheetObjects('ActivityLogs').some((l) => l.action === 'meeting.result_edited'));
});

test('template DOCX dari Word: placeholder terpecah, baris tabel action item, header, format dipertahankan', () => {
  const fixture = path.join(__dirname, 'fixtures', 'template-word.docx');
  assert.ok(fs.existsSync(fixture), 'fixture dibuat dengan python-docx (tests/fixtures/make_fixtures.py)');
  const m = boot();
  const up = m.call('templates.upload', { name: 'Template Gaspi', documentTitle: 'NOTULEN RAPAT GASPI', fileName: 'template.docx', data: fs.readFileSync(fixture).toString('base64') }, m.adminToken);
  assert.equal(up.ok, true, JSON.stringify(up));
  m.call('templates.setActive', { id: up.data.template.id }, m.adminToken);
  const u = user(m, 'mira');
  upload(m, u.token, 'Rapat Template');
  drain(m);
  const row = m.sheetObjects('Meetings')[0];
  assert.equal(row.templateId, up.data.template.id);
  const f = m.state.files.get(row.momFileId);
  const parts = zipLib.unzip(toBuffer(f.blob._bytes));
  const original = zipLib.unzip(fs.readFileSync(fixture));
  // Semua bagian non-teks (gambar logo, style, numbering, setting) tidak berubah sedikit pun.
  for (const p of original) {
    if (/^word\/(document|header\d*|footer\d*)\.xml$/.test(p.name)) continue;
    const out = parts.find((x) => x.name === p.name);
    assert.ok(out && out.data.equals(p.data), 'bagian tidak berubah: ' + p.name);
  }
  const xml = parts.find((p) => p.name === 'word/document.xml').data.toString('utf8');
  const header = parts.find((p) => /^word\/header\d*\.xml$/.test(p.name)).data.toString('utf8');
  assert.ok(header.includes('NOTULEN RAPAT GASPI'));
  assert.ok(xml.includes('Rapat Template'));
  assert.ok(!xml.includes('{{') && !header.includes('{{'));
  assert.equal((xml.match(/Siapkan kontrak sewa armada|Kirim jadwal baru ke cabang/g) || []).length, 2, 'dua baris action item');
  assert.ok(xml.includes('<w:rFonts w:ascii="Calibri"') || xml.includes('w:sz w:val="24"'), 'format run asli ikut tersalin');
  fs.mkdirSync(path.join(__dirname, '..', 'tmp'), { recursive: true });
  fs.writeFileSync(path.join(__dirname, '..', 'tmp', 'hasil-template-word.docx'), toBuffer(f.blob._bytes));
});

test('template tanpa placeholder tetap dipakai: isi MoM ditambahkan di akhir', () => {
  const fixture = path.join(__dirname, 'fixtures', 'template-polos.docx');
  const m = boot();
  const up = m.call('templates.upload', { name: 'Polos', fileName: 'polos.docx', data: fs.readFileSync(fixture).toString('base64') }, m.adminToken);
  m.call('templates.setActive', { id: up.data.template.id }, m.adminToken);
  const u = user(m, 'nana');
  upload(m, u.token, 'Rapat Polos');
  drain(m);
  const { xml } = docxText(m, m.sheetObjects('Meetings')[0].momFileId);
  assert.ok(xml.indexOf('KOP SURAT PT GASPI') < xml.indexOf('Rapat Polos'), 'isi asli template tetap di atas');
  assert.ok(xml.includes('Menambah satu armada mulai minggu depan'));
  assert.ok(xml.lastIndexOf('<w:sectPr') > xml.indexOf('Menambah satu armada'), 'pengaturan halaman tetap di akhir');
});

test('tanpa template aktif: memakai template bawaan yang valid', () => {
  const m = boot();
  const u = user(m, 'oki');
  upload(m, u.token, 'Rapat Bawaan');
  drain(m);
  const f = m.state.files.get(m.sheetObjects('Meetings')[0].momFileId);
  fs.mkdirSync(path.join(__dirname, '..', 'tmp'), { recursive: true });
  fs.writeFileSync(path.join(__dirname, '..', 'tmp', 'hasil-template-bawaan.docx'), toBuffer(f.blob._bytes));
  const names = zipLib.unzip(toBuffer(f.blob._bytes)).map((p) => p.name).sort();
  assert.deepEqual(names, ['[Content_Types].xml', '_rels/.rels', 'word/_rels/document.xml.rels', 'word/document.xml', 'word/styles.xml']);
});

test('status pemrosesan di dashboard berdasarkan pemeriksaan antrean yang tercatat', () => {
  const m = boot();
  const u = user(m, 'pipit');
  assert.equal(m.call('dashboard.get', {}, u.token).data.processing.state, 'not_scheduled');
  m.gas.installAutoProcessing();
  m.gas.processQueue();
  assert.equal(m.call('dashboard.get', {}, u.token).data.processing.state, 'active');
  m.clock.offsetMs += 60 * 60 * 1000;
  assert.equal(m.gas.Processor_.status().state, 'stalled');
});

test('checkAiConnection memeriksa kunci dan model tanpa memproses rekaman', () => {
  const m = boot();
  assert.equal(m.gas.checkAiConnection().ok, true);
  m.state.properties.GEMINI_MODEL = 'model-tidak-ada';
  const r = m.gas.checkAiConnection();
  assert.equal(r.ok, false);
  assert.match(r.message, /gemini-3\.5-flash-lite/);
});

test('transkrip segmen dibersihkan dari baris di luar rentang waktu dan baris yang tumpang tindih', () => {
  const m = boot();
  const clean = m.gas.Processor_.cleanSegment;
  // Kasus nyata: diminta 30:00-40:00, model mengulang menit 20-an dulu, lalu menulis ulang 30:00-30:16 yang sudah ada.
  const raw = ['[20:00] Pembicara 2: ulangan lama.', '[23:45] Pembicara 2: ulangan lama juga.', 'lanjutan baris ulangan',
    '[30:00] Pembicara 1: sudah ada di segmen sebelumnya.', '[30:16] Pembicara 1: juga sudah ada.',
    '[30:26] Pembicara 1: baru.', 'lanjutan baris baru', '[31:27] Terima kasih.'].join('\n');
  assert.equal(clean(raw, 1800, 2400, 1816), '[30:26] Pembicara 1: baru.\nlanjutan baris baru\n[31:27] Terima kasih.');
  // Segmen pertama tanpa riwayat: semua baris di rentang dipertahankan, termasuk teks tanpa penanda waktu di awal.
  assert.equal(clean('Pembuka\n[00:05] A: halo', 0, 600, -1), 'Pembuka\n[00:05] A: halo');
  // Model memakai waktu relatif terhadap awal segmen: digeser ke waktu absolut.
  assert.equal(clean('[00:10] A: satu\n[09:50] A: dua', 600, 1200, 598), '[10:10] A: satu\n[19:50] A: dua');
  // Format jam:menit:detik untuk rekaman panjang.
  assert.equal(clean('[1:00:05] A: x', 3600, 4200, 3599), '[1:00:05] A: x');
});

test('segmen yang seluruhnya di luar rentang diulang otomatis, transkrip akhir tanpa ulangan', () => {
  const m = boot();
  const u = user(m, 'fajar');
  m.state.gemini.audioSeconds = 1500;
  let bad = 1;
  m.state.gemini.segmentText = (start, end) => {
    if (start === 600 && bad > 0) { bad--; return '[25:00] Pembicara 3: audio menit 25 yang salah tempat.'; }
    if (start === 1200) return '[05:00] Pembicara 2: ulangan menit lima.\n[20:00] Pembicara 1: isi pembicaraan detik 1200 sampai 1500.\n[AKHIR_AUDIO]';
    return null;
  };
  const { meeting } = upload(m, u.token, 'Rapat Ulangan');
  drain(m);
  const d = m.call('meetings.get', { id: meeting.id }, u.token).data;
  assert.equal(d.status, 'completed');
  const transcript = m.call('meetings.result', { id: meeting.id }, u.token).data.transcript;
  assert.ok(!/ulangan menit lima/.test(transcript), 'baris di luar rentang dibuang');
  assert.ok(!/salah tempat/.test(transcript), 'segmen salah tidak dipakai');
  assert.equal((transcript.match(/Pembicara 1/g) || []).length, 3, transcript);
  assert.ok(m.state.gemini.segmentCalls >= 4, 'segmen kedua diminta ulang');
});

test('proses ulang dari editor: hanya lewat Script Property, menolak hasil yang sudah diedit', () => {
  const m = boot();
  const u = user(m, 'gita');
  const { meeting } = upload(m, u.token, 'Rapat Ulang');
  drain(m);
  assert.equal(m.call('meetings.get', { id: meeting.id }, u.token).data.status, 'completed');
  assert.equal(m.gas.reprocessMeeting().ok, false, 'tanpa property tidak melakukan apa-apa');
  const callsBefore = m.state.gemini.segmentCalls;
  m.state.properties.REPROCESS_MEETING_ID = meeting.id;
  assert.equal(m.gas.reprocessMeeting().ok, true);
  assert.equal(m.state.properties.REPROCESS_MEETING_ID, undefined, 'property dihapus setelah dipakai');
  assert.equal(m.call('meetings.get', { id: meeting.id }, u.token).data.status, 'queued');
  drain(m);
  const after = m.call('meetings.result', { id: meeting.id }, u.token).data;
  assert.equal(after.meeting.status, 'completed');
  assert.equal(m.state.gemini.segmentCalls - callsBefore, 3, 'transkrip dibuat ulang dari awal');
  assert.equal((after.transcript.match(/Pembicara 1/g) || []).length, 3, 'transkrip lama tidak tertumpuk');
  // Setelah diedit pengguna, proses ulang ditolak.
  const r = after.result;
  r.ringkasan = 'Diedit manual.';
  assert.equal(m.call('meetings.saveResult', { meetingId: meeting.id, result: r }, u.token).ok, true);
  m.state.properties.REPROCESS_MEETING_ID = meeting.id;
  const denied = m.gas.reprocessMeeting();
  assert.equal(denied.ok, false);
  assert.match(denied.message, /sudah diedit/);
});

// ---------- Template berbentuk contoh MoM (struktur seperti "Template MOM GTI") ----------

/** DOCX tiruan dengan struktur yang sama seperti template MOM GTI (tanpa logo/merek perusahaan). */
function gtiLikeTemplate() {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
  const rp = (b) => '<w:rPr>' + (b ? '<w:b/><w:bCs/>' : '') + '<w:sz w:val="20"/></w:rPr>';
  const r = (t, b) => '<w:r>' + rp(b) + '<w:t xml:space="preserve">' + t + '</w:t></w:r>';
  let pid = 0x1A2B3C00;
  const p = (runs, extra = '') => '<w:p w14:paraId="' + (pid++).toString(16).toUpperCase() + '"><w:pPr>' + extra + '</w:pPr>' + runs + '</w:p>';
  const li = (lvl, runs) => p(runs, '<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="' + lvl + '"/><w:numId w:val="19"/></w:numPr>');
  const tc = (w, content, pr = '') => '<w:tc><w:tcPr><w:tcW w:w="' + w + '" w:type="dxa"/>' + pr + '</w:tcPr>' + content + '</w:tc>';
  const slot = tc(1800, p(r('Nama')) + p(r('[Jabatan]')));
  const sample = (n) => '<w:tr w14:paraId="0000000' + n + '">' + tc(485, p(r(String(n)))) + tc(4500, p(r('Poin', true) + r(': ', true) + r('isi') + r('.')), '<w:gridSpan w:val="3"/>') +
    tc(1417, p(r('Nama PIC'))) + tc(1427, p(r('On Progress', true))) + tc(3177, p(r('Deadline: 12 Des 2026'))) + '</w:tr>';
  const table = '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr><w:tblGrid>' + [485, 1133, 1811, 1556, 1417, 1427, 3177].map((w) => '<w:gridCol w:w="' + w + '"/>').join('') + '</w:tblGrid>' +
    '<w:tr>' + tc(1618, p(''), '<w:gridSpan w:val="2"/>') + tc(9388, p(r('[JUDUL MEETING', true) + r(' GTI', true) + r(']', true)), '<w:gridSpan w:val="5"/>') + '</w:tr>' +
    '<w:tr>' + tc(1618, p(r('Date', true) + r(' :')) + p(r('tanggal')), '<w:gridSpan w:val="2"/>') + tc(6211, p(r('Time', true) + r(' : ') + r('jam')), '<w:gridSpan w:val="4"/>') + tc(3177, p(r('Venue', true) + r(' : Online (Zoom Meeting)'))) + '</w:tr>' +
    '<w:tr>' + tc(1618, p(r('Participant', true)), '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>') + slot + slot + slot + slot + '</w:tr>' +
    '<w:tr>' + tc(1618, p(''), '<w:gridSpan w:val="2"/><w:vMerge/>') + slot + slot + slot + slot + '</w:tr>' +
    '<w:tr>' + tc(485, p(r('No'))) + tc(4500, p(r('Activity / Development', true)), '<w:gridSpan w:val="3"/>') + tc(1417, p(r('PIC', true))) + tc(1427, p(r('DOC ', true))) + tc(3177, p(r('Remarks', true))) + '</w:tr>' +
    [1, 2, 3].map(sample).join('') + '</w:tbl>';
  const heading = (t) => p(r(t, true), '<w:ind w:left="426"/>');
  const body = table + heading('Key Decisions') + [1, 2].map(() => li(0, r('Poin', true) + r(':', true)) + li(1, r('isi') + r('.'))).join('') +
    heading('Follow-ups') + li(0, r('isi')) + heading('Appendix') + li(0, r('Poin:', true)) + li(1, r('isi.')) + p('') +
    '<w:sectPr><w:footerReference w:type="default" r:id="rId9" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><w:pgSz w:w="11907" w:h="16839"/></w:sectPr>';
  const files = {
    '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    'word/document.xml': '<?xml version="1.0" encoding="UTF-8"?><w:document ' + W + '><w:body>' + body + '</w:body></w:document>',
    'word/footer1.xml': '<?xml version="1.0" encoding="UTF-8"?><w:ftr ' + W + '><w:p><w:r><w:t>Page </w:t></w:r><w:r><w:instrText> PAGE </w:instrText></w:r></w:p></w:ftr>',
    'word/media/image1.png': Buffer.from('89504e470d0a1a0a0000000d49484452', 'hex')
  };
  return zipLib.zip(Object.entries(files).map(([name, data]) => ({ name, data: Buffer.isBuffer(data) ? data : Buffer.from(data) })));
}

function analysisWith(counts) {
  const n = (k, f) => Array.from({ length: counts[k] || 0 }, (_, i) => f(i + 1));
  return {
    waktu: '', tempat: 'Zoom',
    ringkasan: 'Konteks rapat.\n\nTopik pertama dibahas rinci.',
    peserta: n('peserta', (i) => ({ nama: 'Orang ' + i, jabatan: i === 1 ? 'Manajer' : '' })),
    activities: n('activities', (i) => ({ judul: 'Topik ' + i, uraian: 'Uraian topik ' + i + ' & <detail>.', pic: i % 2 ? 'PIC ' + i : '', status: i % 3 ? 'On Progress' : '', remarks: i === 1 ? 'Deadline: 12 Des 2026' : '' })),
    keputusan: n('keputusan', (i) => ({ judul: 'Keputusan ' + i, uraian: 'Alasan keputusan ' + i + '.\nImplikasi keputusan ' + i + '.' })),
    actionItems: n('actionItems', (i) => ({ tugas: 'Tugas ' + i, pic: i === 1 ? 'Husen' : '', deadline: '', hasil: '', ketergantungan: '', status: '' })),
    followUps: n('followUps', (i) => 'Tindak lanjut ' + i + '.'),
    appendix: [{ judul: 'Data', uraian: 'Harga Rp7,5 juta per hari.' }],
    perluKonfirmasi: ['Nama vendor kurang jelas (perlu dicek).']
  };
}

function runWithTemplate(templateBuf, counts, title = 'GTI Meeting') {
  const m = boot();
  m.state.gemini.summary = analysisWith(counts);
  const up = m.call('templates.upload', { name: 'MOM GTI', fileName: 'Template MOM GTI.docx', data: templateBuf.toString('base64') }, m.adminToken);
  assert.equal(up.ok, true, JSON.stringify(up));
  m.call('templates.setActive', { id: up.data.template.id }, m.adminToken);
  const u = user(m, 'tester' + Math.floor(Math.random() * 1e6));
  const { meeting } = upload(m, u.token, title);
  drain(m);
  const d = m.call('meetings.get', { id: meeting.id }, u.token).data;
  assert.equal(d.status, 'completed', d.errorMessage);
  const row = m.sheetObjects('Meetings')[0];
  return { m, u, meeting, row, out: toBuffer(m.state.files.get(row.momFileId).blob._bytes), tplFileId: m.sheetObjects('Templates')[0].docxFileId };
}

const texts = (xml) => (xml.match(/<w:t[^>]*>[^<]*<\/w:t>/g) || []).map((t) => t.replace(/<[^>]+>/g, '')).join('');

test('template contoh MoM (struktur GTI): tabel lebih dari 12 baris, >4 keputusan, banyak follow-up, format dipertahankan', () => {
  const tpl = gtiLikeTemplate();
  const { out } = runWithTemplate(tpl, { peserta: 10, activities: 20, keputusan: 6, actionItems: 5, followUps: 4 });
  const parts = zipLib.unzip(out);
  const orig = zipLib.unzip(tpl);
  for (const p of orig) {
    if (p.name === 'word/document.xml') continue;
    assert.ok(parts.find((x) => x.name === p.name).data.equals(p.data), 'bagian tidak berubah: ' + p.name);
  }
  const xml = parts.find((p) => p.name === 'word/document.xml').data.toString('utf8');
  const all = texts(xml);
  // Contoh dari template tidak tersisa.
  for (const s of ['[JUDUL', 'Nama PIC', 'Poin:', 'tanggal', 'Online (Zoom Meeting)', 'Deadline: 12 Des 2026Poin']) assert.ok(!all.includes(s), 'contoh template dibuang: ' + s);
  assert.ok(all.includes('GTI Meeting') && all.includes('7 Desember 2026') && all.includes('Venue : Zoom') && all.includes('Time : Perlu dikonfirmasi'));
  // 20 baris Activity (template hanya punya 3 baris contoh), nomor berurutan, format sel ikut.
  const rows = xml.match(/<w:tr[\s>][\s\S]*?<\/w:tr>/g);
  const actRows = rows.filter((r) => /Uraian topik \d+/.test(r));
  assert.equal(actRows.length, 20);
  actRows.forEach((r, i) => {
    assert.ok(texts(r).startsWith(String(i + 1) + 'Topik ' + (i + 1) + ': Uraian topik'), texts(r));
    assert.ok(r.includes('<w:gridSpan w:val="3"/>') && r.includes('<w:cantSplit/>'));
  });
  assert.ok(texts(actRows[1]).includes('Belum ditentukan'), 'PIC kosong tidak dikarang');
  assert.ok(texts(actRows[2]).includes('Perlu dikonfirmasi'), 'DOC kosong ditandai');
  assert.ok(xml.includes('Uraian topik 1 &amp; &lt;detail&gt;.'), 'karakter khusus di-escape');
  assert.ok(/<w:b\/><w:bCs\/><w:sz w:val="20"\/><\/w:rPr><w:t xml:space="preserve">Topik 1: /.test(xml), 'judul pembahasan tebal seperti "Poin:"');
  // Peserta: 10 orang -> 3 baris berisi 4 slot, sel "Participant" digabung vertikal.
  const pRows = rows.filter((r) => /Orang \d+/.test(r));
  assert.equal(pRows.length, 3);
  assert.ok(pRows[0].includes('w:vMerge w:val="restart"') && pRows[2].includes('<w:vMerge/>'));
  assert.ok(texts(pRows[0]).includes('Orang 1[Manajer]'));
  // Key Decisions: 6 (template 2 contoh), dua tingkat daftar.
  for (let i = 1; i <= 6; i++) assert.ok(all.includes('Keputusan ' + i + ':') && all.includes('Implikasi keputusan ' + i + '.'));
  assert.equal((xml.match(/<w:ilvl w:val="1"\/>/g) || []).length, 6 * 2 + 2, 'uraian keputusan + appendix di tingkat kedua');
  // Follow-ups: 5 action item (dengan PIC/Target) + 4 tindak lanjut.
  assert.ok(all.includes('Tugas 1. PIC: Husen. Target: Perlu dikonfirmasi.'));
  assert.ok(all.includes('Tugas 2. PIC: Belum ditentukan.'));
  for (let i = 1; i <= 4; i++) assert.ok(all.includes('Tindak lanjut ' + i + '.'));
  assert.ok(all.includes('Perlu dikonfirmasi:') && all.includes('Nama vendor kurang jelas (perlu dicek).'), 'hal perlu konfirmasi di Appendix');
  // Tidak ada ID paragraf ganda dari baris yang digandakan.
  const ids = xml.match(/w14:paraId="[^"]+"/g) || [];
  assert.equal(new Set(ids).size, ids.length);
  fs.mkdirSync(path.join(__dirname, '..', 'tmp'), { recursive: true });
  fs.writeFileSync(path.join(__dirname, '..', 'tmp', 'hasil-template-gti-tiruan.docx'), out);
});

test('template contoh MoM: data sedikit, baris peserta kedua dibuang, bagian kosong diberi keterangan', () => {
  const { out } = runWithTemplate(gtiLikeTemplate(), { peserta: 2, activities: 1, keputusan: 0, actionItems: 0, followUps: 0 });
  const xml = zipLib.unzip(out).find((p) => p.name === 'word/document.xml').data.toString('utf8');
  const all = texts(xml);
  assert.equal((xml.match(/Orang \d/g) || []).length, 2);
  assert.ok(!/Nama\[|\[Jabatan\]|Nama PIC/.test(all), all.slice(0, 400));
  assert.ok(all.includes('Tidak ada keputusan yang tercatat.') && all.includes('Tidak ada tindak lanjut yang tercatat.'));
  assert.ok(!/<w:b\/>[^<]*<w:bCs\/>[^<]*<w:sz w:val="20"\/><\/w:rPr><w:t xml:space="preserve">Tidak ada keputusan/.test(xml), 'keterangan kosong tidak tebal');
});

test('file template asli di Drive tidak diubah; DOCX hasil dibuat sebagai file baru', () => {
  const tpl = gtiLikeTemplate();
  const { m, tplFileId, row } = runWithTemplate(tpl, { peserta: 1, activities: 2 });
  assert.ok(toBuffer(m.state.files.get(tplFileId).blob._bytes).equals(tpl));
  assert.notEqual(row.momFileId, tplFileId);
});

test('checkTemplate: diagnosis template aktif (tipe file, isi paket, mode pengisian) tanpa mengubah apa pun', () => {
  const m = boot();
  const up = m.call('templates.upload', { name: 'MOM GTI', fileName: 'Template MOM GTI.docx', data: gtiLikeTemplate().toString('base64') }, m.adminToken);
  m.call('templates.setActive', { id: up.data.template.id }, m.adminToken);
  const r = plain(m.gas.checkTemplate());
  assert.equal(r.ok, true, r.message);
  assert.equal(r.info.fillMode, 'heuristic');
  assert.equal(r.info.firstBytes, '50 4b 03 04');
  assert.match(r.info.unzipOriginalBlob, /^gagal/, 'Utilities.unzip menolak blob bertipe DOCX: akar masalah "template rusak"');
  assert.equal(r.info.outputValid, true);
});

test('template asli MOM GTI (opsional, GASPI_GTI_TEMPLATE): 25 baris, 7 keputusan, semua bagian lain identik', { skip: !process.env.GASPI_GTI_TEMPLATE }, () => {
  const tpl = fs.readFileSync(process.env.GASPI_GTI_TEMPLATE);
  const { out } = runWithTemplate(tpl, { peserta: 9, activities: 25, keputusan: 7, actionItems: 8, followUps: 3 });
  const parts = zipLib.unzip(out);
  for (const p of zipLib.unzip(tpl)) {
    if (p.name === 'word/document.xml') continue;
    assert.ok(parts.find((x) => x.name === p.name).data.equals(p.data), 'tidak berubah: ' + p.name);
  }
  const xml = parts.find((p) => p.name === 'word/document.xml').data.toString('utf8');
  assert.equal((xml.match(/Uraian topik \d+/g) || []).length, 25);
  assert.ok(!texts(xml).includes('Nama PIC') && !texts(xml).includes('[JUDUL'));
  fs.mkdirSync(path.join(__dirname, '..', 'tmp'), { recursive: true });
  fs.writeFileSync(path.join(__dirname, '..', 'tmp', 'hasil-template-gti-asli.docx'), out);
});

test('penanda akhir audio palsu dari model diabaikan bila durasi rekaman diketahui', () => {
  const m = boot();
  const u = user(m, 'hana');
  m.state.gemini.audioSeconds = 1900;
  m.state.gemini.segmentText = (start) => (start === 600 ? '[10:05] Pembicara 1: isi pembicaraan detik 600 sampai 1200.\n[AKHIR_AUDIO]' : null);
  const { meeting } = upload(m, u.token, 'Rapat Panjang');
  drain(m);
  const t = m.call('meetings.result', { id: meeting.id }, u.token).data.transcript;
  assert.match(t, /detik 1200 sampai 1800[\s\S]*detik 1800 sampai 1900/, 'segmen setelah penanda palsu tetap ditranskrip');
  assert.equal(m.state.gemini.segmentCalls, 4);
});

test('model utama kelebihan beban (503): permintaan dialihkan sekali ke model cadangan bila diisi', () => {
  const m = boot();
  m.state.properties.GEMINI_FALLBACK_MODEL = 'gemini-3.1-flash-lite';
  const u = user(m, 'irma');
  for (let i = 0; i < 6; i++) m.state.gemini.failures.push({ match: 'gemini-3.5-flash-lite:generateContent', code: 503, message: 'This model is currently experiencing high demand.' });
  const { meeting } = upload(m, u.token, 'Rapat Sibuk');
  drain(m);
  assert.equal(m.call('meetings.get', { id: meeting.id }, u.token).data.status, 'completed');
  assert.ok(m.state.gemini.requests.some((r) => r.url.includes('gemini-3.1-flash-lite:generateContent')), 'model cadangan dipakai');
  assert.match(plain(m.gas.checkAiConnection()).message, /Model cadangan \(GEMINI_FALLBACK_MODEL\): "gemini-3.1-flash-lite" tersedia/);
});
