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
  assert.equal(res.result.keputusan[0], 'Menambah satu armada mulai minggu depan');
  assert.equal(res.result.actionItems[1].pic, '', 'PIC kosong tidak diisi karangan');
  assert.equal(res.canEdit, true);
  const row = m.sheetObjects('Meetings')[0];
  assert.equal(m.state.files.get(row.transcriptFileId).parentId, m.state.properties.TRANSCRIPTS_FOLDER_ID);
  assert.equal(m.state.files.get(row.momFileId).parentId, m.state.properties.GENERATED_MOM_FOLDER_ID);

  const dl = m.call('meetings.download', { meetingId: meeting.id, kind: 'mom' }, u.token).data;
  assert.match(dl.fileName, /^MoM - Rapat Distribusi - 2026-12-07\.docx$/);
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
