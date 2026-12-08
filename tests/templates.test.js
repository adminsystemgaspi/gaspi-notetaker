'use strict';
/**
 * Banyak template MoM: validasi DOCX, pengelolaan (default, aktif/nonaktif, hapus, ganti file),
 * pemilihan template per export, dan pemetaan struktur oleh AI.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const { createMock, toBuffer } = require('./helpers/gas-mock');
const zipLib = require('./helpers/zip');

const ADMIN_PASSWORD = 'KuatSekali2026x';
const plain = (v) => JSON.parse(JSON.stringify(v));
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const CT_DOCX = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';

function boot() {
  const m = createMock();
  m.gas.setup();
  Object.assign(m.state.properties, { BOOTSTRAP_SUPERADMIN_USERNAME: 'admin', BOOTSTRAP_SUPERADMIN_PASSWORD: ADMIN_PASSWORD, BOOTSTRAP_SUPERADMIN_FULL_NAME: 'Admin Gaspi' });
  m.gas.createFirstSuperadmin();
  m.state.properties.GEMINI_API_KEY = m.state.gemini.validKey = 'kunci-uji-' + crypto.randomBytes(8).toString('hex');
  m.adminToken = m.call('auth.login', { username: 'admin', password: ADMIN_PASSWORD }).data.token;
  return m;
}

function user(m, username) {
  const c = m.call('users.create', { username, fullName: 'Nama ' + username }, m.adminToken).data;
  const t = m.call('auth.login', { username, password: c.temporaryPassword }).data.token;
  return { id: c.user.id, token: m.call('auth.changePassword', { currentPassword: c.temporaryPassword, newPassword: 'SandiBaru2026x' }, t).data.token };
}

function upload(m, token, title) {
  const data = crypto.randomBytes(2048);
  const st = m.call('meetings.startUpload', { title, meetingDate: '2026-12-07', fileName: 'rapat.m4a', mimeType: 'audio/mp4', sizeBytes: data.length }, token);
  return m.call('meetings.uploadChunk', { uploadId: st.data.uploadId, offset: 0, data: data.toString('base64') }, token).data.meeting;
}

function drain(m) {
  for (let i = 0; i < 50; i++) {
    const r = m.gas.processQueue();
    if (r.ran && !r.remaining) return;
    m.clock.offsetMs += 61 * 1000;
  }
}

function docx(files) {
  return zipLib.zip(Object.entries(files).map(([name, data]) => ({ name, data: Buffer.isBuffer(data) ? data : Buffer.from(data) })));
}

function docXml(body) {
  return '<?xml version="1.0" encoding="UTF-8"?><w:document ' + W + '><w:body>' + body + '<w:sectPr><w:pgSz w:w="11907" w:h="16839"/></w:sectPr></w:body></w:document>';
}

const r = (t, b) => '<w:r><w:rPr>' + (b ? '<w:b/>' : '') + '<w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">' + t + '</w:t></w:r>';
let pid = 0x2000;
const p = (runs, pPr = '') => '<w:p w14:paraId="' + (pid++).toString(16).toUpperCase() + '"><w:pPr>' + pPr + '</w:pPr>' + runs + '</w:p>';
const tc = (content) => '<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>' + content + '</w:tc>';

/** Template dengan judul dan kolom yang TIDAK dikenali pola: harus dipetakan AI. */
function customTemplate() {
  const body = [
    p(r('RISALAH RAPAT KOORDINASI', true), '<w:pStyle w:val="Title"/>'),
    p(r('Hari/Tanggal: ', true) + r('Senin, 1 Januari 2026')),
    p(r('Lokasi rapat: ', true) + r('Ruang Merapi')),
    p(r('Gambaran Umum', true)),
    p(r('Paragraf ringkasan contoh.')),
    p(r('Hasil Kesepakatan', true)),
    p(r('Kesepakatan contoh'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>'),
    '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr>' + ['Rencana Tindak', 'Pelaksana', 'Tenggat', 'Keterangan'].map((h) => tc(p(r(h, true)))).join('') + '</w:tr>' +
      '<w:tr>' + ['Tindakan contoh', 'Nama', 'Tanggal', '-'].map((h) => tc(p(r(h)))).join('') + '</w:tr></w:tbl>',
    p(r('Isu Terbuka', true)),
    p(r('Isu contoh.'))
  ].join('');
  return docx({ '[Content_Types].xml': CT_DOCX, 'word/document.xml': docXml(body), 'word/media/image1.png': Buffer.from('89504e470d0a1a0a', 'hex') });
}

/** Rencana yang "dihasilkan AI" untuk customTemplate, termasuk entri tidak valid yang harus dibuang. */
function customPlan(prompt) {
  if (!prompt.includes('Rencana Tindak')) return null;
  return {
    values: [
      { target: 'B1', field: 'date', keepLabel: true },
      { target: 'B2', field: 'venue', keepLabel: true },
      { target: 'B99', field: 'title', keepLabel: false }
    ],
    sections: [
      { heading: 'B3', field: 'summary', sampleFrom: 'B4', sampleTo: 'B4' },
      { heading: 'B5', field: 'decisions', sampleFrom: 'B6', sampleTo: 'B6' },
      { heading: 'B8', field: 'pendingIssues', sampleFrom: 'B9', sampleTo: 'B9' },
      { heading: 'B7', field: 'notes', sampleFrom: '', sampleTo: '' }
    ],
    tables: [
      { table: 'B7', source: 'actionItems', headerRow: 0, firstDataRow: 1, lastDataRow: 1, columns: [{ col: 0, field: 'text' }, { col: 1, field: 'pic' }, { col: 2, field: 'deadline' }, { col: 3, field: 'remarks' }] },
      { table: 'B3', source: 'activities', headerRow: 0, firstDataRow: 1, lastDataRow: 1, columns: [{ col: 0, field: 'text' }] }
    ],
    participantGrids: [],
    notes: 'Template risalah dengan tabel rencana tindak.'
  };
}

const fixture = (n) => fs.readFileSync(path.join(__dirname, 'fixtures', n));
const xmlOf = (buf) => zipLib.unzip(buf).find((x) => x.name === 'word/document.xml').data.toString('utf8');
const texts = (xml) => (xml.match(/<w:t[^>]*>[^<]*<\/w:t>/g) || []).map((t) => t.replace(/<[^>]+>/g, '')).join('');

function uploadTpl(m, name, buf, extra = {}) {
  return m.call('templates.upload', Object.assign({ name, description: 'Deskripsi ' + name, fileName: name + '.docx', data: buf.toString('base64') }, extra), m.adminToken);
}

function exportMom(m, token, meetingId, templateId) {
  const res = m.call('meetings.export', { meetingId, templateId }, token);
  if (!res.ok) return res;
  res.xml = xmlOf(Buffer.from(res.data.base64, 'base64'));
  return res;
}

test('validasi DOCX berdasarkan isi: ZIP, content type, XML dokumen; pesan galat jelas', () => {
  const m = boot();
  const bad = (buf) => uploadTpl(m, 'X' + Math.random(), buf).error;
  let e = bad(Buffer.concat([Buffer.from([0x50, 0x4b, 0x03, 0x04]), crypto.randomBytes(300)]));
  assert.equal(e.code, 'template_invalid'); assert.match(e.message, /ZIP .*rusak/);
  e = bad(Buffer.concat([Buffer.from([0xd0, 0xcf, 0x11, 0xe0]), crypto.randomBytes(300)]));
  assert.match(e.message, /Word lama \(\.doc\)|kata sandi/);
  e = bad(Buffer.from('ini file teks biasa yang diganti ekstensinya'));
  assert.match(e.message, /Mengganti ekstensi/);
  e = bad(docx({ '[Content_Types].xml': CT_DOCX.replace('wordprocessingml.document.main', 'spreadsheetml.sheet.main'), 'xl/workbook.xml': '<a/>' }));
  assert.match(e.message, /bukan dokumen Word/);
  e = bad(docx({ '[Content_Types].xml': CT_DOCX.replace('wordprocessingml.document.main+xml', 'ms-word.document.macroEnabled.main+xml'), 'word/document.xml': docXml('') }));
  assert.match(e.message, /makro/);
  e = bad(docx({ '[Content_Types].xml': CT_DOCX, 'word/document.xml': docXml('<w:p><w:r><w:t>rusak</w:r></w:p>') }));
  assert.match(e.message, /XML di dalam DOCX rusak/);
  e = bad(docx({ '[Content_Types].xml': CT_DOCX }));
  assert.match(e.message, /word\/document\.xml/);
  // DOCX valid tanpa placeholder dan dengan tabel kompleks diterima.
  assert.equal(uploadTpl(m, 'Polos', fixture('template-polos.docx')).ok, true);
  assert.equal(uploadTpl(m, 'Risalah', customTemplate()).ok, true);
  assert.equal(m.sheetObjects('Templates').length, 2, 'file tidak valid tidak tersimpan');
});

test('tiga template: default, pilih berbeda per meeting, nonaktif tidak bisa dipilih, hapus aman', () => {
  const m = boot();
  m.state.gemini.templatePlan = customPlan;
  const u = user(m, 'sinta');
  const other = user(m, 'tono');

  const a = uploadTpl(m, 'Placeholder', fixture('template-word.docx'), { documentTitle: 'NOTULEN GASPI' }).data;
  const b = uploadTpl(m, 'Risalah', customTemplate()).data;
  const c = uploadTpl(m, 'Polos', fixture('template-polos.docx')).data;
  assert.equal(a.template.isDefault, true, 'template pertama otomatis default');
  assert.equal(a.template.mappingSource, 'placeholder');
  assert.equal(b.template.mappingSource, 'ai', JSON.stringify(b.analysis));
  assert.equal(c.analysis.source, 'append', 'tanpa struktur dikenali: isi ditambahkan di akhir');
  let list = m.call('templates.list', {}, m.adminToken).data;
  assert.equal(list.items.length, 3);
  assert.equal(list.defaultId, a.template.id);
  // Hanya Superadmin yang mengelola; pengguna hanya melihat pilihan export.
  assert.equal(m.call('templates.list', {}, u.token).error.code, 'forbidden');
  assert.equal(m.call('templates.setDefault', { id: b.template.id }, u.token).error.code, 'forbidden');

  // Ganti default.
  list = m.call('templates.setDefault', { id: b.template.id }, m.adminToken).data;
  assert.equal(list.defaultId, b.template.id);

  const m1 = upload(m, u.token, 'Rapat Satu');
  const m2 = upload(m, u.token, 'Rapat Dua');
  drain(m);
  // Dokumen otomatis setelah proses memakai template default saat itu.
  assert.equal(m.sheetObjects('Meetings').find((x) => x.id === m1.id).templateId, b.template.id);

  let opts = m.call('templates.options', { meetingId: m1.id }, u.token).data;
  assert.equal(opts.selectedId, b.template.id, 'default terpilih otomatis');
  assert.equal(opts.items.find((x) => x.id === 'builtin').available, true);

  // Export meeting 1 dengan template placeholder, meeting 2 dengan template polos, lalu bawaan.
  const e1 = exportMom(m, u.token, m1.id, a.template.id);
  assert.equal(e1.ok, true, JSON.stringify(e1.error));
  assert.match(e1.data.fileName, /Placeholder\.docx$/);
  assert.ok(e1.xml.includes('Rapat Satu') && !e1.xml.includes('{{'));
  const e2 = exportMom(m, u.token, m2.id, c.template.id);
  assert.ok(texts(e2.xml).includes('KOP SURAT PT GASPI') && texts(e2.xml).includes('Key Decisions'));
  const e3 = exportMom(m, u.token, m2.id, 'builtin');
  assert.match(e3.data.fileName, /Template bawaan\.docx$/);
  // Pilihan export tidak mengubah default; meeting mengingat template terakhirnya.
  assert.equal(m.call('templates.list', {}, m.adminToken).data.defaultId, b.template.id);
  assert.equal(m.call('templates.options', { meetingId: m1.id }, u.token).data.selectedId, a.template.id);

  // Template nonaktif: tidak bisa dipilih untuk export baru; default tidak bisa dinonaktifkan.
  assert.equal(m.call('templates.setActive', { id: b.template.id, active: false }, m.adminToken).error.code, 'is_default');
  m.call('templates.setActive', { id: a.template.id, active: false }, m.adminToken);
  opts = m.call('templates.options', { meetingId: m1.id }, u.token).data;
  assert.equal(opts.items.find((x) => x.id === a.template.id).available, false);
  assert.equal(opts.selectedId, b.template.id, 'template terakhir nonaktif: kembali ke default');
  assert.equal(exportMom(m, u.token, m1.id, a.template.id).error.code, 'template_unavailable');

  // Hapus template yang pernah dipakai: file export lama tetap ada, meeting tetap bisa diakses.
  const oldFile = m.sheetObjects('Meetings').find((x) => x.id === m2.id).momFileId;
  assert.equal(m.call('templates.remove', { id: c.template.id }, m.adminToken).ok, true);
  assert.equal(m.call('templates.list', {}, m.adminToken).data.items.length, 2);
  assert.ok(m.state.files.get(e2.data && m.sheetObjects('Templates').find((x) => x.id === c.template.id).docxFileId), 'file template tidak dihapus dari Drive');
  assert.equal(m.state.files.get(oldFile).trashed, false, 'dokumen MoM yang sudah diekspor tidak terdampak');
  assert.equal(m.call('meetings.download', { meetingId: m2.id, kind: 'mom' }, u.token).ok, true);
  assert.equal(m.call('meetings.result', { id: m2.id }, u.token).ok, true);
  assert.equal(exportMom(m, u.token, m2.id, c.template.id).error.code, 'template_unavailable');
  // Orang lain tidak bisa export meeting yang bukan miliknya.
  assert.equal(exportMom(m, other.token, m1.id, b.template.id).error.code, 'not_found');
  const logs = m.sheetObjects('ActivityLogs').map((l) => l.action);
  for (const x of ['template.default_set', 'template.deactivated', 'template.deleted', 'meeting.exported']) assert.ok(logs.includes(x), x);
});

test('pemetaan AI: struktur tak dikenal diisi sesuai makna; entri rencana tidak valid dibuang', () => {
  const m = boot();
  m.state.gemini.templatePlan = customPlan;
  const u = user(m, 'umar');
  const t = uploadTpl(m, 'Risalah', customTemplate()).data;
  assert.equal(t.template.mappingSource, 'ai');
  // Outline yang dikirim ke AI memuat ID blok, tabel per baris/sel, dan judul bagian.
  const prompt = m.state.gemini.templatePrompts[0];
  assert.match(prompt, /B7 TABEL 2 baris/);
  assert.match(prompt, /r0: c0 "Rencana Tindak" \| c1 "Pelaksana"/);
  assert.match(prompt, /B5 PARAGRAF \[tebal\] "Hasil Kesepakatan"/);
  const detail = m.call('templates.detail', { id: t.template.id }, m.adminToken).data.template;
  assert.ok(detail.mappingSummary.some((l) => /Tabel "Rencana Tindak \| Pelaksana \| Tenggat \| Keterangan" diisi Action items/.test(l)), detail.mappingSummary.join('\n'));
  assert.ok(detail.mappingSummary.some((l) => /Bagian "Hasil Kesepakatan" diisi Key Decisions/.test(l)));
  assert.ok(detail.mappingSummary.some((l) => /Pembahasan/.test(l) && /ditambahkan di akhir/.test(l)), 'bagian tanpa tempat dijelaskan');

  const mt = upload(m, u.token, 'Rapat AI');
  drain(m);
  const e = exportMom(m, u.token, mt.id, t.template.id);
  const all = texts(e.xml);
  assert.ok(all.includes('Hari/Tanggal : 7 Desember 2026') && all.includes('Lokasi rapat : Ruang rapat lantai 2'), all.slice(0, 300));
  assert.ok(all.includes('RISALAH RAPAT KOORDINASI'), 'judul statis template tidak diubah');
  assert.ok(all.includes('Rapat membahas jadwal distribusi.') && !all.includes('Paragraf ringkasan contoh'));
  assert.ok(all.includes('Tambah armada: Menambah satu armada mulai minggu depan') && !all.includes('Kesepakatan contoh'));
  // Tabel action item: satu baris per tugas, kolom sesuai makna, PIC/tenggat kosong ditandai.
  const rows = e.xml.match(/<w:tr[\s>][\s\S]*?<\/w:tr>/g);
  assert.equal(rows.length, 3);
  assert.equal(texts(rows[1]), 'Siapkan kontrak sewa armadaBudi15 Desember 2026Kontrak siap ditandatangani');
  assert.equal(texts(rows[2]), 'Kirim jadwal baru ke cabangBelum ditentukanPerlu dikonfirmasi-');
  assert.ok(all.includes('Biaya sewa armada belum disebutkan') && !all.includes('Isu contoh'));
  // Isi tanpa tempat di template tetap ada (ditambahkan di akhir), tidak ada yang hilang.
  assert.ok(all.includes('Jadwal distribusi Desember') && all.includes('Rapat berikutnya membahas evaluasi rute timur.'));
  assert.ok(all.indexOf('Pembahasan') > all.indexOf('Isu Terbuka'));
  assert.deepEqual(plain(e.data.appended).sort(), ['activities', 'followUps']);
  // Entri tidak valid (B99, tabel di paragraf, bagian di tabel) dibuang, tidak merusak dokumen.
  assert.ok(!all.includes('undefined'));
  assert.equal(xmlOf(customTemplate()).match(/<w:tbl>/g).length, e.xml.match(/<w:tbl>/g).length);
});

test('AI gagal atau tidak aktif: pola struktur dipakai, alasannya tercatat; analisis ulang', () => {
  const m = boot();
  m.state.gemini.failures.push({ match: ':generateContent', code: 400, message: 'schema rejected' });
  const gti = fs.readFileSync(path.join(__dirname, 'fixtures', 'template-word.docx'));
  const t = uploadTpl(m, 'Risalah', customTemplate()).data;
  assert.equal(t.template.mappingSource, 'heuristic', 'cadangan pola struktur');
  assert.match(t.analysis.aiError, /menolak/);
  m.state.gemini.templatePlan = customPlan;
  const again = m.call('templates.analyze', { id: t.template.id }, m.adminToken).data;
  assert.equal(again.template.mappingSource, 'ai');
  delete m.state.properties.GEMINI_API_KEY;
  const noAi = m.call('templates.analyze', { id: t.template.id }, m.adminToken).data;
  assert.equal(noAi.analysis.source, 'heuristic');
  assert.match(noAi.analysis.aiError, /belum diaktifkan/);
  assert.ok(gti.length > 0);
});

test('ganti file template: file lama tetap di Drive, analisis ulang otomatis, nama unik di antara yang belum dihapus', () => {
  const m = boot();
  const t = uploadTpl(m, 'Standar', fixture('template-polos.docx')).data.template;
  const oldId = m.sheetObjects('Templates')[0].docxFileId;
  const res = m.call('templates.replaceFile', { id: t.id, fileName: 'baru.docx', data: fixture('template-word.docx').toString('base64') }, m.adminToken);
  assert.equal(res.ok, true, JSON.stringify(res.error));
  assert.equal(res.data.template.mappingSource, 'placeholder');
  assert.equal(res.data.template.docxFileName, 'baru.docx');
  assert.ok(m.state.files.get(oldId) && !m.state.files.get(oldId).trashed, 'file lama tidak dihapus');
  assert.equal(m.call('templates.replaceFile', { id: t.id, fileName: 'x.docx', data: Buffer.from('rusak').toString('base64') }, m.adminToken).error.code, 'template_invalid');
  m.call('templates.remove', { id: t.id }, m.adminToken);
  assert.equal(uploadTpl(m, 'Standar', fixture('template-polos.docx')).ok, true, 'nama template yang sudah dihapus boleh dipakai lagi');
});

test('meeting lama (sebelum fitur ini) tetap bisa diakses dan diekspor; template lama tanpa analisis dianalisis saat dipakai', () => {
  const m = boot();
  const u = user(m, 'vera');
  const mt = upload(m, u.token, 'Rapat Lama');
  drain(m);
  // Simulasikan baris template versi lama: aktif tanpa kolom default/pemetaan.
  const up = uploadTpl(m, 'Lama', fixture('template-word.docx')).data.template;
  const sheet = m.sheet('Templates');
  const hdr = sheet.rows[0];
  const row = sheet.rows.find((x) => String(x[0]).replace(/^'/, '') === up.id);
  for (const col of ['isDefault', 'mappingFileId', 'mappingSource', 'mappingSummary', 'analyzedAt']) row[hdr.indexOf(col)] = '';
  assert.equal(m.call('templates.options', { meetingId: mt.id }, u.token).data.selectedId, up.id, 'template aktif lama menjadi default');
  const e = exportMom(m, u.token, mt.id, '');
  assert.equal(e.ok, true, JSON.stringify(e.error));
  assert.ok(e.xml.includes('Rapat Lama'));
  assert.equal(m.sheetObjects('Templates')[0].mappingSource, 'placeholder', 'dianalisis saat pertama dipakai');
});

test('analyzeAllTemplates dari editor: semua template dianalisis ulang, yang dihapus dilewati', () => {
  const m = boot();
  m.state.gemini.templatePlan = customPlan;
  uploadTpl(m, 'Satu', customTemplate());
  const t2 = uploadTpl(m, 'Dua', fixture('template-word.docx')).data.template;
  const t3 = uploadTpl(m, 'Tiga', fixture('template-polos.docx')).data.template;
  m.call('templates.remove', { id: t3.id }, m.adminToken);
  const r = plain(m.gas.analyzeAllTemplates());
  assert.deepEqual(r.map((x) => [x.name, x.source]), [['Satu', 'ai'], ['Dua', 'placeholder']]);
  assert.ok(t2);
});
