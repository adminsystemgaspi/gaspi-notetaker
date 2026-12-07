'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('crypto');
const { createMock, toBuffer } = require('./helpers/gas-mock');

const ADMIN_PASSWORD = 'KuatSekali2026x';

// Objek dari sandbox vm punya prototype realm lain; ubah ke objek biasa sebelum deepEqual.
const plain = (v) => JSON.parse(JSON.stringify(v));

/** Aplikasi yang sudah di-setup dengan satu Superadmin. */
function bootApp(options) {
  const m = createMock(options);
  m.gas.setup();
  m.state.properties.BOOTSTRAP_SUPERADMIN_USERNAME = 'admin';
  m.state.properties.BOOTSTRAP_SUPERADMIN_PASSWORD = ADMIN_PASSWORD;
  m.state.properties.BOOTSTRAP_SUPERADMIN_FULL_NAME = 'Admin Gaspi';
  assert.equal(m.gas.createFirstSuperadmin().ok, true);
  const login = m.call('auth.login', { username: 'admin', password: ADMIN_PASSWORD });
  assert.equal(login.ok, true, JSON.stringify(login));
  m.adminToken = login.data.token;
  return m;
}

/** Buat user, ganti kata sandi sementara, kembalikan token aktif. */
function createActiveUser(m, username, password = 'PasswordBaru123') {
  const created = m.call('users.create', { username, fullName: 'Nama ' + username, jobTitle: 'Staf' }, m.adminToken);
  assert.equal(created.ok, true, JSON.stringify(created));
  const temp = created.data.temporaryPassword;
  const login = m.call('auth.login', { username, password: temp });
  assert.equal(login.ok, true);
  const changed = m.call('auth.changePassword', { currentPassword: temp, newPassword: password }, login.data.token);
  assert.equal(changed.ok, true, JSON.stringify(changed));
  return { id: created.data.user.id, token: changed.data.token, password };
}

/** Upload rekaman lewat alur chunk yang sama dengan frontend. */
function uploadMeeting(m, token, title, sizeBytes = 600 * 1024) {
  const data = crypto.randomBytes(sizeBytes);
  const start = m.call('meetings.startUpload', { title, meetingDate: '2026-12-07', fileName: 'rapat.m4a', mimeType: 'audio/mp4', sizeBytes }, token);
  assert.equal(start.ok, true, JSON.stringify(start));
  const chunk = 256 * 1024; // kelipatan 256 KiB seperti aturan Drive
  let last;
  for (let offset = 0; offset < sizeBytes; offset += chunk) {
    last = m.call('meetings.uploadChunk', { uploadId: start.data.uploadId, offset, data: data.subarray(offset, offset + chunk).toString('base64') }, token);
    assert.equal(last.ok, true, JSON.stringify(last));
  }
  assert.equal(last.data.done, true);
  return { meeting: last.data.meeting, bytes: data };
}

test('setup idempoten: sheet, header, folder, pengaturan tidak terduplikasi', () => {
  const m = createMock();
  const first = m.gas.setup();
  const foldersAfterFirst = m.state.folders.size;
  const second = m.gas.setup();
  assert.equal(second.spreadsheetCreated, false);
  assert.deepEqual(plain(second.createdSheets), []);
  assert.deepEqual(plain(second.addedSettings), []);
  assert.equal(m.state.folders.size, foldersAfterFirst);
  assert.equal(first.createdSheets.length, 6);
  for (const [name, cols] of Object.entries(m.gas.Config_.SHEETS)) {
    assert.deepEqual(plain(m.sheet(name).rows[0].slice(0, cols.length)), plain(cols), name);
  }
  const folderNames = [...m.state.folders.values()].map((f) => f.name).sort();
  assert.deepEqual(plain(folderNames), ['Gaspi AI Meeting Note Taker', 'Generated MoM', 'Recordings', 'System Backups', 'Templates', 'Transcripts'].sort());
  for (const key of ['SPREADSHEET_ID', 'ROOT_FOLDER_ID', 'RECORDINGS_FOLDER_ID', 'TRANSCRIPTS_FOLDER_ID', 'TEMPLATES_FOLDER_ID', 'GENERATED_MOM_FOLDER_ID', 'BACKUPS_FOLDER_ID', 'WORKER_API_KEY']) {
    assert.ok(m.state.properties[key], key);
  }
  assert.equal(m.sheetObjects('SystemSettings').length, m.gas.Config_.DEFAULT_SETTINGS.length);
  // Spreadsheet berada di dalam folder utama.
  assert.equal(m.state.files.get(m.state.properties.SPREADSHEET_ID).parentId, m.state.properties.ROOT_FOLDER_ID);
});

test('setup menambah kolom baru di kanan tanpa mengubah kolom lama, dan menolak header yang berbeda', () => {
  const m = createMock();
  m.gas.setup();
  const users = m.sheet('Users');
  users.rows[0] = users.rows[0].slice(0, 5); // simulasi skema lama
  m.gas.setup();
  assert.deepEqual(plain(users.rows[0]), plain(m.gas.Config_.SHEETS.Users));
  users.rows[0][1] = 'namaPengguna';
  assert.throws(() => m.gas.setup(), /Header sheet Users/);
});

test('PBKDF2 sama dengan implementasi standar Node.js', () => {
  const m = createMock();
  const salt = crypto.randomBytes(16);
  const ours = m.gas.Password_._pbkdf2(Array.from(Buffer.from('kata sandi ü 123')), Array.from(salt).map((b) => (b > 127 ? b - 256 : b)), 1500);
  const ref = crypto.pbkdf2Sync('kata sandi ü 123', salt, 1500, 32, 'sha256');
  assert.equal(toBuffer(ours).toString('hex'), ref.toString('hex'));
});

test('hash kata sandi memakai salt unik dan tidak menyimpan teks asli', () => {
  const m = createMock();
  const a = m.gas.Password_.hash('SamaSaja123');
  const b = m.gas.Password_.hash('SamaSaja123');
  assert.notEqual(a, b);
  assert.ok(!a.includes('SamaSaja123'));
  assert.match(a, /^pbkdf2_sha256\$2000\$[0-9a-f]{32}\$[0-9a-f]{64}$/);
  assert.equal(m.gas.Password_.verify(a, 'SamaSaja123'), true);
  assert.equal(m.gas.Password_.verify(a, 'samasaja123'), false);
});

test('Superadmin pertama: butuh Script Properties, kata sandi dihapus, tidak bisa dibuat dua kali', () => {
  const m = createMock();
  m.gas.setup();
  assert.equal(m.call('app.config').data.ready, false);
  assert.equal(m.gas.createFirstSuperadmin().ok, false);
  m.state.properties.BOOTSTRAP_SUPERADMIN_USERNAME = 'admin';
  m.state.properties.BOOTSTRAP_SUPERADMIN_PASSWORD = 'pendek';
  assert.match(m.gas.createFirstSuperadmin().message, /minimal 10/);
  assert.equal(m.state.properties.BOOTSTRAP_SUPERADMIN_PASSWORD, undefined, 'kata sandi lemah pun harus dihapus');
  m.state.properties.BOOTSTRAP_SUPERADMIN_PASSWORD = ADMIN_PASSWORD;
  assert.equal(m.gas.createFirstSuperadmin().ok, true);
  assert.equal(m.state.properties.BOOTSTRAP_SUPERADMIN_PASSWORD, undefined);
  m.state.properties.BOOTSTRAP_SUPERADMIN_PASSWORD = 'LainLagi12345';
  assert.equal(m.gas.createFirstSuperadmin().ok, false);
  assert.equal(m.sheetObjects('Users').length, 1);
  assert.equal(m.call('app.config').data.ready, true);
});

test('login: berhasil, gagal, username tidak peka huruf besar, respons tidak membocorkan hash', () => {
  const m = bootApp();
  const ok = m.call('auth.login', { username: '  ADMIN ', password: ADMIN_PASSWORD });
  assert.equal(ok.ok, true);
  assert.equal(ok.data.token.length, 64);
  assert.equal(ok.data.user.passwordHash, undefined);
  assert.equal(m.call('auth.login', { username: 'admin', password: 'salah' }).error.code, 'invalid_credentials');
  assert.equal(m.call('auth.login', { username: 'tidakada', password: 'salah' }).error.code, 'invalid_credentials');
  assert.equal(m.call('auth.login', {}).error.code, 'validation_error');
});

test('login dibatasi setelah 5 kali gagal dan dibuka lagi setelah 15 menit', () => {
  const m = bootApp();
  for (let i = 0; i < 5; i++) assert.equal(m.call('auth.login', { username: 'admin', password: 'salah' }).error.code, 'invalid_credentials');
  const blocked = m.call('auth.login', { username: 'admin', password: ADMIN_PASSWORD });
  assert.equal(blocked.error.code, 'too_many_attempts');
  m.clock.offsetMs += 16 * 60000;
  assert.equal(m.call('auth.login', { username: 'admin', password: ADMIN_PASSWORD }).ok, true);
});

test('sesi: tanpa token ditolak, logout mencabut token, idle dan batas absolut berlaku', () => {
  const m = bootApp();
  assert.equal(m.call('dashboard.get', {}).error.code, 'unauthenticated');
  assert.equal(m.call('dashboard.get', {}, 'x'.repeat(64)).error.code, 'unauthenticated');

  const t1 = m.call('auth.login', { username: 'admin', password: ADMIN_PASSWORD }).data.token;
  assert.equal(m.call('auth.logout', {}, t1).ok, true);
  assert.equal(m.call('dashboard.get', {}, t1).error.code, 'unauthenticated');

  const t2 = m.call('auth.login', { username: 'admin', password: ADMIN_PASSWORD }).data.token;
  m.clock.offsetMs += 61 * 60000; // idle > 60 menit
  assert.equal(m.call('dashboard.get', {}, t2).error.code, 'unauthenticated');

  const t3 = m.call('auth.login', { username: 'admin', password: ADMIN_PASSWORD }).data.token;
  for (let i = 0; i < 9; i++) { // aktif terus tiap 55 menit selama > 8 jam
    m.clock.offsetMs += 55 * 60000;
    const r = m.call('dashboard.get', {}, t3);
    if (i < 8) assert.equal(r.ok, true, 'jam ke-' + i);
    else assert.equal(r.error.code, 'unauthenticated');
  }
});

test('akun baru wajib ganti kata sandi sementara sebelum memakai aplikasi', () => {
  const m = bootApp();
  const created = m.call('users.create', { username: 'budi', fullName: 'Budi', jobTitle: 'Staf' }, m.adminToken);
  assert.equal(created.ok, true);
  assert.match(created.data.temporaryPassword, /^[A-Za-z2-9]{4}-[A-Za-z2-9]{4}-[A-Za-z2-9]{4}$/);
  const temp = created.data.temporaryPassword;
  const login = m.call('auth.login', { username: 'budi', password: temp });
  assert.equal(login.data.user.mustChangePassword, true);
  const token = login.data.token;
  assert.equal(m.call('meetings.list', {}, token).error.code, 'password_change_required');
  assert.equal(m.call('auth.me', {}, token).ok, true);
  assert.equal(m.call('auth.changePassword', { currentPassword: 'salah', newPassword: 'BaruKuat12345' }, token).error.code, 'wrong_current_password');
  assert.equal(m.call('auth.changePassword', { currentPassword: temp, newPassword: 'pendek' }, token).error.code, 'weak_password');
  assert.equal(m.call('auth.changePassword', { currentPassword: temp, newPassword: 'budi12345678' }, token).error.code, 'weak_password');
  const changed = m.call('auth.changePassword', { currentPassword: temp, newPassword: 'BaruKuat12345' }, token);
  assert.equal(changed.ok, true);
  assert.equal(m.call('meetings.list', {}, token).error.code, 'unauthenticated', 'token lama gugur');
  assert.equal(m.call('meetings.list', {}, changed.data.token).ok, true);
  assert.equal(m.call('auth.login', { username: 'budi', password: temp }).error.code, 'invalid_credentials');
});

test('role: User tidak dapat memakai fitur Superadmin walau memanggil API langsung', () => {
  const m = bootApp();
  const user = createActiveUser(m, 'citra');
  for (const action of ['users.list', 'users.create', 'users.update', 'users.resetPassword', 'templates.list', 'templates.upload', 'templates.setActive', 'logs.list', 'settings.list', 'settings.update']) {
    assert.equal(m.call(action, { id: user.id, username: 'x' }, user.token).error.code, 'forbidden', action);
  }
  assert.equal(m.call('tidak.ada', {}, user.token).error.code, 'unknown_action');
  assert.equal(m.call('__proto__', {}, user.token).error.code, 'unknown_action');
});

test('batas maksimal 10 akun termasuk Superadmin', () => {
  const m = bootApp();
  for (let i = 1; i <= 9; i++) assert.equal(m.call('users.create', { username: 'user' + i, fullName: 'User ' + i }, m.adminToken).ok, true);
  const over = m.call('users.create', { username: 'user10', fullName: 'User 10' }, m.adminToken);
  assert.equal(over.error.code, 'account_limit_reached');
  assert.equal(m.sheetObjects('Users').length, 10);
  assert.equal(m.call('users.list', {}, m.adminToken).data.total, 10);
});

test('validasi akun: username unik dan formatnya, nama wajib', () => {
  const m = bootApp();
  assert.equal(m.call('users.create', { username: 'Dewi', fullName: 'Dewi' }, m.adminToken).ok, true);
  assert.equal(m.call('users.create', { username: 'dewi', fullName: 'Dewi 2' }, m.adminToken).error.code, 'username_taken');
  assert.equal(m.call('users.create', { username: 'a b', fullName: 'X' }, m.adminToken).error.code, 'validation_error');
  assert.equal(m.call('users.create', { username: 'eko', fullName: '  ' }, m.adminToken).error.code, 'validation_error');
});

test('nonaktifkan akun mengakhiri sesinya; reset kata sandi mengakhiri sesi dan memaksa ganti', () => {
  const m = bootApp();
  const user = createActiveUser(m, 'fajar');
  assert.equal(m.call('users.update', { id: user.id, status: 'inactive' }, m.adminToken).ok, true);
  assert.equal(m.call('dashboard.get', {}, user.token).error.code, 'unauthenticated');
  assert.equal(m.call('auth.login', { username: 'fajar', password: user.password }).error.code, 'account_inactive');
  assert.equal(m.call('users.update', { id: user.id, status: 'active' }, m.adminToken).ok, true);
  const t = m.call('auth.login', { username: 'fajar', password: user.password }).data.token;
  const reset = m.call('users.resetPassword', { id: user.id }, m.adminToken);
  assert.equal(reset.ok, true);
  assert.equal(m.call('dashboard.get', {}, t).error.code, 'unauthenticated');
  const relog = m.call('auth.login', { username: 'fajar', password: reset.data.temporaryPassword });
  assert.equal(relog.data.user.mustChangePassword, true);
});

test('Superadmin tidak dapat menonaktifkan atau me-reset akunnya sendiri lewat manajemen akun', () => {
  const m = bootApp();
  const me = m.call('auth.me', {}, m.adminToken).data.user;
  assert.equal(m.call('users.update', { id: me.id, status: 'inactive' }, m.adminToken).error.code, 'forbidden');
  assert.equal(m.call('users.resetPassword', { id: me.id }, m.adminToken).error.code, 'forbidden');
});

test('ubah nama dan jabatan tercatat di log', () => {
  const m = bootApp();
  const user = createActiveUser(m, 'gita');
  const r = m.call('users.update', { id: user.id, fullName: 'Gita Lestari', jobTitle: 'Sekretaris' }, m.adminToken);
  assert.equal(r.data.user.fullName, 'Gita Lestari');
  const log = m.sheetObjects('ActivityLogs').find((l) => l.action === 'user.updated');
  assert.deepEqual(plain(JSON.parse(log.details).fields), ['fullName', 'jobTitle']);
});

test('input diawali "=" tidak menjadi formula di Sheets (formula injection)', () => {
  const m = bootApp();
  const name = '=IMPORTXML("http://evil.test","//a")';
  const created = m.call('users.create', { username: 'hana', fullName: name }, m.adminToken);
  assert.equal(created.ok, true);
  const cellValues = m.sheet('Users').rows.flat();
  assert.ok(!cellValues.some((v) => v && v.formula), 'tidak boleh ada sel formula');
  const listed = m.call('users.list', {}, m.adminToken).data.items.find((u) => u.username === 'hana');
  assert.equal(listed.fullName, name);
  const apostrophe = m.call('users.update', { id: listed.id, fullName: "'Hana" }, m.adminToken);
  assert.equal(apostrophe.data.user.fullName, "'Hana");
});

test('upload rekaman bertahap: file masuk folder Recordings, meeting dan antrean tercatat', () => {
  const m = bootApp();
  const user = createActiveUser(m, 'indra');
  const { meeting, bytes } = uploadMeeting(m, user.token, 'Rapat Mingguan');
  assert.match(meeting.id, /^MTG-\d{8}-[0-9A-F]{6}$/);
  assert.equal(meeting.status, 'queued');
  assert.equal(meeting.ownerName, 'Nama indra');
  const row = m.sheetObjects('Meetings')[0];
  const file = m.state.files.get(row.recordingFileId);
  assert.equal(file.parentId, m.state.properties.RECORDINGS_FOLDER_ID);
  assert.equal(toBuffer(file.blob._bytes).equals(bytes), true);
  const q = m.sheetObjects('ProcessingQueue')[0];
  assert.equal(q.meetingId, meeting.id);
  assert.equal(q.status, 'pending');
  assert.ok(m.sheetObjects('ActivityLogs').some((l) => l.action === 'meeting.uploaded' && l.targetId === meeting.id));
});

test('upload menolak format, ukuran, urutan chunk yang salah, dan sesi upload milik orang lain', () => {
  const m = bootApp();
  const a = createActiveUser(m, 'joko');
  const b = createActiveUser(m, 'kiki');
  const base = { title: 'X', meetingDate: '2026-12-07', fileName: 'a.m4a', mimeType: 'audio/mp4', sizeBytes: 1000 };
  assert.equal(m.call('meetings.startUpload', { ...base, fileName: 'a.exe' }, a.token).error.code, 'validation_error');
  assert.equal(m.call('meetings.startUpload', { ...base, sizeBytes: 501 * 1048576 }, a.token).error.code, 'validation_error');
  assert.equal(m.call('meetings.startUpload', { ...base, meetingDate: '2026-02-30' }, a.token).error.code, 'validation_error');
  assert.equal(m.call('meetings.startUpload', { ...base, title: '' }, a.token).error.code, 'validation_error');
  const start = m.call('meetings.startUpload', base, a.token);
  const chunk = crypto.randomBytes(1000).toString('base64');
  assert.equal(m.call('meetings.uploadChunk', { uploadId: start.data.uploadId, offset: 10, data: chunk }, a.token).error.code, 'upload_out_of_order');
  assert.equal(m.call('meetings.uploadChunk', { uploadId: start.data.uploadId, offset: 0, data: chunk }, b.token).error.code, 'upload_expired');
  assert.equal(m.call('meetings.uploadChunk', { uploadId: start.data.uploadId, offset: 0, data: chunk }, a.token).data.done, true);
});

test('kepemilikan: User hanya melihat meeting miliknya, Superadmin melihat semua', () => {
  const m = bootApp();
  const a = createActiveUser(m, 'lina');
  const b = createActiveUser(m, 'maya');
  const ma = uploadMeeting(m, a.token, 'Rapat Lina').meeting;
  uploadMeeting(m, b.token, 'Rapat Maya');
  assert.deepEqual(m.call('meetings.list', {}, a.token).data.items.map((x) => x.title), ['Rapat Lina']);
  assert.equal(m.call('meetings.list', {}, m.adminToken).data.total, 2);
  assert.equal(m.call('meetings.get', { id: ma.id }, b.token).error.code, 'not_found');
  assert.equal(m.call('meetings.download', { meetingId: ma.id, kind: 'transcript' }, b.token).error.code, 'not_found');
  assert.equal(m.call('meetings.get', { id: ma.id }, a.token).data.title, 'Rapat Lina');
  assert.equal(m.call('meetings.get', { id: ma.id }, m.adminToken).data.title, 'Rapat Lina');
  assert.equal(m.call('dashboard.get', {}, a.token).data.stats.total, 1);
  assert.equal(m.call('dashboard.get', {}, m.adminToken).data.stats.total, 2);
});

test('AI Worker: API key wajib, heartbeat mengubah status, alur antrean sampai selesai', () => {
  const m = bootApp();
  const user = createActiveUser(m, 'nina');
  const { meeting, bytes } = uploadMeeting(m, user.token, 'Rapat Nina', 300 * 1024);
  const key = m.state.properties.WORKER_API_KEY;

  assert.equal(m.gas.Worker_.status().state, 'never');
  assert.equal(m.workerPost({ apiKey: 'salah', action: 'heartbeat', workerId: 'pc1' }).error.code, 'unauthorized');
  assert.equal(m.gas.Worker_.status().state, 'never', 'request gagal tidak boleh dihitung heartbeat');
  assert.equal(m.workerPost({ apiKey: key, action: 'heartbeat', workerId: 'pc1', version: '0.1' }).ok, true);
  assert.equal(m.gas.Worker_.status().state, 'online');
  m.clock.offsetMs += 6 * 60000;
  assert.equal(m.gas.Worker_.status().state, 'offline');

  const claim = m.workerPost({ apiKey: key, action: 'claim', workerId: 'pc1' });
  assert.equal(claim.data.job.meetingId, meeting.id);
  assert.equal(m.workerPost({ apiKey: key, action: 'claim', workerId: 'pc1' }).data.job, null);
  const queueId = claim.data.job.queueId;
  assert.equal(m.call('meetings.get', { id: meeting.id }, user.token).data.status, 'preprocessing');

  // Unduh rekaman bertahap
  const parts = [];
  for (let off = 0; off < bytes.length; off += 100 * 1024) {
    const r = m.workerPost({ apiKey: key, action: 'getRecordingChunk', workerId: 'pc1', queueId, offset: off, length: 100 * 1024 });
    parts.push(Buffer.from(r.data.data, 'base64'));
  }
  assert.equal(Buffer.concat(parts).equals(bytes), true);
  assert.equal(m.workerPost({ apiKey: key, action: 'updateStatus', workerId: 'pc-lain', queueId, status: 'transcribing' }).error.code, 'conflict');
  assert.equal(m.workerPost({ apiKey: key, action: 'updateStatus', workerId: 'pc1', queueId, status: 'completed' }).error.code, 'validation_error');
  assert.equal(m.workerPost({ apiKey: key, action: 'updateStatus', workerId: 'pc1', queueId, status: 'transcribing' }).ok, true);
  assert.equal(m.call('meetings.list', { statusGroup: 'active' }, user.token).data.items[0].status, 'transcribing');

  const transcript = Buffer.from('SPEAKER_00: Selamat pagi.');
  assert.equal(m.workerPost({ apiKey: key, action: 'uploadResult', workerId: 'pc1', queueId, kind: 'transcript', fileName: 'rapat.txt', data: transcript.toString('base64') }).ok, true);
  const dl = m.call('meetings.download', { meetingId: meeting.id, kind: 'transcript' }, user.token);
  assert.equal(Buffer.from(dl.data.base64, 'base64').toString(), transcript.toString());
  const tFile = m.state.files.get(m.sheetObjects('Meetings')[0].transcriptFileId);
  assert.equal(tFile.parentId, m.state.properties.TRANSCRIPTS_FOLDER_ID);
  assert.equal(m.call('meetings.download', { meetingId: meeting.id, kind: 'mom' }, user.token).error.code, 'not_found');

  assert.equal(m.workerPost({ apiKey: key, action: 'complete', workerId: 'pc1', queueId }).data.status, 'completed');
  const stats = m.call('dashboard.get', {}, user.token).data.stats;
  assert.deepEqual(plain(stats), { total: 1, completed: 1, inProgress: 0, failed: 0 });
  assert.equal(m.workerPost({ apiKey: key, action: 'updateStatus', workerId: 'pc1', queueId, status: 'transcribing' }).error.code, 'conflict');
  // Isi transkrip tidak boleh masuk log.
  assert.ok(!JSON.stringify(m.sheet('ActivityLogs').rows).includes('Selamat pagi'));
});

test('AI Worker: kegagalan proses tercatat sebagai meeting gagal', () => {
  const m = bootApp();
  const user = createActiveUser(m, 'oki');
  uploadMeeting(m, user.token, 'Rapat Oki', 1024);
  const key = m.state.properties.WORKER_API_KEY;
  const queueId = m.workerPost({ apiKey: key, action: 'claim', workerId: 'pc1' }).data.job.queueId;
  m.workerPost({ apiKey: key, action: 'fail', workerId: 'pc1', queueId, errorMessage: 'Audio tidak dapat dibaca' });
  const d = m.call('dashboard.get', {}, user.token).data;
  assert.equal(d.stats.failed, 1);
  assert.equal(m.call('meetings.get', { id: d.recent[0].id }, user.token).data.errorMessage, 'Audio tidak dapat dibaca');
  assert.equal(m.workerPost({ apiKey: key, action: 'hapusSemua', workerId: 'pc1' }).error.code, 'unknown_action');
  assert.equal(m.gas.doPost({ postData: { contents: '{bukan json' } }).getContent().includes('invalid_json'), true);
});

test('template: upload DOCX, validasi isi file, satu template aktif, logo', () => {
  const m = bootApp();
  const docx = Buffer.concat([Buffer.from([0x50, 0x4b, 0x03, 0x04]), crypto.randomBytes(500)]);
  const up = (name) => m.call('templates.upload', { name, description: '', documentTitle: 'Notulen Rapat', fileName: name + '.docx', data: docx.toString('base64') }, m.adminToken);
  const t1 = up('Standar').data.template;
  const t2 = up('Direksi').data.template;
  assert.equal(up('standar').error.code, 'name_taken');
  assert.equal(m.call('templates.upload', { name: 'Palsu', fileName: 'x.docx', data: Buffer.from('bukan docx').toString('base64') }, m.adminToken).error.code, 'validation_error');
  assert.equal(m.call('templates.upload', { name: 'Pdf', fileName: 'x.pdf', data: docx.toString('base64') }, m.adminToken).error.code, 'validation_error');
  const stored = m.state.files.get(m.sheetObjects('Templates')[0].docxFileId);
  assert.equal(toBuffer(stored.blob._bytes).equals(docx), true, 'file DOCX disimpan apa adanya');
  assert.equal(stored.parentId, m.state.properties.TEMPLATES_FOLDER_ID);

  m.call('templates.setActive', { id: t1.id }, m.adminToken);
  let items = m.call('templates.setActive', { id: t2.id }, m.adminToken).data.items;
  assert.deepEqual(plain(items.filter((t) => t.isActive).map((t) => t.id)), [t2.id]);

  const png = Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47]), crypto.randomBytes(50)]);
  const logo = m.call('templates.uploadLogo', { id: t2.id, fileName: 'logo.png', data: png.toString('base64') }, m.adminToken);
  assert.equal(logo.data.template.hasLogo, true);
  assert.equal(m.call('templates.uploadLogo', { id: t2.id, fileName: 'logo.png', data: docx.toString('base64') }, m.adminToken).error.code, 'validation_error');
  const upd = m.call('templates.update', { id: t2.id, documentTitle: 'Risalah Rapat Direksi' }, m.adminToken);
  assert.equal(upd.data.template.documentTitle, 'Risalah Rapat Direksi');
  const actions = m.sheetObjects('ActivityLogs').map((l) => l.action);
  for (const a of ['template.uploaded', 'template.activated', 'template.logo_updated', 'template.updated']) assert.ok(actions.includes(a), a);
});

test('pengaturan: validasi rentang nilai, hanya kunci tertentu, perubahan tercatat', () => {
  const m = bootApp();
  assert.equal(m.call('settings.update', { key: 'max_upload_mb', value: '0' }, m.adminToken).error.code, 'validation_error');
  assert.equal(m.call('settings.update', { key: 'max_upload_mb', value: '12abc' }, m.adminToken).error.code, 'validation_error');
  assert.equal(m.call('settings.update', { key: 'worker_last_heartbeat_at', value: '1' }, m.adminToken).error.code, 'validation_error');
  assert.equal(m.call('settings.update', { key: 'recording_retention_days', value: '45' }, m.adminToken).ok, true);
  assert.equal(m.call('dashboard.get', {}, m.adminToken).data.retentionDays, 45);
  const log = m.sheetObjects('ActivityLogs').find((l) => l.action === 'settings.updated');
  assert.deepEqual(plain(JSON.parse(log.details)), { key: 'recording_retention_days', from: '30', to: '45' });
});

test('activity log: mencatat aktivitas utama, bisa difilter, tanpa kata sandi atau token', () => {
  const m = bootApp();
  const user = createActiveUser(m, 'putri', 'RahasiaKuat99');
  m.call('auth.login', { username: 'putri', password: 'salah' });
  m.call('auth.logout', {}, user.token);
  const rows = m.sheetObjects('ActivityLogs');
  const actions = rows.map((r) => r.action);
  for (const a of ['system.setup', 'system.superadmin_created', 'auth.login', 'auth.login_failed', 'auth.logout', 'auth.password_changed', 'user.created']) {
    assert.ok(actions.includes(a), a);
  }
  const raw = JSON.stringify(m.sheet('ActivityLogs').rows);
  for (const secret of [ADMIN_PASSWORD, 'RahasiaKuat99', m.adminToken, user.token, m.state.properties.WORKER_API_KEY]) {
    assert.ok(!raw.includes(secret), 'log memuat rahasia');
  }
  const auth = m.call('logs.list', { action: 'auth' }, m.adminToken).data;
  assert.ok(auth.items.every((i) => i.action.startsWith('auth.')));
  const failures = m.call('logs.list', { status: 'failure' }, m.adminToken).data;
  assert.ok(failures.total >= 1 && failures.items.every((i) => i.status === 'failure'));
  const today = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Jakarta' }).format(new Date());
  assert.equal(m.call('logs.list', { dateFrom: today, dateTo: today }, m.adminToken).data.total, rows.length);
  assert.equal(m.call('logs.list', { dateFrom: '2000-01-01', dateTo: '2000-01-02' }, m.adminToken).data.total, 0);
  // Terbaru lebih dulu
  const items = m.call('logs.list', {}, m.adminToken).data.items;
  assert.ok(items[0].timestamp >= items[items.length - 1].timestamp);
});

test('sanitasi log membuang kunci sensitif', () => {
  const m = createMock();
  const out = m.gas.Log_.sanitize({ password: 'x', nested: { apiToken: 'y', ok: 'z' }, transcriptText: 'a', note: 'b'.repeat(500) });
  assert.deepEqual(plain(Object.keys(out).sort()), ['nested', 'note']);
  assert.deepEqual(plain(out.nested), { ok: 'z' });
  assert.equal(out.note.length, 200);
});

test('error internal tidak membocorkan detail ke browser', () => {
  const m = bootApp();
  m.state.spreadsheets.get(m.state.properties.SPREADSHEET_ID).getSheetByName('Meetings').getLastRow = () => { throw new Error('rahasia internal /path'); };
  const r = m.call('meetings.list', {}, m.adminToken);
  assert.equal(r.error.code, 'internal_error');
  assert.ok(!JSON.stringify(r).includes('rahasia internal'));
});

test('doGet merender halaman dengan semua bagian client', () => {
  const m = createMock();
  const out = m.gas.doGet();
  const html = out.getContent();
  assert.equal(out.title, 'Gaspi AI Meeting Note Taker');
  assert.ok(!html.includes('<?'), 'semua include harus terproses');
  assert.ok(html.includes('id="preloader"'));
});

test('kode server tidak bergantung pada urutan file', () => {
  const m = bootApp({ reverseOrder: true });
  assert.equal(m.call('dashboard.get', {}, m.adminToken).ok, true);
});

test('data tetap utuh di baris yang tidak berformat teks (Sheets mengubah tanggal/angka/boolean)', () => {
  const m = bootApp();
  // Simulasikan baris di luar area yang sudah diformat "@" oleh setup (mis. setelah baris ke-1000).
  for (const name of ['Users', 'Meetings', 'ProcessingQueue', 'SystemSettings', 'Templates']) m.sheet(name).textUntilRow = 1;
  const user = createActiveUser(m, 'santi');
  const { meeting } = uploadMeeting(m, user.token, 'Rapat Tanggal');
  const detail = m.call('meetings.get', { id: meeting.id }, user.token).data;
  assert.equal(detail.meetingDate, '2026-12-07');
  assert.equal(detail.recordingSizeBytes, 600 * 1024);
  const me = m.call('auth.me', {}, user.token).data.user;
  assert.equal(me.mustChangePassword, false);
  assert.match(me.createdAt, /^\d{4}-\d{2}-\d{2}T/);
  // Setelah login ulang dan ganti status, sesi tetap valid (sessionVersion tetap cocok).
  assert.equal(m.call('dashboard.get', {}, user.token).ok, true);
  assert.equal(m.call('settings.update', { key: 'max_upload_mb', value: '300' }, m.adminToken).ok, true);
  assert.equal(m.call('dashboard.get', {}, m.adminToken).data.maxUploadMb, 300);
});

test('satu request tidak membaca sheet yang sama berulang kali', () => {
  const m = bootApp();
  const user = createActiveUser(m, 'tono');
  uploadMeeting(m, user.token, 'Rapat Cache', 1024);
  for (const k of Object.keys(m.state.reads)) delete m.state.reads[k];
  assert.equal(m.call('dashboard.get', {}, m.adminToken).ok, true);
  for (const [sheet, n] of Object.entries(m.state.reads)) assert.equal(n, 1, sheet + ' dibaca ' + n + ' kali');
});

test('perubahan dari request lain langsung terbaca di request berikutnya', () => {
  const m = bootApp();
  const user = createActiveUser(m, 'umar');
  assert.equal(m.call('dashboard.get', {}, user.token).ok, true);
  // Simulasi request lain (mis. Superadmin) menonaktifkan akun secara langsung di sheet.
  const row = m.sheet('Users').rows.findIndex((r) => r[1] === 'umar');
  m.sheet('Users').rows[row][6] = 'inactive';
  assert.equal(m.call('dashboard.get', {}, user.token).error.code, 'unauthenticated');
});

test('data lama yang sudah terlanjur diubah Sheets menjadi tanggal/boolean/angka tetap terbaca benar', () => {
  const m = bootApp();
  const user = createActiveUser(m, 'vina');
  const { meeting } = uploadMeeting(m, user.token, 'Rapat Lama', 1024);
  const sh = m.sheet('Meetings');
  const cols = m.gas.Config_.SHEETS.Meetings;
  const r = sh.rows.findIndex((x) => x[0] === meeting.id);
  sh.rows[r][cols.indexOf('meetingDate')] = new m.gas.Date('2026-11-30T00:00:00+07:00');
  sh.rows[r][cols.indexOf('recordingSizeBytes')] = 1024;
  const d = m.call('meetings.get', { id: meeting.id }, user.token).data;
  assert.equal(d.meetingDate, '2026-11-30');
  assert.equal(d.recordingSizeBytes, 1024);
  const users = m.sheet('Users');
  const ur = users.rows.findIndex((x) => x[1] === 'vina');
  users.rows[ur][m.gas.Config_.SHEETS.Users.indexOf('mustChangePassword')] = false;
  users.rows[ur][m.gas.Config_.SHEETS.Users.indexOf('sessionVersion')] = 2;
  assert.equal(m.call('dashboard.get', {}, user.token).ok, true);
});

test('hashing kata sandi tidak pernah berjalan saat script lock dipegang', () => {
  const m = bootApp();
  const original = m.gas.Password_.hash;
  let insideLock = 0;
  m.gas.Password_.hash = function (...a) { if (m.state.lock.held) insideLock++; return original.apply(this, a); };
  const user = createActiveUser(m, 'wawan');
  m.call('users.resetPassword', { id: user.id }, m.adminToken);
  m.state.properties.RESET_PASSWORD_USERNAME = 'wawan';
  m.state.properties.RESET_PASSWORD_NEW_PASSWORD = 'PulihkanAkun2026';
  assert.equal(m.gas.resetPasswordFromProperties().ok, true);
  assert.equal(m.state.properties.RESET_PASSWORD_NEW_PASSWORD, undefined);
  assert.equal(m.call('auth.login', { username: 'wawan', password: 'PulihkanAkun2026' }).ok, true);
  assert.equal(insideLock, 0);
});

test('doPost: API aplikasi lewat HTTP (untuk GitHub Pages) dan AI Worker dipisah berdasarkan isi body', () => {
  const m = bootApp();
  const post = (body) => JSON.parse(m.gas.doPost({ postData: { contents: JSON.stringify(body) } }).getContent());
  const login = post({ action: 'auth.login', payload: { username: 'admin', password: ADMIN_PASSWORD } });
  assert.equal(login.ok, true);
  assert.equal(post({ action: 'dashboard.get', token: login.data.token }).ok, true);
  assert.equal(post({ action: 'users.list' }).error.code, 'unauthenticated');
  assert.equal(post({ apiKey: m.state.properties.WORKER_API_KEY, action: 'heartbeat', workerId: 'pc1' }).ok, true);
  assert.equal(post({ apiKey: 'salah', action: 'heartbeat', workerId: 'pc1' }).error.code, 'unauthorized');
});

test('build GitHub Pages: tanpa scriptlet Apps Script, CSP membatasi koneksi ke API, tanpa secret', () => {
  const fs = require('fs');
  const os = require('os');
  const path = require('path');
  const { build } = require('../tools/build-web');
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'web-'));
  build('https://script.google.com/macros/s/ABC/exec', dir);
  const html = fs.readFileSync(path.join(dir, 'index.html'), 'utf8');
  assert.ok(!html.includes('<?'));
  assert.match(html, /connect-src https:\/\/script\.google\.com https:\/\/script\.googleusercontent\.com/);
  assert.ok(html.includes('<script src="config.js"></script>'));
  assert.ok(html.includes('id="preloader"'));
  assert.equal(fs.readFileSync(path.join(dir, 'config.js'), 'utf8'), 'window.GASPI_CONFIG = {"apiUrl":"https://script.google.com/macros/s/ABC/exec"};\n');
  assert.ok(!/AIza[0-9A-Za-z_-]{20,}/.test(html), 'tidak ada nilai API key Google di frontend');
  assert.ok(!/apiKey/.test(html), 'frontend tidak pernah mengirim apiKey worker');
  assert.throws(() => build('http://contoh.com/exec', dir), /https/);
  assert.throws(() => build('', dir), /GASPI_API_URL/);
});
