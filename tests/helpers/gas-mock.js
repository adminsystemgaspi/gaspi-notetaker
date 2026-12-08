'use strict';
/**
 * Tiruan (mock) layanan Google Apps Script di memori, untuk menguji kode server
 * secara lokal dengan Node.js. Tidak ikut di-push ke Apps Script (.claspignore).
 *
 * Perilaku yang ditiru sengaja mengikuti Apps Script asli pada hal yang penting:
 * - byte array bertanda (-128..127),
 * - Sheets menyembunyikan apostrof di awal teks dan memperlakukan "=..." sebagai formula,
 * - resumable upload Drive membalas 308 sampai potongan terakhir.
 */
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const zipLib = require('./zip');

const SRC = path.resolve(__dirname, '../../src');

function toSigned(buf) {
  return Array.from(buf, (b) => (b > 127 ? b - 256 : b));
}
function toBuffer(value) {
  if (typeof value === 'string') return Buffer.from(value, 'utf8');
  if (Buffer.isBuffer(value)) return value;
  return Buffer.from(value.map((b) => b & 0xff));
}

function createMock(options = {}) {
  let idSeq = 0;
  const nextId = (prefix) => `${prefix}_${(++idSeq).toString(36)}_${crypto.randomBytes(4).toString('hex')}`;
  const state = { triggers: [], gemini: null, reads: {}, lock: { held: false }, properties: {}, cache: new Map(), spreadsheets: new Map(), folders: new Map(), files: new Map(), uploads: new Map(), fetchLog: [], logs: [] };

  // ---------- Blob ----------
  function Blob(bytes, contentType, name) {
    this._bytes = toSigned(toBuffer(bytes || []));
    this._type = contentType || 'application/octet-stream';
    this._name = name || 'file';
  }
  Blob.prototype.getBytes = function () { return this._bytes.slice(); };
  Blob.prototype.getContentType = function () { return this._type; };
  Blob.prototype.getName = function () { return this._name; };
  Blob.prototype.setName = function (n) { this._name = n; return this; };
  Blob.prototype.getDataAsString = function () { return toBuffer(this._bytes).toString('utf8'); };

  // ---------- Drive ----------
  function makeIterator(items) {
    let i = 0;
    return { hasNext: () => i < items.length, next: () => items[i++] };
  }
  function File(name, blob, parentId) {
    this.id = nextId('file'); this.name = name; this.blob = blob; this.parentId = parentId; this.trashed = false;
    state.files.set(this.id, this);
  }
  File.prototype.getId = function () { return this.id; };
  File.prototype.getName = function () { return this.name; };
  File.prototype.getMimeType = function () { return this.blob ? this.blob._type : ''; };
  File.prototype.getSize = function () { return this.blob ? this.blob._bytes.length : 0; };
  File.prototype.getBlob = function () { return new Blob(this.blob._bytes, this.blob._type, this.name); };
  File.prototype.setTrashed = function (t) { this.trashed = !!t; return this; };
  File.prototype.isTrashed = function () { return this.trashed; };
  File.prototype.moveTo = function (folder) { this.parentId = folder.id; return this; };
  File.prototype.getUrl = function () { return 'https://drive.mock/file/' + this.id; };
  File.prototype.getSharingAccess = function () { return 'PRIVATE'; };
  File.prototype.setContent = function (s) { this.blob = new Blob(String(s), 'text/plain', this.name); return this; };

  function Folder(name, parentId) {
    this.id = nextId('folder'); this.name = name; this.parentId = parentId || null; this.trashed = false;
    state.folders.set(this.id, this);
  }
  Folder.prototype.getId = function () { return this.id; };
  Folder.prototype.getName = function () { return this.name; };
  Folder.prototype.getUrl = function () { return 'https://drive.mock/folder/' + this.id; };
  Folder.prototype.isTrashed = function () { return this.trashed; };
  Folder.prototype.setTrashed = function (t) { this.trashed = !!t; return this; };
  Folder.prototype.getSharingAccess = function () { return 'PRIVATE'; };
  Folder.prototype.createFolder = function (name) { return new Folder(name, this.id); };
  Folder.prototype.getFoldersByName = function (name) {
    return makeIterator([...state.folders.values()].filter((f) => f.parentId === this.id && f.name === name && !f.trashed));
  };
  Folder.prototype.createFile = function (blob) { return new File(blob.getName(), blob, this.id); };
  Folder.prototype.getFiles = function () {
    return makeIterator([...state.files.values()].filter((f) => f.parentId === this.id && !f.trashed));
  };

  const DriveApp = {
    Access: { PRIVATE: 'PRIVATE', ANYONE: 'ANYONE', ANYONE_WITH_LINK: 'ANYONE_WITH_LINK' },
    createFolder: (name) => new Folder(name, 'root'),
    getFolderById: (id) => { const f = state.folders.get(id); if (!f) throw new Error('No folder ' + id); return f; },
    getFileById: (id) => { const f = state.files.get(id); if (!f) throw new Error('No file ' + id); return f; }
  };

  // ---------- Sheets ----------
  // textUntilRow: baris terakhir yang diformat teks ("@"). Di luar itu, Sheets asli mengubah
  // teks seperti "2026-12-07", "true", atau "42" menjadi tanggal, boolean, atau angka.
  function Sheet(name) { this.name = name; this.rows = []; this.frozen = 0; this.textUntilRow = 0; }
  Sheet.prototype._store = function (v, rowIndex) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'string') {
      if (v.startsWith("'")) return v.slice(1); // apostrof disembunyikan, isi tetap teks
      if (v.startsWith('=')) return { formula: v }; // tanda formula injection
      if (rowIndex > this.textUntilRow) {
        if (/^\d{4}-\d{2}-\d{2}(T[\d:.]+Z)?$/.test(v)) return new (sandboxRef ? sandboxRef.Date : Date)(v.length === 10 ? v + 'T00:00:00+07:00' : v);
        if (/^(true|false)$/i.test(v)) return v.toLowerCase() === 'true';
        if (/^-?\d+(\.\d+)?$/.test(v) && !/^0\d/.test(v)) return Number(v);
      }
      return v;
    }
    return v;
  };
  Sheet.prototype._ensure = function (r, c) {
    while (this.rows.length < r) this.rows.push([]);
    const row = this.rows[r - 1];
    while (row.length < c) row.push('');
  };
  Sheet.prototype.getName = function () { return this.name; };
  Sheet.prototype.getLastRow = function () {
    for (let i = this.rows.length - 1; i >= 0; i--) if (this.rows[i].some((v) => v !== '')) return i + 1;
    return 0;
  };
  Sheet.prototype.getLastColumn = function () {
    let max = 0;
    this.rows.forEach((r) => { for (let i = r.length - 1; i >= 0; i--) if (r[i] !== '') { max = Math.max(max, i + 1); break; } });
    return max;
  };
  Sheet.prototype.getMaxRows = function () { return Math.max(1000, this.rows.length); };
  Sheet.prototype.setFrozenRows = function (n) { this.frozen = n; };
  Sheet.prototype.appendRow = function (values) {
    const r = this.getLastRow() + 1;
    this.getRange(r, 1, 1, values.length).setValues([values]);
    return this;
  };
  Sheet.prototype.deleteRow = function (r) { this.rows.splice(r - 1, 1); };
  Sheet.prototype.getRange = function (row, col, numRows = 1, numCols = 1) {
    const sheet = this;
    if (row < 1 || col < 1 || numRows < 1 || numCols < 1) throw new Error('Invalid range');
    return {
      getValues() {
        state.reads[sheet.name] = (state.reads[sheet.name] || 0) + 1;
        const out = [];
        for (let r = 0; r < numRows; r++) {
          const src = sheet.rows[row - 1 + r] || [];
          const line = [];
          for (let c = 0; c < numCols; c++) {
            const v = src[col - 1 + c];
            line.push(v === undefined ? '' : (v && v.formula ? '#FORMULA' : v));
          }
          out.push(line);
        }
        return out;
      },
      setValues(values) {
        if (values.length !== numRows || values.some((l) => l.length !== numCols)) throw new Error('Dimension mismatch');
        sheet._ensure(row + numRows - 1, col + numCols - 1);
        for (let r = 0; r < numRows; r++) for (let c = 0; c < numCols; c++) sheet.rows[row - 1 + r][col - 1 + c] = sheet._store(values[r][c], row + r);
        return this;
      },
      setNumberFormat(fmt) {
        if (fmt === '@') sheet.textUntilRow = Math.max(sheet.textUntilRow, row + numRows - 1);
        return this;
      }
    };
  };

  function Spreadsheet(name) {
    this.id = nextId('ss'); this.name = name; this.sheets = [new Sheet('Sheet1')];
    state.spreadsheets.set(this.id, this);
    const file = new File(name, new Blob([], 'application/vnd.google-apps.spreadsheet', name), 'root');
    state.files.delete(file.id); file.id = this.id; state.files.set(this.id, file);
  }
  Spreadsheet.prototype.getId = function () { return this.id; };
  Spreadsheet.prototype.getUrl = function () { return 'https://sheets.mock/' + this.id; };
  Spreadsheet.prototype.getSheets = function () { return this.sheets.slice(); };
  Spreadsheet.prototype.getSheetByName = function (n) { return this.sheets.find((s) => s.name === n) || null; };
  Spreadsheet.prototype.insertSheet = function (n) { const s = new Sheet(n); this.sheets.push(s); return s; };
  Spreadsheet.prototype.deleteSheet = function (s) { this.sheets = this.sheets.filter((x) => x !== s); };

  const SpreadsheetApp = {
    create: (name) => new Spreadsheet(name),
    openById: (id) => { const s = state.spreadsheets.get(id); if (!s) throw new Error('No spreadsheet ' + id); return s; },
    flush: () => {}
  };

  // ---------- Utilities ----------
  const Utilities = {
    DigestAlgorithm: { SHA_256: 'sha256' },
    Charset: { UTF_8: 'utf8' },
    computeDigest: (alg, value) => toSigned(crypto.createHash(alg).update(toBuffer(value)).digest()),
    computeHmacSha256Signature: (value, key) => toSigned(crypto.createHmac('sha256', toBuffer(key)).update(toBuffer(value)).digest()),
    getUuid: () => crypto.randomUUID(),
    base64Encode: (v) => toBuffer(v).toString('base64'),
    base64Decode: (s) => {
      if (!/^[A-Za-z0-9+/]*={0,2}$/.test(s)) throw new Error('Invalid base64');
      return toSigned(Buffer.from(s, 'base64'));
    },
    newBlob: (data, type, name) => new Blob(data, type, name),
    formatDate: (date, tz, fmt) => {
      const parts = new Intl.DateTimeFormat('en-GB', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }).formatToParts(date);
      const get = (t) => parts.find((p) => p.type === t).value;
      const map = { yyyy: get('year'), MM: get('month'), dd: get('day'), HH: get('hour'), mm: get('minute') };
      if (!['yyyyMMdd', 'dd/MM/yyyy', 'dd/MM/yyyy HH:mm'].includes(fmt)) throw new Error('Unsupported format in mock: ' + fmt);
      return fmt.replace(/yyyy|MM|dd|HH|mm/g, (k) => map[k]);
    },
    sleep: (ms) => { clock.offsetMs += ms; },
    zip: (blobs, name) => new Blob(zipLib.zip(blobs.map((b) => ({ name: b.getName(), data: toBuffer(b._bytes) }))), 'application/zip', name || 'archive.zip'),
    // Seperti Apps Script: hanya blob bertipe ZIP yang bisa di-unzip (file DOCX dari Drive ditolak).
    unzip: (blob) => {
      if (!/^application\/(x-)?zip$/.test(blob.getContentType ? blob.getContentType() : blob._type)) {
        throw new Error('Invalid argument: blob');
      }
      return zipLib.unzip(toBuffer(blob._bytes)).map((e) => new Blob(e.data, 'application/octet-stream', e.name));
    }
  };

  // ---------- Properties / Cache / Lock ----------
  const scriptProperties = {
    getProperty: (k) => (Object.prototype.hasOwnProperty.call(state.properties, k) ? state.properties[k] : null),
    setProperty: (k, v) => { state.properties[k] = String(v); return scriptProperties; },
    deleteProperty: (k) => { delete state.properties[k]; return scriptProperties; },
    getProperties: () => ({ ...state.properties })
  };
  const clock = { offsetMs: 0, now: () => Date.now() + clock.offsetMs };
  const scriptCache = {
    get(k) {
      const e = state.cache.get(k);
      if (!e) return null;
      if (clock.now() >= e.expiresAt) { state.cache.delete(k); return null; }
      return e.value;
    },
    put(k, v, ttl = 600) {
      if (ttl > 21600) throw new Error('Cache TTL max 21600');
      if (String(v).length > 100 * 1024) throw new Error('Cache value too large');
      state.cache.set(k, { value: String(v), expiresAt: clock.now() + ttl * 1000 });
    },
    remove(k) { state.cache.delete(k); }
  };
  const LockService = {
    getScriptLock: () => ({
      tryLock: () => { state.lock.held = true; return true; },
      releaseLock: () => { state.lock.held = false; },
      hasLock: () => state.lock.held
    })
  };

  // ---------- UrlFetch: Drive resumable upload + range download ----------
  function response(code, body, headers) {
    const buf = Buffer.isBuffer(body) ? body : Buffer.from(body || '', 'utf8');
    return {
      getResponseCode: () => code,
      getContentText: () => buf.toString('utf8'),
      getContent: () => toSigned(buf),
      getHeaders: () => headers || {}
    };
  }
  const UrlFetchApp = {
    fetch(url, opts = {}) {
      const method = (opts.method || 'get').toLowerCase();
      state.fetchLog.push({ url, method });
      if (url.startsWith('https://www.googleapis.com/upload/drive/v3/files') && method === 'post') {
        const meta = JSON.parse(opts.payload);
        const id = nextId('upl');
        state.uploads.set(id, { meta, total: Number(opts.headers['X-Upload-Content-Length']), type: opts.headers['X-Upload-Content-Type'], chunks: [], received: 0 });
        return response(200, '', { Location: 'https://upload.mock/session/' + id });
      }
      if (url.startsWith('https://upload.mock/session/')) {
        const id = url.split('/').pop();
        const up = state.uploads.get(id);
        if (!up) return response(404, 'gone');
        if (method === 'delete') { state.uploads.delete(id); return response(499, ''); }
        const m = /^bytes (\d+)-(\d+)\/(\d+)$/.exec(opts.headers['Content-Range']);
        const buf = toBuffer(opts.payload);
        if (!m || Number(m[1]) !== up.received || Number(m[2]) - Number(m[1]) + 1 !== buf.length) return response(400, 'bad range');
        up.chunks.push(buf); up.received += buf.length;
        if (up.received < up.total) return response(308, '');
        const parent = state.folders.get(up.meta.parents[0]);
        const file = parent.createFile(new Blob(Buffer.concat(up.chunks), up.type, up.meta.name));
        state.uploads.delete(id);
        return response(200, JSON.stringify({ id: file.getId(), name: file.getName() }));
      }
      if (url.startsWith('https://generativelanguage.googleapis.com/') || url.startsWith('https://gemini.mock/')) {
        return geminiFetch(url, method, opts);
      }
      const dl = /^https:\/\/www\.googleapis\.com\/drive\/v3\/files\/([^?]+)\?alt=media$/.exec(url);
      if (dl) {
        const f = state.files.get(decodeURIComponent(dl[1]));
        if (!f) return response(404, 'not found');
        const r = /^bytes=(\d+)-(\d+)$/.exec(opts.headers.Range);
        const all = toBuffer(f.blob._bytes);
        return response(206, all.subarray(Number(r[1]), Number(r[2]) + 1));
      }
      throw new Error('Unexpected fetch ' + method + ' ' + url);
    }
  };

  // ---------- Gemini API tiruan ----------
  // state.gemini.audioSeconds: durasi audio; state.gemini.failures: [{ match, code }] dipakai sekali per entri.
  state.gemini = { audioSeconds: 1500, activationPolls: 1, files: {}, uploads: {}, requests: [], failures: [], summary: null, segmentCalls: 0, uploadedBytes: {} };
  let geminiSeq = 0;
  function geminiFetch(url, method, opts) {
    const g = state.gemini;
    const headers = opts.headers || {};
    g.requests.push({ url, method, hasKeyHeader: !!headers['x-goog-api-key'] });
    if (/[?&]key=/.test(url)) throw new Error('API key tidak boleh ada di URL');
    if (!url.startsWith('https://gemini.mock/') && headers['x-goog-api-key'] !== (g.validKey || state.properties.GEMINI_API_KEY)) {
      return response(403, JSON.stringify({ error: { message: 'API key not valid' } }));
    }
    const failIdx = g.failures.findIndex((f) => url.includes(f.match));
    if (failIdx !== -1) {
      const f = g.failures.splice(failIdx, 1)[0];
      if (f.throws) throw new Error('Request timed out');
      return response(f.code, JSON.stringify({ error: { message: f.message || 'mock failure' } }));
    }
    if (url === 'https://generativelanguage.googleapis.com/upload/v1beta/files' && method === 'post') {
      const id = 'up' + (++geminiSeq);
      g.uploads[id] = { size: Number(headers['X-Goog-Upload-Header-Content-Length']), mime: headers['X-Goog-Upload-Header-Content-Type'], chunks: [], received: 0 };
      return response(200, '', { 'X-Goog-Upload-URL': 'https://gemini.mock/upload/' + id, 'X-Goog-Upload-Chunk-Granularity': '8388608' });
    }
    const up = /^https:\/\/gemini\.mock\/upload\/(\w+)$/.exec(url);
    if (up) {
      const u = g.uploads[up[1]];
      if (!u) return response(404, '{}');
      if (Number(headers['X-Goog-Upload-Offset']) !== u.received) return response(400, JSON.stringify({ error: { message: 'bad offset' } }));
      const buf = toBuffer(opts.payload);
      u.chunks.push(buf); u.received += buf.length;
      if (headers['X-Goog-Upload-Command'] !== 'upload, finalize') return response(200, '');
      if (u.received !== u.size) return response(400, JSON.stringify({ error: { message: 'size mismatch' } }));
      const fid = 'f' + (++geminiSeq);
      const file = { name: 'files/' + fid, uri: 'https://generativelanguage.googleapis.com/v1beta/files/' + fid, mimeType: u.mime, state: 'PROCESSING', polls: 0 };
      g.files[file.name] = file;
      g.uploadedBytes[file.name] = Buffer.concat(u.chunks);
      return response(200, JSON.stringify({ file: { name: file.name, uri: file.uri, mimeType: file.mimeType, state: file.state } }));
    }
    const fileMatch = /^https:\/\/generativelanguage\.googleapis\.com\/v1beta\/(files\/\w+)$/.exec(url);
    if (fileMatch) {
      const f = g.files[fileMatch[1]];
      if (method === 'delete') { delete g.files[fileMatch[1]]; return response(200, '{}'); }
      if (!f) return response(404, JSON.stringify({ error: { message: 'File not found' } }));
      f.polls++;
      if (f.state === 'PROCESSING' && f.polls > g.activationPolls) f.state = 'ACTIVE';
      return response(200, JSON.stringify({ name: f.name, uri: f.uri, mimeType: f.mimeType, state: f.state }));
    }
    if (/\/v1beta\/models\?pageSize=/.test(url)) {
      return response(200, JSON.stringify({ models: [{ name: 'models/gemini-3.5-flash-lite', supportedGenerationMethods: ['generateContent'] }, { name: 'models/gemini-3.1-flash-lite', supportedGenerationMethods: ['generateContent'] }] }));
    }
    const gen = /\/v1beta\/models\/([^:]+):(generateContent|countTokens)$/.exec(url);
    if (gen) {
      const body = JSON.parse(opts.payload);
      const parts = body.contents[0].parts;
      const filePart = parts.find((p) => p.file_data);
      if (filePart && !g.files[filePart.file_data.file_uri.replace('https://generativelanguage.googleapis.com/v1beta/', '')]) {
        return response(404, JSON.stringify({ error: { message: 'File not found' } }));
      }
      if (gen[2] === 'countTokens') return response(200, JSON.stringify({ totalTokens: g.audioSeconds * 32 }));
      const prompt = parts.filter((p) => p.text).map((p) => p.text).join('\n');
      let text;
      if (body.generationConfig && body.generationConfig.responseMimeType === 'application/json') {
        const props = Object.keys((body.generationConfig.responseSchema || {}).properties || {});
        if (props.includes('participantGrids')) {
          g.templatePrompts = (g.templatePrompts || []).concat(prompt);
          const plan = typeof g.templatePlan === 'function' ? g.templatePlan(prompt) : null;
          const out = plan || { values: [], sections: [], tables: [], participantGrids: [], notes: '' };
          return response(200, JSON.stringify({ candidates: [{ finishReason: 'STOP', content: { parts: [{ text: JSON.stringify(out) }] } }] }));
        }
        const part = props.includes('activities') ? 'overview' : 'outcomes';
        g.lastSummaryPrompt = prompt;
        g.analysisCalls = (g.analysisCalls || []).concat(part);
        const full = g.summary || {
          waktu: '', tempat: 'Ruang rapat lantai 2',
          ringkasan: 'Rapat membahas jadwal distribusi.\n\nTim sepakat menambah satu armada.',
          peserta: [{ nama: 'Budi', jabatan: 'Kepala Gudang' }, { nama: 'Sari', jabatan: '' }],
          activities: [
            { judul: 'Jadwal distribusi Desember', uraian: 'Jadwal disusun ulang karena permintaan naik.', pic: 'Budi', status: 'On Progress', remarks: 'Deadline: 12 Des 2026' },
            { judul: 'Armada tambahan', uraian: 'Butuh satu armada lagi untuk rute timur.', pic: '', status: '', remarks: '' }
          ],
          keputusan: [{ judul: 'Tambah armada', uraian: 'Menambah satu armada mulai minggu depan' }],
          actionItems: [{ tugas: 'Siapkan kontrak sewa armada', pic: 'Budi', deadline: '15 Desember 2026', hasil: 'Kontrak siap ditandatangani', ketergantungan: '', status: '' }, { tugas: 'Kirim jadwal baru ke cabang', pic: '', deadline: '', hasil: '', ketergantungan: '', status: '' }],
          followUps: ['Rapat berikutnya membahas evaluasi rute timur.'],
          appendix: [{ judul: 'Volume', uraian: 'Permintaan naik 20%.' }],
          perluKonfirmasi: ['Biaya sewa armada belum disebutkan']
        };
        const out = {};
        for (const k of props) if (k in full) out[k] = full[k];
        text = typeof g.analysisText === 'function' ? g.analysisText(part, out) : JSON.stringify(out);
      } else {
        g.segmentCalls++;
        const m = /rentang waktu (\d+):(\d+) sampai (\d+):(\d+)/.exec(prompt);
        const start = Number(m[1]) * 60 + Number(m[2]);
        const end = Number(m[3]) * 60 + Number(m[4]);
        const custom = g.segmentText && g.segmentText(start, end, g.segmentCalls);
        if (custom !== undefined && custom !== null) text = custom;
        else if (start >= g.audioSeconds) text = '[AKHIR_AUDIO]';
        else {
          text = '[' + m[1] + ':' + m[2] + '] Pembicara 1: isi pembicaraan detik ' + start + ' sampai ' + Math.min(end, g.audioSeconds) + '.';
          if (end >= g.audioSeconds) text += '\n[AKHIR_AUDIO]';
        }
      }
      return response(200, JSON.stringify({ candidates: [{ finishReason: 'STOP', content: { parts: [{ text }] } }] }));
    }
    throw new Error('Unexpected Gemini fetch ' + method + ' ' + url);
  }

  // ---------- HtmlService / ContentService ----------
  function readClientFile(name) {
    return fs.readFileSync(path.join(SRC, name + '.html'), 'utf8');
  }
  function output(content) {
    const o = { _content: content, title: '', meta: {} };
    o.getContent = () => o._content;
    o.setTitle = (t) => { o.title = t; return o; };
    o.addMetaTag = (k, v) => { o.meta[k] = v; return o; };
    o.setXFrameOptionsMode = () => o;
    return o;
  }
  let sandboxRef = null;
  const HtmlService = {
    createHtmlOutputFromFile: (name) => output(readClientFile(name)),
    createTemplateFromFile: (name) => ({
      evaluate: () => output(readClientFile(name).replace(/<\?!=\s*([A-Za-z_]+)\('([^']+)'\)\s*;?\s*\?>/g, (_, fn, arg) => sandboxRef[fn](arg)))
    })
  };
  const ContentService = {
    MimeType: { JSON: 'application/json' },
    createTextOutput: (s) => { const o = { _content: s }; o.setMimeType = () => o; o.getContent = () => s; return o; }
  };

  const capturedConsole = {
    log: (...a) => state.logs.push(['log', a.join(' ')]),
    info: (...a) => state.logs.push(['info', a.join(' ')]),
    warn: (...a) => state.logs.push(['warn', a.join(' ')]),
    error: (...a) => state.logs.push(['error', a.join(' ')])
  };

  // XmlService.parse: pemeriksaan well-formed sederhana (tumpukan tag), seperti Apps Script yang
  // melempar galat untuk XML rusak. Mengembalikan elemen root dengan getName() (nama lokal).
  const XmlService = {
    parse(xml) {
      const body = String(xml).replace(/<\?[\s\S]*?\?>/g, '').replace(/<!--[\s\S]*?-->/g, '').replace(/<!\[CDATA\[[\s\S]*?\]\]>/g, '');
      const re = /<(\/?)([A-Za-z_][\w.:-]*)((?:\s+[\w.:-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|<|>/g;
      const stack = [];
      let root = null, m;
      while ((m = re.exec(body))) {
        if (m[0] === '<' || m[0] === '>') { if (m[0] === '<') throw new Error('Malformed markup at ' + m.index); continue; }
        const [, closing, name, , self] = m;
        if (closing) {
          if (stack.pop() !== name) throw new Error('Mismatched end tag </' + name + '>');
        } else {
          if (!root) root = name;
          else if (!stack.length) throw new Error('Content is not allowed after root element');
          if (!self) stack.push(name);
        }
      }
      if (stack.length || !root) throw new Error('Premature end of file.');
      const local = root.includes(':') ? root.split(':')[1] : root;
      return { getRootElement: () => ({ getName: () => local }) };
    }
  };

  const sandbox = {
    XmlService,
    console: options.verbose ? console : capturedConsole,
    SpreadsheetApp, DriveApp, Utilities, UrlFetchApp, LockService, HtmlService, ContentService,
    PropertiesService: { getScriptProperties: () => scriptProperties },
    CacheService: { getScriptCache: () => scriptCache },
    ScriptApp: (() => {
      let seq = 0;
      const make = (handler, kind, value) => {
        const t = { id: 'trg_' + (++seq), handler, kind, value, getUniqueId() { return this.id; }, getHandlerFunction() { return this.handler; } };
        state.triggers.push(t);
        return t;
      };
      return {
        getOAuthToken: () => 'mock-oauth-token',
        newTrigger: (handler) => ({
          timeBased: () => ({
            after: (ms) => ({ create: () => make(handler, 'after', ms) }),
            everyMinutes: (n) => ({ create: () => make(handler, 'every', n) })
          })
        }),
        getProjectTriggers: () => state.triggers.slice(),
        deleteTrigger: (t) => { state.triggers = state.triggers.filter((x) => x.id !== t.getUniqueId()); }
      };
    })(),
    Date: class extends Date {
      constructor(...a) { if (a.length === 0) super(clock.now()); else super(...a); }
      static now() { return clock.now(); }
    }
  };
  sandboxRef = sandbox;
  vm.createContext(sandbox);

  // Muat semua file server dalam urutan yang bisa dibalik, untuk membuktikan kode tidak
  // bergantung pada urutan file (Apps Script tidak menjamin urutan tertentu).
  const serverDir = path.join(SRC, 'server');
  let files = fs.readdirSync(serverDir).filter((f) => f.endsWith('.js')).sort();
  if (options.reverseOrder) files = files.reverse();
  for (const f of files) {
    vm.runInContext(fs.readFileSync(path.join(serverDir, f), 'utf8'), sandbox, { filename: f });
  }

  return {
    gas: sandbox,
    state,
    clock,
    Blob,
    /** Panggil api() seperti google.script.run, termasuk serialisasi JSON. */
    call(action, payload, token) {
      const res = sandbox.api(JSON.parse(JSON.stringify({ action, payload, token })));
      return JSON.parse(JSON.stringify(res));
    },
    sheet(name) {
      const ss = state.spreadsheets.get(state.properties.SPREADSHEET_ID);
      return ss.getSheetByName(name);
    },
    sheetObjects(name) {
      const sh = this.sheet(name);
      const [header, ...rows] = sh.rows;
      return rows.filter((r) => r.some((v) => v !== '')).map((r) => Object.fromEntries(header.map((h, i) => [h, r[i] === undefined ? '' : r[i]])));
    },
    workerPost(body) {
      const out = sandbox.doPost({ postData: { contents: JSON.stringify(body) } });
      return JSON.parse(out.getContent());
    }
  };
}

module.exports = { createMock, toSigned, toBuffer };
