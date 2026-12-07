'use strict';
/**
 * Server pengembangan lokal: menjalankan kode server Apps Script yang SAMA di atas
 * tiruan Sheets/Drive di memori, dan menyajikan halaman client dengan google.script.run
 * tiruan. Untuk mencoba UI tanpa deploy. Data hilang saat server dimatikan.
 *
 *   npm run dev        lalu buka http://localhost:8080
 *
 * Tidak dipakai di production dan tidak ikut di-push ke Apps Script.
 */
const http = require('http');
const fs = require('fs');
const path = require('path');
const { build } = require('../build-web');
const crypto = require('crypto');
const { createMock } = require('../../tests/helpers/gas-mock');

const PORT = Number(process.env.PORT || 8080);
const m = createMock();
m.gas.setup();

// Kata sandi Superadmin lokal dibuat acak setiap kali server dijalankan.
const adminPassword = process.env.DEV_ADMIN_PASSWORD || ('Dev' + crypto.randomBytes(6).toString('hex') + '9');
m.state.properties.BOOTSTRAP_SUPERADMIN_USERNAME = 'admin';
m.state.properties.BOOTSTRAP_SUPERADMIN_PASSWORD = adminPassword;
m.state.properties.BOOTSTRAP_SUPERADMIN_FULL_NAME = 'Superadmin Lokal';
const boot = m.gas.createFirstSuperadmin();
if (!boot.ok) {
  console.error('Gagal membuat Superadmin lokal: ' + boot.message);
  process.exit(1);
}

// Mode AI tiruan: Gemini API diganti tiruan di memori, trigger diganti interval.
// Matikan dengan DEV_AI=0 untuk melihat tampilan "belum aktif".
if (process.env.DEV_AI !== '0') {
  m.state.properties.GEMINI_API_KEY = m.state.gemini.validKey = 'kunci-lokal-tiruan';
  m.state.gemini.audioSeconds = Number(process.env.DEV_AUDIO_SECONDS || 1500);
  m.gas.installAutoProcessing();
  setInterval(() => { try { m.gas.processQueue(); } catch (e) { console.error(e); } }, Number(process.env.DEV_PROCESS_MS || 3000));
}

const SHIM = `<script>
  // google.script.run tiruan: meneruskan panggilan ke server lokal lewat fetch.
  (function () {
    function runner(ok, fail) {
      return {
        withSuccessHandler: function (fn) { return runner(fn, fail); },
        withFailureHandler: function (fn) { return runner(ok, fn); },
        api: function (req) {
          fetch('/__api', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(req) })
            .then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); })
            .then(function (d) { ok && ok(d); }, function (e) { fail && fail(e); });
        }
      };
    }
    window.google = { script: { run: runner(null, null) } };
  })();
</script>`;

function readBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    req.on('data', (c) => chunks.push(c));
    req.on('end', () => resolve(Buffer.concat(chunks).toString('utf8')));
    req.on('error', reject);
  });
}

http.createServer(async (req, res) => {
  try {
    if (req.method === 'GET' && (req.url === '/' || req.url.startsWith('/?'))) {
      const html = m.gas.doGet().getContent().replace('<head>', '<head><meta name="viewport" content="width=device-width, initial-scale=1">' + SHIM);
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      return res.end(html);
    }
    if (req.method === 'GET' && req.url === '/frame') {
      // Meniru cara Apps Script menampilkan Web App: halaman induk dengan iframe sandbox.
      // Dipakai untuk menguji perilaku link, hash routing, dan unduhan di dalam iframe.
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      return res.end('<!DOCTYPE html><html><head><title>Wrapper</title><style>html,body,iframe{margin:0;border:0;width:100%;height:100%}</style></head>' +
        '<body><iframe id="sandboxFrame" src="/" sandbox="allow-downloads allow-forms allow-modals allow-popups ' +
        'allow-popups-to-escape-sandbox allow-same-origin allow-scripts allow-top-navigation-by-user-activation"></iframe></body></html>');
    }
    if (req.method === 'POST' && req.url === '/__api') {
      const body = JSON.parse(await readBody(req));
      const delay = Number(process.env.DEV_LATENCY_MS || 0);
      if (delay) await new Promise((r) => setTimeout(r, delay));
      res.writeHead(200, { 'Content-Type': 'application/json' });
      return res.end(JSON.stringify(m.gas.api(body)));
    }
    if (req.url === '/exec') {
      // Meniru doPost Web App: API aplikasi (frontend GitHub Pages) dan AI Worker.
      // Seperti Apps Script, tidak ada jawaban untuk preflight OPTIONS; frontend harus memakai
      // permintaan "simple" (POST text/plain). Respons boleh dibaca dari origin mana pun.
      if (req.method !== 'POST') { res.writeHead(405); return res.end(); }
      const out = m.gas.doPost({ postData: { contents: await readBody(req) } });
      res.writeHead(200, { 'Content-Type': 'application/json', 'Access-Control-Allow-Origin': '*' });
      return res.end(out.getContent());
    }
    res.writeHead(404); res.end('Not found');
  } catch (e) {
    console.error(e);
    res.writeHead(500); res.end('Internal error');
  }
}).listen(PORT, () => {
  // Frontend versi GitHub Pages di port lain (origin berbeda), memanggil API lewat fetch ke /exec.
  const WEB_PORT = PORT + 1;
  const webDir = path.join(__dirname, '..', '..', 'tmp', 'web-dev');
  build('http://localhost:' + PORT + '/exec', webDir);
  http.createServer((req, res) => {
    const file = path.join(webDir, req.url === '/' ? 'index.html' : req.url.split('?')[0].replace(/^\/+/, ''));
    if (!file.startsWith(webDir) || !fs.existsSync(file)) { res.writeHead(404); return res.end('Not found'); }
    res.writeHead(200, { 'Content-Type': file.endsWith('.js') ? 'text/javascript' : 'text/html; charset=utf-8' });
    res.end(fs.readFileSync(file));
  }).listen(WEB_PORT, () => console.log(`Frontend versi GitHub Pages: http://localhost:${WEB_PORT}`));
  console.log(`Gaspi dev server: http://localhost:${PORT}`);
  console.log(`Masuk dengan username "admin" dan kata sandi: ${adminPassword}`);
  console.log(`WORKER_API_KEY lokal: ${m.state.properties.WORKER_API_KEY}`);
});

module.exports = { mock: m, adminPassword };
