'use strict';
/**
 * Bangun frontend statis untuk GitHub Pages dari file client yang SAMA dengan Apps Script.
 *
 *   node tools/build-web.js                      (memakai apiUrl di web.config.json)
 *   GASPI_API_URL="https://.../exec" node tools/build-web.js   (menimpa web.config.json)
 *
 * Hasil di folder web/ (tidak di-commit):
 *   web/index.html  halaman aplikasi (CSS dan JS di-inline dari src/client)
 *   web/config.js   alamat API backend (bukan rahasia, hanya URL publik Web App)
 *   web/404.html    salinan index.html (rute memakai hash, jadi refresh tidak pernah 404)
 *   web/.nojekyll   agar GitHub Pages menyajikan file apa adanya
 *
 * Tidak ada API key atau secret di frontend. Semua secret tetap di Script Properties Apps Script.
 */
const fs = require('fs');
const path = require('path');

const ROOT = path.resolve(__dirname, '..');
const SRC = path.join(ROOT, 'src');

function build(apiUrl, outDir) {
  const OUT = path.resolve(outDir || process.env.GASPI_WEB_OUT || path.join(ROOT, 'web'));
  if (!apiUrl) throw new Error('GASPI_API_URL belum diisi. Contoh: https://script.google.com/macros/s/XXXX/exec');
  const api = new URL(apiUrl);
  if (api.protocol !== 'https:' && !/^(localhost|127\.0\.0\.1)$/.test(api.hostname)) {
    throw new Error('GASPI_API_URL wajib https://');
  }

  let html = fs.readFileSync(path.join(SRC, 'client', 'Index.html'), 'utf8');
  html = html.replace(/<\?!=\s*include_\('([^']+)'\)\s*;?\s*\?>/g, (_, name) => fs.readFileSync(path.join(SRC, name + '.html'), 'utf8'));
  if (/<\?/.test(html)) throw new Error('Masih ada scriptlet Apps Script yang belum diproses.');

  // Apps Script mengirim respons lewat redirect ke script.googleusercontent.com.
  const connect = [api.origin, 'https://script.googleusercontent.com'].join(' ');
  const csp = [
    "default-src 'self'",
    "script-src 'self' 'unsafe-inline'",
    "style-src 'self' 'unsafe-inline' https://api.fontshare.com",
    'font-src https://cdn.fontshare.com https://api.fontshare.com',
    'img-src \'self\' data: blob:',
    'connect-src ' + connect,
    "base-uri 'none'",
    "form-action 'none'"
  ].join('; ');

  const head = [
    '<meta name="viewport" content="width=device-width, initial-scale=1">',
    '<meta http-equiv="Content-Security-Policy" content="' + csp + '">',
    '<meta name="referrer" content="no-referrer">',
    '<title>Gaspi AI Meeting Note Taker</title>',
    '<script src="config.js"></script>'
  ].join('\n    ');
  html = html.replace('<meta charset="utf-8">', '<meta charset="utf-8">\n    ' + head);

  if (!/^(localhost|127\.0\.0\.1)$/.test(api.hostname) && /localhost|127\.0\.0\.1/.test(html)) {
    throw new Error('Build production masih memuat alamat localhost.');
  }
  fs.mkdirSync(OUT, { recursive: true });
  fs.writeFileSync(path.join(OUT, 'index.html'), html);
  fs.writeFileSync(path.join(OUT, '404.html'), html);
  fs.writeFileSync(path.join(OUT, 'config.js'), 'window.GASPI_CONFIG = ' + JSON.stringify({ apiUrl: api.href }) + ';\n');
  fs.writeFileSync(path.join(OUT, '.nojekyll'), '');
  return { out: OUT, apiUrl: api.href };
}

/** URL API: variabel lingkungan GASPI_API_URL, atau apiUrl di web.config.json (bukan rahasia). */
function configuredApiUrl() {
  if (process.env.GASPI_API_URL) return process.env.GASPI_API_URL;
  const f = path.join(ROOT, 'web.config.json');
  return fs.existsSync(f) ? JSON.parse(fs.readFileSync(f, 'utf8')).apiUrl : '';
}

if (require.main === module) {
  const r = build(configuredApiUrl());
  console.log('Frontend dibangun di ' + r.out + ' dengan API ' + r.apiUrl);
}

module.exports = { build, configuredApiUrl };
