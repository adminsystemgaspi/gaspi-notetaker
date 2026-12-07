/**
 * Error yang aman ditampilkan ke pengguna. Error lain disembunyikan dan hanya dicatat di log server.
 * Ditulis sebagai function declaration agar tersedia di semua file .gs tanpa tergantung urutan file.
 */
function AppError_(code, message) {
  this.name = 'AppError';
  this.code = code;
  this.message = message;
}
AppError_.prototype = Object.create(Error.prototype);
AppError_.prototype.constructor = AppError_;

var Util_ = {
  nowIso: function () {
    return new Date().toISOString();
  },

  uuid: function () {
    return Utilities.getUuid();
  },

  /** ID pendek yang mudah dibaca untuk meeting, mis. MTG-20261207-4F2A9C. */
  meetingId: function () {
    var date = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd');
    var rand = Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase();
    return 'MTG-' + date + '-' + rand;
  },

  /** Byte bertanda (-128..127, format Apps Script) ke string hex. */
  bytesToHex: function (bytes) {
    var out = '';
    for (var i = 0; i < bytes.length; i++) {
      var b = bytes[i] & 0xff;
      out += (b < 16 ? '0' : '') + b.toString(16);
    }
    return out;
  },

  /** Perbandingan string dengan waktu konstan untuk mencegah timing attack. */
  safeEqual: function (a, b) {
    a = String(a || '');
    b = String(b || '');
    var diff = a.length ^ b.length;
    var len = Math.max(a.length, b.length);
    for (var i = 0; i < len; i++) {
      diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
    }
    return diff === 0;
  },

  sha256Hex: function (text) {
    return Util_.bytesToHex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8));
  },

  randomToken: function () {
    // Dua UUID v4 (masing-masing 122 bit acak) digabung lalu di-hash: 256 bit, cukup untuk token sesi.
    return Util_.sha256Hex(Utilities.getUuid() + Utilities.getUuid() + Date.now());
  },

  toBool: function (value) {
    return value === true || String(value).toLowerCase() === 'true';
  },

  toInt: function (value, fallback) {
    var n = parseInt(value, 10);
    return isNaN(n) ? fallback : n;
  },

  trimString: function (value, maxLength) {
    if (value === null || value === undefined) return '';
    var s = String(value).trim();
    return maxLength ? s.slice(0, maxLength) : s;
  },

  fileExtension: function (name) {
    var m = /\.([a-z0-9]+)$/i.exec(String(name || ''));
    return m ? m[1].toLowerCase() : '';
  },

  /** Nama file aman untuk Drive: tanpa karakter path, panjang dibatasi. */
  safeFileName: function (name) {
    var cleaned = String(name || 'file').replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_').trim();
    return cleaned.slice(0, 150) || 'file';
  },

  isIsoDate: function (value) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(value))) return false;
    var d = new Date(value + 'T00:00:00Z');
    return !isNaN(d.getTime()) && d.toISOString().slice(0, 10) === value;
  }
};
