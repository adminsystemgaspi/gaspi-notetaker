/**
 * Akses Google Sheets sebagai database sederhana.
 *
 * - Baris 1 setiap sheet adalah header; data dibaca menjadi objek {header: nilai}.
 * - Seluruh sheet diformat teks ("@") agar Sheets tidak mengubah tanggal/angka.
 * - Nilai yang diawali = + - @ diberi awalan apostrof agar tidak dieksekusi sebagai formula
 *   (mencegah formula injection dari input pengguna).
 * - Penulisan dibungkus LockService agar dua request bersamaan tidak saling menimpa.
 */
var Db_ = (function () {
  var spreadsheetCache = null;

  function spreadsheet() {
    if (spreadsheetCache) return spreadsheetCache;
    var id = Props_.get(Config_.PROPS.SPREADSHEET_ID);
    if (!id) throw new AppError_('not_configured', 'Database belum disiapkan. Jalankan fungsi setup terlebih dahulu.');
    spreadsheetCache = SpreadsheetApp.openById(id);
    return spreadsheetCache;
  }

  function sheet(name) {
    var sh = spreadsheet().getSheetByName(name);
    if (!sh) throw new AppError_('not_configured', 'Sheet ' + name + ' belum tersedia. Jalankan fungsi setup lagi.');
    return sh;
  }

  function headers(name) {
    var cols = Config_.SHEETS[name];
    if (!cols) throw new Error('Unknown sheet ' + name);
    return cols;
  }

  function toCell(value) {
    if (value === null || value === undefined) return '';
    var s = typeof value === 'string' ? value : (typeof value === 'object' ? JSON.stringify(value) : String(value));
    // Apostrof di awal juga di-escape karena Sheets menyembunyikannya.
    if (/^[=+\-@']/.test(s)) return "'" + s;
    return s;
  }

  function fromCell(value) {
    if (value === null || value === undefined) return '';
    if (value instanceof Date) return value.toISOString();
    return String(value);
  }

  function rowToObject(cols, row) {
    var obj = {};
    for (var i = 0; i < cols.length; i++) obj[cols[i]] = fromCell(row[i]);
    return obj;
  }

  function objectToRow(cols, obj) {
    return cols.map(function (c) { return toCell(obj[c]); });
  }

  /** Semua baris sebagai objek. Kolom _row menyimpan nomor baris sheet (untuk update). */
  function readAll(name) {
    var sh = sheet(name);
    var cols = headers(name);
    var lastRow = sh.getLastRow();
    if (lastRow < 2) return [];
    var values = sh.getRange(2, 1, lastRow - 1, cols.length).getValues();
    var out = [];
    for (var i = 0; i < values.length; i++) {
      var obj = rowToObject(cols, values[i]);
      if (!obj.id) continue;
      obj._row = i + 2;
      out.push(obj);
    }
    return out;
  }

  function findById(name, id) {
    if (!id) return null;
    var rows = readAll(name);
    for (var i = 0; i < rows.length; i++) if (rows[i].id === String(id)) return rows[i];
    return null;
  }

  function findWhere(name, predicate) {
    return readAll(name).filter(predicate);
  }

  /** appendRow bersifat atomik di Sheets, jadi aman walau dipanggil tanpa lock. */
  function insert(name, obj) {
    sheet(name).appendRow(objectToRow(headers(name), obj));
    return obj;
  }

  /** Update baris berdasarkan id. Membaca ulang baris di dalam lock agar tidak memakai data basi. */
  function update(name, id, patch) {
    var cols = headers(name);
    var current = findById(name, id);
    if (!current) throw new AppError_('not_found', 'Data tidak ditemukan.');
    var merged = {};
    cols.forEach(function (c) { merged[c] = Object.prototype.hasOwnProperty.call(patch, c) ? patch[c] : current[c]; });
    sheet(name).getRange(current._row, 1, 1, cols.length).setValues([objectToRow(cols, merged)]);
    merged._row = current._row;
    return merged;
  }

  function deleteRow(name, id) {
    var current = findById(name, id);
    if (!current) throw new AppError_('not_found', 'Data tidak ditemukan.');
    sheet(name).deleteRow(current._row);
  }

  /** Jalankan fn di dalam script lock. Semua operasi tulis memakai ini. */
  function withLock(fn) {
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) {
      throw new AppError_('busy', 'Sistem sedang sibuk. Coba lagi beberapa detik lagi.');
    }
    try {
      return fn();
    } finally {
      SpreadsheetApp.flush();
      lock.releaseLock();
    }
  }

  /** Untuk setup: buat sheet + header bila belum ada. Aman dijalankan berulang. */
  function ensureSchema(ss) {
    var created = [];
    Object.keys(Config_.SHEETS).forEach(function (name) {
      var cols = Config_.SHEETS[name];
      var sh = ss.getSheetByName(name);
      if (!sh) {
        sh = ss.insertSheet(name);
        created.push(name);
      }
      var lastCol = sh.getLastColumn();
      var existing = lastCol > 0 ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String) : [];
      if (existing.join('') === '') {
        sh.getRange(1, 1, 1, cols.length).setValues([cols]);
      } else {
        // Header lama harus sama persis dengan awal skema. Kolom baru (fase berikutnya)
        // ditambahkan di kanan; kolom lama tidak pernah diubah atau dipindah.
        for (var i = 0; i < existing.length; i++) {
          if (existing[i] !== cols[i]) {
            throw new Error('Header sheet ' + name + ' kolom ' + (i + 1) + ' adalah "' + existing[i] +
              '", seharusnya "' + (cols[i] || '(kosong)') + '". Perbaiki header secara manual.');
          }
        }
        if (existing.length < cols.length) {
          var extra = cols.slice(existing.length);
          sh.getRange(1, existing.length + 1, 1, extra.length).setValues([extra]);
        }
      }
      sh.getRange(1, 1, sh.getMaxRows(), cols.length).setNumberFormat('@');
      sh.setFrozenRows(1);
    });
    // Hapus "Sheet1" bawaan bila kosong.
    var defaultSheet = ss.getSheetByName('Sheet1');
    if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) ss.deleteSheet(defaultSheet);
    spreadsheetCache = ss;
    return created;
  }

  function resetCache() { spreadsheetCache = null; }

  return {
    readAll: readAll,
    findById: findById,
    findWhere: findWhere,
    insert: insert,
    update: update,
    deleteRow: deleteRow,
    withLock: withLock,
    ensureSchema: ensureSchema,
    resetCache: resetCache
  };
})();

/** Script Properties. Tempat menyimpan ID spreadsheet/folder dan secret. */
var Props_ = {
  get: function (key) {
    return PropertiesService.getScriptProperties().getProperty(key);
  },
  set: function (key, value) {
    PropertiesService.getScriptProperties().setProperty(key, String(value));
  },
  remove: function (key) {
    PropertiesService.getScriptProperties().deleteProperty(key);
  }
};
