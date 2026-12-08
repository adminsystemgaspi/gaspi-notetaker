/**
 * Fungsi yang dijalankan pemilik project dari editor Apps Script (menu Run).
 *
 * Catatan keamanan: fungsi top-level tanpa garis bawah secara teknis juga bisa dipanggil
 * dari browser. Karena itu fungsi di bawah dibuat aman bila dipanggil siapa pun:
 * - setup() hanya membuat yang belum ada (idempoten).
 * - createFirstSuperadmin() dan resetPasswordFromProperties() hanya bekerja bila pemilik
 *   sudah mengisi Script Properties tertentu, yang hanya bisa diubah dari editor.
 *   Kata sandi di Script Properties langsung dihapus setelah dipakai.
 */

/** 1. Siapkan folder Drive, spreadsheet, sheet, header, pengaturan, dan WORKER_API_KEY. */
function setup() {
  var report = Setup_.run();
  console.log(JSON.stringify(report, null, 2));
  return report;
}

/** 2. Buat Superadmin pertama dari Script Properties BOOTSTRAP_SUPERADMIN_*. */
function createFirstSuperadmin() {
  var result = Setup_.createFirstSuperadmin();
  console.log(result.message);
  return { ok: result.ok, message: result.message };
}

/** Darurat: reset kata sandi satu akun dari Script Properties RESET_PASSWORD_*. */
function resetPasswordFromProperties() {
  var result = Setup_.resetPasswordFromProperties();
  console.log(result.message);
  return { ok: result.ok, message: result.message };
}

/**
 * 3. Aktifkan pemrosesan otomatis: pasang trigger berkala yang memeriksa antrean.
 * Wajib dijalankan sekali dari editor setelah GEMINI_API_KEY diisi di Script Properties.
 */
function installAutoProcessing() {
  if (!Ai_.isConfigured()) {
    var msg = 'Isi Script Property GEMINI_API_KEY terlebih dahulu.';
    console.log(msg);
    return { ok: false, message: msg };
  }
  var id = Processor_.installRecurring();
  var message = 'Pemrosesan otomatis aktif. Antrean diperiksa setiap ' + Config_.PROCESSING.RECURRING_MINUTES + ' menit (trigger ' + id + ').';
  console.log(message);
  return { ok: true, message: message };
}

/**
 * Proses ulang satu meeting yang sudah selesai atau gagal. Isi Script Property
 * REPROCESS_MEETING_ID dengan ID meeting (mis. MTG-20261207-B7C00F), lalu jalankan.
 * Property dihapus setelah dipakai. Ditolak bila hasilnya sudah diedit pengguna.
 */
function reprocessMeeting() {
  var props = PropertiesService.getScriptProperties();
  var id = String(props.getProperty('REPROCESS_MEETING_ID') || '').trim();
  if (!id) {
    var none = 'Isi Script Property REPROCESS_MEETING_ID dengan ID meeting terlebih dahulu.';
    console.log(none);
    return { ok: false, message: none };
  }
  props.deleteProperty('REPROCESS_MEETING_ID');
  try {
    Processor_.reprocess(id);
    var msg = 'Meeting ' + id + ' masuk antrean untuk diproses ulang.';
    console.log(msg);
    return { ok: true, message: msg };
  } catch (e) {
    console.log('Gagal: ' + e.message);
    return { ok: false, message: e.message };
  }
}

/** Analisis ulang struktur semua template (pemetaan AI). Tidak mengubah file template. */
function analyzeAllTemplates() {
  var results = Templates_.analyzeAll();
  results.forEach(function (r) {
    console.log(r.name + ': ' + (r.ok ? r.source + (r.aiError ? ' (AI: ' + r.aiError + ')' : '') + '\n  - ' + r.summary.join('\n  - ') : 'GAGAL: ' + r.error));
  });
  return results;
}

/** Periksa template DOCX aktif: lokasi, tipe file, isi paket, dan uji pengisian. Tidak mengubah apa pun. */
function checkTemplate() {
  var r = Docx_.diagnose();
  console.log(r.message);
  if (r.info) console.log(JSON.stringify(r.info, null, 2));
  return r;
}

/** Cek API key Gemini dan model yang dipakai, tanpa memproses rekaman. */
function checkAiConnection() {
  try {
    var models = Ai_.listModels();
    var current = Ai_.model();
    var ok = models.indexOf(current) !== -1;
    var flash = models.filter(function (m) { return /flash/.test(m); }).join(', ');
    var fb = Ai_.fallbackModel();
    var message = (ok
      ? 'API key valid. Model "' + current + '" tersedia.'
      : 'API key valid, tetapi model "' + current + '" tidak tersedia. Pilih salah satu dan isi Script Property GEMINI_MODEL.') +
      ' Model cadangan (GEMINI_FALLBACK_MODEL): ' + (fb ? '"' + fb + '" ' + (models.indexOf(fb) !== -1 ? 'tersedia' : 'TIDAK tersedia') : 'belum diisi') +
      '. Model flash yang tersedia: ' + flash;
    console.log(message);
    return { ok: ok, message: message };
  } catch (e) {
    console.log('Gagal: ' + e.message);
    return { ok: false, message: e.message };
  }
}

/** Ukur lama hashing kata sandi untuk menyetel PASSWORD_HASH_ITERATIONS. */
function benchmarkPasswordHashing() {
  var rounds = [1000, 2000, 5000];
  var out = rounds.map(function (n) {
    var start = Date.now();
    Password_.hash('benchmark-' + Utilities.getUuid(), n);
    return { iterations: n, milliseconds: Date.now() - start };
  });
  console.log(JSON.stringify(out));
  return out;
}

var Setup_ = (function () {
  function ensureRootFolder() {
    var id = Props_.get(Config_.PROPS.ROOT_FOLDER_ID);
    if (id) {
      try {
        var existing = DriveApp.getFolderById(id);
        if (!existing.isTrashed()) return existing;
      } catch (e) { /* folder terhapus atau tidak dapat diakses: buat baru */ }
    }
    var folder = DriveApp.createFolder(Config_.FOLDERS.ROOT);
    Props_.set(Config_.PROPS.ROOT_FOLDER_ID, folder.getId());
    return folder;
  }

  function ensureSubfolders(root) {
    var map = {
      RECORDINGS: Config_.FOLDERS.RECORDINGS,
      TRANSCRIPTS: Config_.FOLDERS.TRANSCRIPTS,
      TEMPLATES: Config_.FOLDERS.TEMPLATES,
      GENERATED_MOM: Config_.FOLDERS.GENERATED_MOM,
      BACKUPS: Config_.FOLDERS.BACKUPS
    };
    var result = {};
    Object.keys(map).forEach(function (kind) {
      var prop = Drive_.folderProp(kind);
      var folder = null;
      var id = Props_.get(prop);
      if (id) {
        try {
          folder = DriveApp.getFolderById(id);
          if (folder.isTrashed()) folder = null;
        } catch (e) { folder = null; }
      }
      if (!folder) folder = Drive_.ensureChildFolder(root, map[kind]);
      Props_.set(prop, folder.getId());
      result[map[kind]] = folder;
    });
    return result;
  }

  function ensureSpreadsheet(root) {
    var id = Props_.get(Config_.PROPS.SPREADSHEET_ID);
    if (id) {
      try {
        var file = DriveApp.getFileById(id);
        if (!file.isTrashed()) return { ss: SpreadsheetApp.openById(id), created: false };
      } catch (e) { /* spreadsheet hilang: buat baru */ }
    }
    var ss = SpreadsheetApp.create(Config_.SPREADSHEET_NAME);
    DriveApp.getFileById(ss.getId()).moveTo(root);
    Props_.set(Config_.PROPS.SPREADSHEET_ID, ss.getId());
    return { ss: ss, created: true };
  }

  function seedSettings() {
    var existing = Db_.readAll('SystemSettings').map(function (r) { return r.key; });
    var added = [];
    Config_.DEFAULT_SETTINGS.forEach(function (s) {
      if (existing.indexOf(s.key) !== -1) return;
      Db_.insert('SystemSettings', { id: Util_.uuid(), key: s.key, value: s.value, description: s.description, updatedAt: Util_.nowIso(), updatedBy: 'setup' });
      added.push(s.key);
    });
    return added;
  }

  function ensureWorkerKey() {
    if (Props_.get(Config_.PROPS.WORKER_API_KEY)) return false;
    Props_.set(Config_.PROPS.WORKER_API_KEY, Util_.randomToken());
    return true;
  }

  /** Peringatan bila ada folder yang tidak private (mis. dibagikan manual). */
  function sharingWarnings(folders) {
    var warnings = [];
    Object.keys(folders).forEach(function (name) {
      try {
        if (folders[name].getSharingAccess() !== DriveApp.Access.PRIVATE) {
          warnings.push('Folder "' + name + '" dibagikan lewat link. Ubah ke Dibatasi (Restricted) di Google Drive.');
        }
      } catch (e) { /* abaikan */ }
    });
    return warnings;
  }

  function run() {
    return Db_.withLock(function () {
      var root = ensureRootFolder();
      var subfolders = ensureSubfolders(root);
      var sheet = ensureSpreadsheet(root);
      var createdSheets = Db_.ensureSchema(sheet.ss);
      var addedSettings = seedSettings();
      var workerKeyCreated = ensureWorkerKey();
      var all = {};
      all[Config_.FOLDERS.ROOT] = root;
      Object.keys(subfolders).forEach(function (k) { all[k] = subfolders[k]; });
      Log_.write({ action: 'system.setup', username: 'setup', details: { createdSheets: createdSheets, addedSettings: addedSettings } });
      return {
        spreadsheetUrl: sheet.ss.getUrl(),
        spreadsheetCreated: sheet.created,
        rootFolderUrl: root.getUrl(),
        createdSheets: createdSheets,
        addedSettings: addedSettings,
        workerApiKeyCreated: workerKeyCreated,
        warnings: sharingWarnings(all)
      };
    });
  }

  function hasSuperadmin() {
    try {
      return Db_.readAll('Users').some(function (u) { return u.role === Config_.ROLES.SUPERADMIN; });
    } catch (e) {
      return false;
    }
  }

  function createFirstSuperadmin() {
    var P = Config_.PROPS;
    var username = Props_.get(P.BOOTSTRAP_USERNAME);
    var password = Props_.get(P.BOOTSTRAP_PASSWORD);
    var fullName = Props_.get(P.BOOTSTRAP_FULL_NAME) || 'Superadmin';
    if (!username || !password) {
      return { ok: false, message: 'Isi Script Properties ' + P.BOOTSTRAP_USERNAME + ' dan ' + P.BOOTSTRAP_PASSWORD + ' terlebih dahulu.' };
    }
    try {
      username = Users_.validateUsername(username);
      var policy = Password_.policyError(password, username);
      if (policy) return { ok: false, message: 'Kata sandi belum memenuhi aturan: ' + policy };

      var passwordHash = Password_.hash(password); // di luar lock: hashing sengaja lambat
      var created = Db_.withLock(function () {
        var users = Db_.readAll('Users');
        if (users.some(function (u) { return u.role === Config_.ROLES.SUPERADMIN; })) return null;
        if (users.length >= Config_.MAX_ACCOUNTS) throw new AppError_('account_limit_reached', 'Batas akun sudah tercapai.');
        if (users.some(function (u) { return u.username === username; })) throw new AppError_('username_taken', 'Username sudah dipakai.');
        var now = Util_.nowIso();
        return Db_.insert('Users', {
          id: Util_.uuid(), username: username, passwordHash: passwordHash,
          fullName: Util_.trimString(fullName, 100), jobTitle: 'Superadmin', role: Config_.ROLES.SUPERADMIN,
          status: Config_.USER_STATUS.ACTIVE, mustChangePassword: 'false', sessionVersion: '1',
          lastLoginAt: '', createdAt: now, createdBy: 'setup', updatedAt: now
        });
      });
      if (!created) return { ok: false, message: 'Superadmin sudah ada. Tidak ada akun baru yang dibuat.' };
      Log_.write({ action: 'system.superadmin_created', userId: created.id, username: created.username });
      return { ok: true, message: 'Superadmin "' + username + '" berhasil dibuat. Kata sandi sudah dihapus dari Script Properties.' };
    } catch (e) {
      return { ok: false, message: e.message };
    } finally {
      // Kata sandi tidak boleh tertinggal di Script Properties, apa pun hasilnya.
      Props_.remove(P.BOOTSTRAP_PASSWORD);
    }
  }

  function resetPasswordFromProperties() {
    var P = Config_.PROPS;
    var username = Auth_.normalizeUsername(Props_.get(P.RESET_USERNAME));
    var password = Props_.get(P.RESET_PASSWORD);
    if (!username || !password) return { ok: false, message: 'Isi Script Properties ' + P.RESET_USERNAME + ' dan ' + P.RESET_PASSWORD + ' terlebih dahulu.' };
    try {
      var policy = Password_.policyError(password, username);
      if (policy) return { ok: false, message: 'Kata sandi belum memenuhi aturan: ' + policy };
      var user = Db_.findWhere('Users', function (u) { return u.username === username; })[0];
      if (!user) return { ok: false, message: 'Username tidak ditemukan.' };
      var passwordHash = Password_.hash(password); // di luar lock: hashing sengaja lambat
      Db_.withLock(function () {
        Db_.update('Users', user.id, {
          passwordHash: passwordHash, mustChangePassword: 'false', status: Config_.USER_STATUS.ACTIVE,
          sessionVersion: String(Util_.toInt(Db_.findById('Users', user.id).sessionVersion, 1) + 1), updatedAt: Util_.nowIso()
        });
      });
      Log_.write({ action: 'system.password_reset', username: 'setup', targetType: 'user', targetId: user.id, details: { targetUsername: username } });
      return { ok: true, message: 'Kata sandi "' + username + '" sudah diganti dan akun diaktifkan.' };
    } finally {
      Props_.remove(P.RESET_PASSWORD);
      Props_.remove(P.RESET_USERNAME);
    }
  }

  return { run: run, hasSuperadmin: hasSuperadmin, createFirstSuperadmin: createFirstSuperadmin, resetPasswordFromProperties: resetPasswordFromProperties };
})();
