/**
 * Titik masuk aplikasi.
 *
 * - doGet: menampilkan aplikasi web (HtmlService).
 * - api:   satu-satunya fungsi yang dipanggil frontend lewat google.script.run.
 *          Setiap aksi punya aturan akses yang diperiksa di sini, bukan di frontend.
 * - doPost: endpoint HTTP untuk AI Worker (lihat WorkerService.js).
 */

function doGet() {
  Db_.resetCache();
  return HtmlService.createTemplateFromFile('client/Index')
    .evaluate()
    .setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Dipakai di template HTML: <?!= include_('client/css/Base') ?> */
function include_(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

var Dashboard_ = {
  get: function (user) {
    var stats = Meetings_.stats(user);
    return {
      stats: { total: stats.total, completed: stats.completed, inProgress: stats.inProgress, failed: stats.failed },
      recent: stats.recent,
      processing: Processor_.status(),
      retentionDays: Settings_.getNumber('recording_retention_days', 30),
      maxUploadMb: Settings_.getNumber('max_upload_mb', 500)
    };
  }
};

/**
 * Daftar aksi API.
 * access: 'public' | 'session' (boleh walau wajib ganti kata sandi) | 'user' | 'superadmin'
 */
var Routes_ = {
  'app.config': { access: 'public', run: function () {
    return { appName: APP_NAME, version: APP_VERSION, ready: !!Props_.get(Config_.PROPS.SPREADSHEET_ID) && Setup_.hasSuperadmin() };
  } },
  'auth.login': { access: 'public', run: function (ctx, p) { return Auth_.login(p); } },

  'auth.me': { access: 'session', run: function (ctx) { return { user: Users_.publicView(ctx.user) }; } },
  'auth.logout': { access: 'session', run: function (ctx) { return Auth_.logout(ctx.token); } },
  'auth.changePassword': { access: 'session', run: function (ctx, p) { return Auth_.changePassword(ctx, p); } },

  'dashboard.get': { access: 'user', run: function (ctx) { return Dashboard_.get(ctx.user); } },
  'meetings.list': { access: 'user', run: function (ctx, p) { return Meetings_.list(ctx.user, p); } },
  'meetings.get': { access: 'user', run: function (ctx, p) { return Meetings_.detail(ctx.user, p && p.id); } },
  'meetings.startUpload': { access: 'user', run: function (ctx, p) { return Meetings_.startUpload(ctx.user, p); } },
  'meetings.uploadChunk': { access: 'user', run: function (ctx, p) { return Meetings_.uploadChunk(ctx.user, p); } },
  'meetings.cancelUpload': { access: 'user', run: function (ctx, p) { return Meetings_.cancelUpload(ctx.user, p); } },
  'meetings.download': { access: 'user', run: function (ctx, p) { return Meetings_.download(ctx.user, p); } },
  'meetings.result': { access: 'user', run: function (ctx, p) { return Results_.get(ctx.user, p && p.id); } },
  'meetings.saveResult': { access: 'user', run: function (ctx, p) { return Results_.update(ctx.user, p); } },
  'meetings.export': { access: 'user', run: function (ctx, p) { return Meetings_.exportMom(ctx.user, p); } },
  'meetings.retry': { access: 'user', run: function (ctx, p) { return Processor_.retry(ctx.user, p && p.id); } },

  'users.list': { access: 'superadmin', run: function () { return Users_.list(); } },
  'users.create': { access: 'superadmin', run: function (ctx, p) { return Users_.create(ctx.user, p); } },
  'users.update': { access: 'superadmin', run: function (ctx, p) { return Users_.update(ctx.user, p); } },
  'users.resetPassword': { access: 'superadmin', run: function (ctx, p) { return Users_.resetPassword(ctx.user, p); } },

  'templates.list': { access: 'superadmin', run: function () { return Templates_.list(); } },
  'templates.upload': { access: 'superadmin', run: function (ctx, p) { return Templates_.upload(ctx.user, p); } },
  'templates.update': { access: 'superadmin', run: function (ctx, p) { return Templates_.update(ctx.user, p); } },
  'templates.setActive': { access: 'superadmin', run: function (ctx, p) { return Templates_.setActive(ctx.user, p); } },
  'templates.setDefault': { access: 'superadmin', run: function (ctx, p) { return Templates_.setDefault(ctx.user, p); } },
  'templates.replaceFile': { access: 'superadmin', run: function (ctx, p) { return Templates_.replaceFile(ctx.user, p); } },
  'templates.remove': { access: 'superadmin', run: function (ctx, p) { return Templates_.remove(ctx.user, p); } },
  'templates.analyze': { access: 'superadmin', run: function (ctx, p) { return Templates_.analyze(ctx.user, p); } },
  'templates.detail': { access: 'superadmin', run: function (ctx, p) { return Templates_.detail(p); } },
  'templates.options': { access: 'user', run: function (ctx, p) { return Templates_.options(ctx.user, p); } },
  'templates.uploadLogo': { access: 'superadmin', run: function (ctx, p) { return Templates_.uploadLogo(ctx.user, p); } },

  'logs.list': { access: 'superadmin', run: function (ctx, p) { return Log_.list(p); } },
  'settings.list': { access: 'superadmin', run: function () { return { settings: Settings_.listEditable() }; } },
  'settings.update': { access: 'superadmin', run: function (ctx, p) { return Settings_.update(ctx.user, p); } }
};

/**
 * Dipanggil dari browser: google.script.run.api({action, token, payload}).
 * Selalu mengembalikan {ok:true, data} atau {ok:false, error:{code, message}}.
 * Detail error internal tidak pernah dikirim ke browser.
 */
function api(request) {
  try {
    Db_.resetCache();
    request = request || {};
    var route = Object.prototype.hasOwnProperty.call(Routes_, request.action) ? Routes_[request.action] : null;
    if (!route) throw new AppError_('unknown_action', 'Permintaan tidak dikenal.');

    var ctx = null;
    if (route.access !== 'public') {
      ctx = Auth_.requireSession(request.token);
      var mustChange = Util_.toBool(ctx.user.mustChangePassword);
      if (route.access !== 'session' && mustChange) {
        throw new AppError_('password_change_required', 'Ganti kata sandi sementara Anda terlebih dahulu.');
      }
      if (route.access === 'superadmin' && ctx.user.role !== Config_.ROLES.SUPERADMIN) {
        throw new AppError_('forbidden', 'Anda tidak memiliki akses untuk tindakan ini.');
      }
    }
    return { ok: true, data: route.run(ctx, request.payload || {}) };
  } catch (e) {
    return errorResponse_(e);
  }
}

function errorResponse_(e) {
  if (e instanceof AppError_) return { ok: false, error: { code: e.code, message: e.message } };
  console.error('Unhandled error: ' + (e && e.stack ? e.stack : e));
  return { ok: false, error: { code: 'internal_error', message: 'Terjadi kesalahan pada server. Coba lagi beberapa saat lagi.' } };
}

/**
 * Endpoint HTTP POST. Respons selalu HTTP 200 (batasan Apps Script); cek field "ok".
 * - Body dengan "apiKey": AI Worker opsional (lihat docs/AI-WORKER.md).
 * - Body dengan "action": API aplikasi yang sama dengan google.script.run, dipakai
 *   frontend yang di-hosting di luar Apps Script (GitHub Pages). Lihat docs/GITHUB-PAGES.md.
 */
function doPost(e) {
  var result;
  try {
    Db_.resetCache();
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body && typeof body === 'object' && !body.apiKey && typeof body.action === 'string') {
      return ContentService.createTextOutput(JSON.stringify(api(body))).setMimeType(ContentService.MimeType.JSON);
    }
    result = { ok: true, data: Worker_.handle(body) };
  } catch (err) {
    result = err instanceof SyntaxError
      ? { ok: false, error: { code: 'invalid_json', message: 'Body harus JSON.' } }
      : errorResponse_(err);
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}
