/**
 * Login, sesi, dan pembatasan percobaan login.
 *
 * Sesi disimpan di CacheService (sisi server), bukan di browser:
 * - Browser hanya memegang token acak di memori halaman (tidak di localStorage/cookie).
 * - Cache menyimpan hash token, bukan token aslinya.
 * - Setiap request membaca ulang data user dari sheet. Bila akun dinonaktifkan atau
 *   kata sandinya di-reset, sessionVersion berubah dan semua sesi lama otomatis tidak berlaku.
 */
var Auth_ = (function () {
  var SESSION_PREFIX = 'sess:';
  var FAIL_PREFIX = 'loginfail:';

  function cache() { return CacheService.getScriptCache(); }

  function sessionKey(token) { return SESSION_PREFIX + Util_.sha256Hex(String(token)); }

  function normalizeUsername(value) { return String(value || '').trim().toLowerCase(); }

  function unauthenticated(message) {
    return new AppError_('unauthenticated', message || 'Sesi Anda berakhir. Silakan masuk kembali.');
  }

  // ---------- Rate limiting ----------

  function failureState(username) {
    var raw = cache().get(FAIL_PREFIX + username);
    if (!raw) return { count: 0, firstAt: 0 };
    try { return JSON.parse(raw); } catch (e) { return { count: 0, firstAt: 0 }; }
  }

  function minutesUntilAllowed(username) {
    var state = failureState(username);
    if (state.count < Config_.LOGIN_LIMIT.MAX_FAILURES) return 0;
    var until = state.firstAt + Config_.LOGIN_LIMIT.WINDOW_MINUTES * 60000;
    var ms = until - Date.now();
    return ms > 0 ? Math.ceil(ms / 60000) : 0;
  }

  function recordFailure(username) {
    var state = failureState(username);
    var windowMs = Config_.LOGIN_LIMIT.WINDOW_MINUTES * 60000;
    if (!state.firstAt || Date.now() - state.firstAt > windowMs) state = { count: 0, firstAt: Date.now() };
    state.count += 1;
    var ttl = Math.max(1, Math.ceil((state.firstAt + windowMs - Date.now()) / 1000));
    cache().put(FAIL_PREFIX + username, JSON.stringify(state), ttl);
  }

  function clearFailures(username) { cache().remove(FAIL_PREFIX + username); }

  // ---------- Sesi ----------

  function createSession(user) {
    var token = Util_.randomToken();
    var now = Date.now();
    var session = {
      userId: user.id,
      sessionVersion: user.sessionVersion || '1',
      createdAt: now,
      expiresAt: now + Config_.SESSION.ABSOLUTE_HOURS * 3600000
    };
    cache().put(sessionKey(token), JSON.stringify(session), Config_.SESSION.IDLE_MINUTES * 60);
    return token;
  }

  /** Validasi token dan kembalikan {user, token}. Melempar AppError bila tidak valid. */
  function requireSession(token) {
    if (!token || typeof token !== 'string' || token.length !== 64) throw unauthenticated('Silakan masuk terlebih dahulu.');
    var key = sessionKey(token);
    var raw = cache().get(key);
    if (!raw) throw unauthenticated();
    var session;
    try { session = JSON.parse(raw); } catch (e) { throw unauthenticated(); }

    if (Date.now() >= session.expiresAt) {
      cache().remove(key);
      throw unauthenticated();
    }
    var user = Db_.findById('Users', session.userId);
    if (!user || user.status !== Config_.USER_STATUS.ACTIVE || String(user.sessionVersion) !== String(session.sessionVersion)) {
      cache().remove(key);
      throw unauthenticated(user && user.status !== Config_.USER_STATUS.ACTIVE
        ? 'Akun Anda dinonaktifkan. Hubungi Superadmin.'
        : undefined);
    }
    // Perpanjang masa idle, tetapi tidak melewati batas absolut.
    var remainingSec = Math.floor((session.expiresAt - Date.now()) / 1000);
    cache().put(key, raw, Math.max(1, Math.min(Config_.SESSION.IDLE_MINUTES * 60, remainingSec)));
    return { user: user, token: token };
  }

  // ---------- Operasi publik ----------

  function dummyHash() {
    return 'pbkdf2_sha256$' + Password_.iterations() + '$' + new Array(33).join('0') + '$' + new Array(65).join('0');
  }

  function login(payload) {
    payload = payload || {};
    var username = normalizeUsername(payload.username);
    var password = String(payload.password || '');
    if (!username || !password) throw new AppError_('validation_error', 'Username dan kata sandi wajib diisi.');
    if (username.length > 64 || password.length > 256) throw new AppError_('invalid_credentials', 'Username atau kata sandi salah.');

    var wait = minutesUntilAllowed(username);
    if (wait > 0) {
      Log_.write({ action: 'auth.login_blocked', status: 'failure', username: username, details: { retryAfterMinutes: wait } });
      throw new AppError_('too_many_attempts', 'Terlalu banyak percobaan masuk. Coba lagi dalam ' + wait + ' menit.');
    }

    var user = Db_.findWhere('Users', function (u) { return u.username === username; })[0] || null;
    // Tetap jalankan verifikasi walau user tidak ada, agar waktu respons tidak membocorkan username.
    var ok = Password_.verify(user ? user.passwordHash : dummyHash(), password);

    if (!user || !ok) {
      recordFailure(username);
      Log_.write({
        action: 'auth.login_failed', status: 'failure',
        userId: user ? user.id : '', username: user ? user.username : '',
        details: { reason: user ? 'wrong_password' : 'unknown_user' }
      });
      throw new AppError_('invalid_credentials', 'Username atau kata sandi salah.');
    }
    if (user.status !== Config_.USER_STATUS.ACTIVE) {
      Log_.write({ action: 'auth.login_failed', status: 'failure', userId: user.id, username: user.username, details: { reason: 'inactive_account' } });
      throw new AppError_('account_inactive', 'Akun Anda sedang dinonaktifkan. Hubungi Superadmin.');
    }

    clearFailures(username);
    var patch = { lastLoginAt: Util_.nowIso() };
    if (Password_.needsRehash(user.passwordHash)) patch.passwordHash = Password_.hash(password);
    user = Db_.withLock(function () { return Db_.update('Users', user.id, patch); });

    var token = createSession(user);
    Log_.write({ action: 'auth.login', userId: user.id, username: user.username });
    return { token: token, user: Users_.publicView(user) };
  }

  function logout(token) {
    var ctx;
    try { ctx = requireSession(token); } catch (e) { return { ok: true }; }
    cache().remove(sessionKey(token));
    Log_.write({ action: 'auth.logout', userId: ctx.user.id, username: ctx.user.username });
    return { ok: true };
  }

  function changePassword(ctx, payload) {
    payload = payload || {};
    var current = String(payload.currentPassword || '');
    var next = String(payload.newPassword || '');
    var user = ctx.user;
    if (!Password_.verify(user.passwordHash, current)) {
      Log_.write({ action: 'auth.password_change_failed', status: 'failure', userId: user.id, username: user.username, details: { reason: 'wrong_current_password' } });
      throw new AppError_('wrong_current_password', 'Kata sandi saat ini salah.');
    }
    var policy = Password_.policyError(next, user.username);
    if (policy) throw new AppError_('weak_password', policy);
    if (next === current) throw new AppError_('same_password', 'Kata sandi baru harus berbeda dari yang lama.');

    var passwordHash = Password_.hash(next); // di luar lock: hashing sengaja lambat
    var updated = Db_.withLock(function () {
      return Db_.update('Users', user.id, {
        passwordHash: passwordHash,
        mustChangePassword: 'false',
        sessionVersion: String(Util_.toInt(Db_.findById('Users', user.id).sessionVersion, 1) + 1),
        updatedAt: Util_.nowIso()
      });
    });
    // Semua sesi lama gugur karena sessionVersion berubah. Buat sesi baru untuk perangkat ini.
    cache().remove(sessionKey(ctx.token));
    var token = createSession(updated);
    Log_.write({ action: 'auth.password_changed', userId: user.id, username: user.username });
    return { token: token, user: Users_.publicView(updated) };
  }

  return {
    login: login,
    logout: logout,
    requireSession: requireSession,
    changePassword: changePassword,
    normalizeUsername: normalizeUsername
  };
})();
