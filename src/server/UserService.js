/** Manajemen akun. Semua fungsi di sini dipanggil setelah role Superadmin diverifikasi di Api.js. */
var Users_ = (function () {
  var USERNAME_RE = /^[a-z0-9](?:[a-z0-9._-]{1,30})[a-z0-9]$/;

  function publicView(u) {
    return {
      id: u.id,
      username: u.username,
      fullName: u.fullName,
      jobTitle: u.jobTitle,
      role: u.role,
      status: u.status,
      mustChangePassword: Util_.toBool(u.mustChangePassword),
      lastLoginAt: u.lastLoginAt,
      createdAt: u.createdAt,
      updatedAt: u.updatedAt
    };
  }

  function validateUsername(raw) {
    var username = Auth_.normalizeUsername(raw);
    if (!USERNAME_RE.test(username)) {
      throw new AppError_('validation_error',
        'Username 3 sampai 32 karakter, hanya huruf kecil, angka, titik, garis bawah, atau tanda hubung.');
    }
    return username;
  }

  function validateName(raw, field, required, max) {
    var value = Util_.trimString(raw, 1000);
    if (required && !value) throw new AppError_('validation_error', field + ' wajib diisi.');
    if (value.length > max) throw new AppError_('validation_error', field + ' maksimal ' + max + ' karakter.');
    return value;
  }

  function list() {
    var items = Db_.readAll('Users').map(publicView);
    items.sort(function (a, b) { return a.createdAt < b.createdAt ? -1 : 1; });
    return { items: items, total: items.length, maxAccounts: Config_.MAX_ACCOUNTS };
  }

  /**
   * Membuat akun role User dengan kata sandi sementara. Kata sandi sementara dikembalikan
   * sekali saja ke Superadmin dan wajib diganti saat user pertama kali masuk.
   * Batas akun diperiksa di dalam lock agar dua permintaan bersamaan tidak melewati batas.
   */
  function create(actor, payload) {
    payload = payload || {};
    var username = validateUsername(payload.username);
    var fullName = validateName(payload.fullName, 'Nama', true, 100);
    var jobTitle = validateName(payload.jobTitle, 'Jabatan', false, 100);
    var tempPassword = Password_.temporary();
    var passwordHash = Password_.hash(tempPassword);

    var user = Db_.withLock(function () {
      var all = Db_.readAll('Users');
      if (all.length >= Config_.MAX_ACCOUNTS) {
        throw new AppError_('account_limit_reached', 'Jumlah akun sudah mencapai batas ' + Config_.MAX_ACCOUNTS + ' akun.');
      }
      if (all.some(function (u) { return u.username === username; })) {
        throw new AppError_('username_taken', 'Username sudah dipakai.');
      }
      var now = Util_.nowIso();
      return Db_.insert('Users', {
        id: Util_.uuid(),
        username: username,
        passwordHash: passwordHash,
        fullName: fullName,
        jobTitle: jobTitle,
        role: Config_.ROLES.USER,
        status: Config_.USER_STATUS.ACTIVE,
        mustChangePassword: 'true',
        sessionVersion: '1',
        lastLoginAt: '',
        createdAt: now,
        createdBy: actor.id,
        updatedAt: now
      });
    });
    Log_.write({ action: 'user.created', userId: actor.id, username: actor.username, targetType: 'user', targetId: user.id, details: { newUsername: username } });
    return { user: publicView(user), temporaryPassword: tempPassword };
  }

  /** Ubah nama, jabatan, atau status aktif. Username tidak diubah di fase ini. */
  function update(actor, payload) {
    payload = payload || {};
    var target = Db_.findById('Users', payload.id);
    if (!target) throw new AppError_('not_found', 'Akun tidak ditemukan.');

    var patch = {};
    var changed = [];
    if (payload.fullName !== undefined) {
      patch.fullName = validateName(payload.fullName, 'Nama', true, 100);
      if (patch.fullName !== target.fullName) changed.push('fullName');
    }
    if (payload.jobTitle !== undefined) {
      patch.jobTitle = validateName(payload.jobTitle, 'Jabatan', false, 100);
      if (patch.jobTitle !== target.jobTitle) changed.push('jobTitle');
    }
    var statusAction = null;
    if (payload.status !== undefined) {
      var status = payload.status;
      if (status !== Config_.USER_STATUS.ACTIVE && status !== Config_.USER_STATUS.INACTIVE) {
        throw new AppError_('validation_error', 'Status akun tidak valid.');
      }
      if (status !== target.status) {
        if (target.id === actor.id) throw new AppError_('forbidden', 'Anda tidak dapat menonaktifkan akun sendiri.');
        if (target.role === Config_.ROLES.SUPERADMIN && status === Config_.USER_STATUS.INACTIVE) {
          var activeAdmins = Db_.readAll('Users').filter(function (u) {
            return u.role === Config_.ROLES.SUPERADMIN && u.status === Config_.USER_STATUS.ACTIVE;
          });
          if (activeAdmins.length <= 1) throw new AppError_('forbidden', 'Harus ada minimal satu Superadmin aktif.');
        }
        patch.status = status;
        statusAction = status === Config_.USER_STATUS.ACTIVE ? 'user.activated' : 'user.deactivated';
      }
    }
    if (!changed.length && !statusAction) return { user: publicView(target) };

    patch.updatedAt = Util_.nowIso();
    var updated = Db_.withLock(function () {
      if (statusAction) {
        // Menaikkan sessionVersion mengakhiri semua sesi akun. Dibaca di dalam lock agar tidak basi.
        patch.sessionVersion = String(Util_.toInt(Db_.findById('Users', target.id).sessionVersion, 1) + 1);
      }
      return Db_.update('Users', target.id, patch);
    });
    if (changed.length) {
      Log_.write({ action: 'user.updated', userId: actor.id, username: actor.username, targetType: 'user', targetId: target.id, details: { fields: changed, targetUsername: target.username } });
    }
    if (statusAction) {
      Log_.write({ action: statusAction, userId: actor.id, username: actor.username, targetType: 'user', targetId: target.id, details: { targetUsername: target.username } });
    }
    return { user: publicView(updated) };
  }

  function resetPassword(actor, payload) {
    var target = Db_.findById('Users', payload && payload.id);
    if (!target) throw new AppError_('not_found', 'Akun tidak ditemukan.');
    if (target.id === actor.id) {
      throw new AppError_('forbidden', 'Untuk akun sendiri, gunakan menu Ganti kata sandi di halaman Profil.');
    }
    var tempPassword = Password_.temporary();
    // Hashing sengaja lambat; dikerjakan di luar lock agar pengguna lain tidak tertahan.
    var passwordHash = Password_.hash(tempPassword);
    var updated = Db_.withLock(function () {
      return Db_.update('Users', target.id, {
        passwordHash: passwordHash,
        mustChangePassword: 'true',
        sessionVersion: String(Util_.toInt(Db_.findById('Users', target.id).sessionVersion, 1) + 1),
        updatedAt: Util_.nowIso()
      });
    });
    Log_.write({ action: 'user.password_reset', userId: actor.id, username: actor.username, targetType: 'user', targetId: target.id, details: { targetUsername: target.username } });
    return { user: publicView(updated), temporaryPassword: tempPassword };
  }

  /** Peta id -> nama untuk menampilkan pemilik meeting. */
  function nameMap() {
    var map = {};
    Db_.readAll('Users').forEach(function (u) { map[u.id] = u.fullName || u.username; });
    return map;
  }

  return {
    publicView: publicView,
    validateUsername: validateUsername,
    list: list,
    create: create,
    update: update,
    resetPassword: resetPassword,
    nameMap: nameMap
  };
})();
