/** Pengaturan sistem di sheet SystemSettings. */
var Settings_ = (function () {
  function rows() { return Db_.readAll('SystemSettings'); }

  function get(key) {
    var row = rows().filter(function (r) { return r.key === key; })[0];
    return row ? row.value : '';
  }

  function getNumber(key, fallback) {
    return Util_.toInt(get(key), fallback);
  }

  /** Simpan nilai tanpa activity log (dipakai heartbeat AI Worker). */
  function setSystemValue(key, value) {
    var row = rows().filter(function (r) { return r.key === key; })[0];
    var now = Util_.nowIso();
    if (row) Db_.update('SystemSettings', row.id, { value: String(value), updatedAt: now, updatedBy: 'system' });
    else Db_.insert('SystemSettings', { id: Util_.uuid(), key: key, value: String(value), description: '', updatedAt: now, updatedBy: 'system' });
  }

  function listEditable() {
    return rows()
      .filter(function (r) { return Config_.EDITABLE_SETTINGS[r.key]; })
      .map(function (r) {
        var rule = Config_.EDITABLE_SETTINGS[r.key];
        return { key: r.key, value: r.value, description: r.description, min: rule.min, max: rule.max, updatedAt: r.updatedAt };
      });
  }

  function update(actor, payload) {
    payload = payload || {};
    var rule = Config_.EDITABLE_SETTINGS[payload.key];
    if (!rule) throw new AppError_('validation_error', 'Pengaturan ini tidak dapat diubah.');
    var value = Util_.toInt(payload.value, NaN);
    if (isNaN(value) || String(payload.value).trim() !== String(value) || value < rule.min || value > rule.max) {
      throw new AppError_('validation_error', 'Nilai harus bilangan bulat antara ' + rule.min + ' dan ' + rule.max + '.');
    }
    var row = rows().filter(function (r) { return r.key === payload.key; })[0];
    if (!row) throw new AppError_('not_configured', 'Pengaturan belum tersedia. Jalankan fungsi setup.');
    var previous = row.value;
    Db_.withLock(function () {
      Db_.update('SystemSettings', row.id, { value: String(value), updatedAt: Util_.nowIso(), updatedBy: actor.id });
    });
    Log_.write({ action: 'settings.updated', userId: actor.id, username: actor.username, targetType: 'setting', targetId: '', details: { key: payload.key, from: previous, to: String(value) } });
    return { settings: listEditable() };
  }

  return { get: get, getNumber: getNumber, setSystemValue: setSystemValue, listEditable: listEditable, update: update };
})();
