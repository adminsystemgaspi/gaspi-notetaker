/**
 * Activity log. Tidak pernah menyimpan kata sandi, token, isi transkrip, atau isi meeting.
 * Detail disanitasi: kunci yang mengandung kata sensitif dibuang, teks dipotong.
 */
var Log_ = (function () {
  var SENSITIVE = ['password', 'token', 'secret', 'hash', 'apikey', 'api_key', 'content', 'transcript', 'base64', 'data'];
  var MAX_STRING = 200;

  function isSensitive(key) {
    var k = String(key).toLowerCase();
    for (var i = 0; i < SENSITIVE.length; i++) if (k.indexOf(SENSITIVE[i]) !== -1) return true;
    return false;
  }

  function sanitize(value, depth) {
    depth = depth || 0;
    if (depth > 3 || value === null || value === undefined) return null;
    if (Array.isArray(value)) return value.slice(0, 20).map(function (v) { return sanitize(v, depth + 1); });
    if (typeof value === 'object') {
      var out = {};
      Object.keys(value).forEach(function (k) { if (!isSensitive(k)) out[k] = sanitize(value[k], depth + 1); });
      return out;
    }
    if (typeof value === 'string') return value.slice(0, MAX_STRING);
    if (typeof value === 'number' || typeof value === 'boolean') return value;
    return String(value).slice(0, MAX_STRING);
  }

  /** Mencatat aktivitas. Kegagalan menulis log tidak boleh menggagalkan aksi utama. */
  function write(entry) {
    try {
      Db_.insert('ActivityLogs', {
        id: Util_.uuid(),
        timestamp: Util_.nowIso(),
        userId: entry.userId || '',
        username: entry.username || '',
        action: entry.action,
        status: entry.status || 'success',
        targetType: entry.targetType || '',
        targetId: entry.targetId || '',
        details: JSON.stringify(sanitize(entry.details || {}))
      });
    } catch (e) {
      console.error('Gagal menulis activity log: ' + (e && e.message));
    }
  }

  function parseDetails(raw) {
    try { return JSON.parse(raw || '{}'); } catch (e) { return {}; }
  }

  /** Filter: action (awalan, mis. "auth." atau kode lengkap), dateFrom/dateTo (YYYY-MM-DD, WIB), userId. */
  function list(filters) {
    filters = filters || {};
    var limit = Math.min(Math.max(Util_.toInt(filters.limit, 50), 1), 200);
    var offset = Math.max(Util_.toInt(filters.offset, 0), 0);
    var from = filters.dateFrom && Util_.isIsoDate(filters.dateFrom) ? new Date(filters.dateFrom + 'T00:00:00+07:00').getTime() : null;
    var to = filters.dateTo && Util_.isIsoDate(filters.dateTo) ? new Date(filters.dateTo + 'T23:59:59.999+07:00').getTime() : null;
    var action = Util_.trimString(filters.action, 64);
    var status = Util_.trimString(filters.status, 20);

    var rows = Db_.readAll('ActivityLogs').filter(function (r) {
      if (action && r.action !== action && r.action.indexOf(action.replace(/\.$/, '') + '.') !== 0) return false;
      if (status && r.status !== status) return false;
      if (filters.userId && r.userId !== filters.userId) return false;
      var t = new Date(r.timestamp).getTime();
      if (from !== null && t < from) return false;
      if (to !== null && t > to) return false;
      return true;
    });
    rows.sort(function (a, b) { return a.timestamp < b.timestamp ? 1 : a.timestamp > b.timestamp ? -1 : 0; });
    return {
      total: rows.length,
      limit: limit,
      offset: offset,
      items: rows.slice(offset, offset + limit).map(function (r) {
        return {
          id: r.id, timestamp: r.timestamp, userId: r.userId, username: r.username,
          action: r.action, status: r.status, targetType: r.targetType, targetId: r.targetId,
          details: parseDetails(r.details)
        };
      })
    };
  }

  return { write: write, list: list, sanitize: sanitize };
})();
