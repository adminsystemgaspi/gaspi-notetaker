/**
 * Meeting: upload rekaman, riwayat, detail, dan unduhan hasil.
 *
 * Aturan akses (selalu diperiksa di server):
 * - User hanya dapat melihat dan mengunduh meeting miliknya.
 * - Superadmin dapat melihat seluruh meeting.
 * - Meeting milik orang lain dijawab "tidak ditemukan" agar ID tidak bisa ditebak-tebak.
 */
var Meetings_ = (function () {
  var UPLOAD_PREFIX = 'upload:';
  var UPLOAD_TTL_SECONDS = 6 * 3600;

  function canAccess(user, meeting) {
    return user.role === Config_.ROLES.SUPERADMIN || meeting.ownerId === user.id;
  }

  function getAccessible(user, meetingId) {
    var meeting = Db_.findById('Meetings', meetingId);
    if (!meeting || !canAccess(user, meeting)) throw new AppError_('not_found', 'Meeting tidak ditemukan.');
    return meeting;
  }

  function visibleMeetings(user) {
    var rows = Db_.readAll('Meetings');
    if (user.role !== Config_.ROLES.SUPERADMIN) rows = rows.filter(function (m) { return m.ownerId === user.id; });
    rows.sort(function (a, b) { return a.uploadedAt < b.uploadedAt ? 1 : a.uploadedAt > b.uploadedAt ? -1 : 0; });
    return rows;
  }

  function summaryView(m, names) {
    return {
      id: m.id,
      title: m.title,
      meetingDate: m.meetingDate,
      uploadedAt: m.uploadedAt,
      ownerId: m.ownerId,
      ownerName: names[m.ownerId] || 'Tidak diketahui',
      status: m.status,
      progressText: m.progressText || '',
      progressPercent: Util_.toInt(m.progressPercent, 0),
      hasTranscript: !!m.transcriptFileId && m.status === Config_.MEETING_STATUS.COMPLETED,
      hasMom: !!m.momFileId,
      hasResult: !!m.resultFileId
    };
  }

  function list(user, filters) {
    filters = filters || {};
    var limit = Math.min(Math.max(Util_.toInt(filters.limit, 20), 1), 100);
    var offset = Math.max(Util_.toInt(filters.offset, 0), 0);
    var q = Util_.trimString(filters.q, 100).toLowerCase();
    var group = filters.statusGroup || '';
    var rows = visibleMeetings(user).filter(function (m) {
      if (q && m.title.toLowerCase().indexOf(q) === -1 && m.id.toLowerCase().indexOf(q) === -1) return false;
      if (group === 'active' && Config_.ACTIVE_MEETING_STATUSES.indexOf(m.status) === -1) return false;
      if (group === 'completed' && m.status !== Config_.MEETING_STATUS.COMPLETED) return false;
      if (group === 'failed' && m.status !== Config_.MEETING_STATUS.FAILED) return false;
      return true;
    });
    var names = Users_.nameMap();
    return {
      total: rows.length,
      limit: limit,
      offset: offset,
      maxUploadMb: Settings_.getNumber('max_upload_mb', 500),
      items: rows.slice(offset, offset + limit).map(function (m) { return summaryView(m, names); })
    };
  }

  function detail(user, meetingId) {
    var m = getAccessible(user, meetingId);
    var names = Users_.nameMap();
    var queue = Db_.findWhere('ProcessingQueue', function (q) { return q.meetingId === m.id; })
      .sort(function (a, b) { return a.createdAt < b.createdAt ? 1 : -1; })[0] || null;
    var view = summaryView(m, names);
    view.recordingFileName = m.recordingFileName;
    view.recordingSizeBytes = Util_.toInt(m.recordingSizeBytes, 0);
    view.recordingMimeType = m.recordingMimeType;
    view.errorMessage = m.errorMessage;
    view.createdAt = m.createdAt;
    view.updatedAt = m.updatedAt;
    view.queue = queue ? { status: queue.status, attempts: Util_.toInt(queue.attempts, 0), lastUpdateAt: queue.lastUpdateAt } : null;
    return view;
  }

  // ---------- Upload ----------

  function validateUploadMeta(payload) {
    var title = Util_.trimString(payload.title, 1000);
    if (!title) throw new AppError_('validation_error', 'Judul meeting wajib diisi.');
    if (title.length > 200) throw new AppError_('validation_error', 'Judul meeting maksimal 200 karakter.');
    if (!Util_.isIsoDate(payload.meetingDate)) throw new AppError_('validation_error', 'Tanggal meeting tidak valid.');

    var fileName = Util_.safeFileName(payload.fileName);
    var ext = Util_.fileExtension(fileName);
    if (Config_.UPLOAD.ALLOWED_AUDIO_EXTENSIONS.indexOf(ext) === -1) {
      throw new AppError_('validation_error', 'Format file belum didukung. Gunakan ' + Config_.UPLOAD.ALLOWED_AUDIO_EXTENSIONS.join(', ') + '.');
    }
    var size = Util_.toInt(payload.sizeBytes, 0);
    var maxMb = Settings_.getNumber('max_upload_mb', 500);
    if (size <= 0) throw new AppError_('validation_error', 'File kosong tidak dapat diunggah.');
    if (size > maxMb * 1024 * 1024) throw new AppError_('validation_error', 'Ukuran file melebihi batas ' + maxMb + ' MB.');

    var mime = String(payload.mimeType || '');
    if (!/^(audio|video)\/[a-z0-9.+-]+$/i.test(mime)) mime = 'application/octet-stream';
    return { title: title, meetingDate: payload.meetingDate, fileName: fileName, size: size, mimeType: mime };
  }

  function startUpload(user, payload) {
    var meta = validateUploadMeta(payload || {});
    var meetingId = Util_.meetingId();
    var driveName = meetingId + '.' + Util_.fileExtension(meta.fileName);
    var sessionUrl = Drive_.startResumable('RECORDINGS', driveName, meta.mimeType, meta.size);
    var uploadId = Util_.randomToken();
    var state = {
      userId: user.id, meetingId: meetingId, sessionUrl: sessionUrl, received: 0,
      title: meta.title, meetingDate: meta.meetingDate, fileName: meta.fileName, size: meta.size, mimeType: meta.mimeType
    };
    CacheService.getScriptCache().put(UPLOAD_PREFIX + uploadId, JSON.stringify(state), UPLOAD_TTL_SECONDS);
    return { uploadId: uploadId, chunkBytes: Config_.UPLOAD.CHUNK_BYTES, meetingId: meetingId };
  }

  function loadUpload(user, uploadId) {
    var raw = CacheService.getScriptCache().get(UPLOAD_PREFIX + String(uploadId || ''));
    if (!raw) throw new AppError_('upload_expired', 'Sesi unggah sudah berakhir. Silakan unggah ulang.');
    var state = JSON.parse(raw);
    if (state.userId !== user.id) throw new AppError_('upload_expired', 'Sesi unggah sudah berakhir. Silakan unggah ulang.');
    return state;
  }

  function uploadChunk(user, payload) {
    payload = payload || {};
    var state = loadUpload(user, payload.uploadId);
    var offset = Util_.toInt(payload.offset, -1);
    if (offset !== state.received) throw new AppError_('upload_out_of_order', 'Urutan potongan file tidak sesuai. Unggah ulang file.');
    var bytes = Utilities.base64Decode(String(payload.data || ''));
    var isLast = offset + bytes.length === state.size;
    if (!bytes.length || offset + bytes.length > state.size) throw new AppError_('validation_error', 'Potongan file tidak valid.');
    if (!isLast && bytes.length % (256 * 1024) !== 0) throw new AppError_('validation_error', 'Ukuran potongan file tidak valid.');

    var result = Drive_.uploadChunk(state.sessionUrl, bytes, offset, state.size);
    state.received = offset + bytes.length;
    var cache = CacheService.getScriptCache();

    if (!result.done) {
      if (isLast) throw new AppError_('upload_failed', 'Google Drive belum menerima file secara utuh. Coba unggah ulang.');
      cache.put(UPLOAD_PREFIX + payload.uploadId, JSON.stringify(state), UPLOAD_TTL_SECONDS);
      return { done: false, received: state.received };
    }

    cache.remove(UPLOAD_PREFIX + payload.uploadId);
    var now = Util_.nowIso();
    var meeting = {
      id: state.meetingId,
      title: state.title,
      meetingDate: state.meetingDate,
      ownerId: user.id,
      status: Config_.MEETING_STATUS.QUEUED,
      progressText: 'Menunggu giliran diproses',
      uploadedAt: now,
      recordingFileId: result.fileId,
      recordingFileName: state.fileName,
      recordingMimeType: state.mimeType,
      recordingSizeBytes: String(state.size),
      transcriptFileId: '', momFileId: '', templateId: '', errorMessage: '',
      createdAt: now, updatedAt: now
    };
    Db_.insert('Meetings', meeting);
    Db_.insert('ProcessingQueue', {
      id: Util_.uuid(), meetingId: meeting.id, status: Config_.QUEUE_STATUS.PENDING, attempts: '0',
      workerId: '', claimedAt: '', lastUpdateAt: now, errorMessage: '', createdAt: now, updatedAt: now, stage: 'upload'
    });
    // Mulai pemrosesan otomatis segera (trigger berkala tetap menjadi cadangan).
    Processor_.kick();
    Log_.write({
      action: 'meeting.uploaded', userId: user.id, username: user.username, targetType: 'meeting', targetId: meeting.id,
      details: { sizeBytes: state.size, extension: Util_.fileExtension(state.fileName) }
    });
    return { done: true, received: state.received, meeting: summaryView(meeting, Users_.nameMap()) };
  }

  function cancelUpload(user, payload) {
    var state;
    try { state = loadUpload(user, payload && payload.uploadId); } catch (e) { return { ok: true }; }
    Drive_.cancelResumable(state.sessionUrl);
    CacheService.getScriptCache().remove(UPLOAD_PREFIX + payload.uploadId);
    return { ok: true };
  }

  function download(user, payload) {
    payload = payload || {};
    var m = getAccessible(user, payload.meetingId);
    var fileId = payload.kind === 'transcript' ? m.transcriptFileId : payload.kind === 'mom' ? m.momFileId : '';
    if (!fileId) throw new AppError_('not_found', 'File belum tersedia.');
    var file = Drive_.readForDownload(fileId);
    Log_.write({ action: 'meeting.downloaded', userId: user.id, username: user.username, targetType: 'meeting', targetId: m.id, details: { kind: payload.kind } });
    return file;
  }

  /**
   * Export MoM dengan template pilihan (per export, tidak mengubah template default).
   * Mengembalikan file DOCX baru untuk diunduh.
   */
  function exportMom(user, payload) {
    payload = payload || {};
    var m = getAccessible(user, payload.meetingId);
    if (m.status !== Config_.MEETING_STATUS.COMPLETED || !m.resultFileId) {
      throw new AppError_('not_ready', 'Hasil meeting belum selesai diproses.');
    }
    var r = Docx_.generateForMeeting(m, String(payload.templateId || ''));
    Log_.write({ action: 'meeting.exported', userId: user.id, username: user.username, targetType: 'meeting', targetId: m.id, details: { templateId: r.templateId || 'builtin', template: r.templateName, mode: r.fillMode } });
    var file = Drive_.readForDownload(r.fileId);
    file.templateName = r.templateName;
    file.templateId = r.templateId || Templates_.BUILTIN_ID;
    file.appended = r.report ? r.report.appended : [];
    return file;
  }

  /** Ringkasan untuk dashboard. Angka dihitung dari sheet sesuai hak akses user. */
  function stats(user) {
    var rows = visibleMeetings(user);
    var s = { total: rows.length, completed: 0, inProgress: 0, failed: 0 };
    rows.forEach(function (m) {
      if (m.status === Config_.MEETING_STATUS.COMPLETED) s.completed++;
      else if (m.status === Config_.MEETING_STATUS.FAILED) s.failed++;
      else if (Config_.ACTIVE_MEETING_STATUSES.indexOf(m.status) !== -1) s.inProgress++;
    });
    var names = Users_.nameMap();
    s.recent = rows.slice(0, 5).map(function (m) { return summaryView(m, names); });
    return s;
  }

  return {
    list: list,
    detail: detail,
    startUpload: startUpload,
    uploadChunk: uploadChunk,
    cancelUpload: cancelUpload,
    download: download,
    stats: stats,
    canAccess: canAccess,
    exportMom: exportMom
  };
})();
