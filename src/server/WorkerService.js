/**
 * API untuk AI Worker (Python, berjalan di komputer kantor).
 *
 * Worker memanggil Web App lewat HTTP POST (doPost) dengan body JSON:
 *   { "apiKey": "...", "action": "heartbeat", "workerId": "pc-kantor-1", ... }
 * apiKey dibandingkan dengan Script Property WORKER_API_KEY.
 * Protokol lengkap ada di docs/AI-WORKER.md.
 *
 * Status "online" di dashboard dihitung dari heartbeat terakhir yang benar-benar diterima.
 */
var Worker_ = (function () {
  var WORKER_STATUSES = ['preprocessing', 'transcribing', 'diarizing', 'summarizing', 'awaiting_review', 'generating_document'];
  var MAX_CHUNK = 8 * 1024 * 1024;
  var MAX_RESULT_BYTES = 25 * 1024 * 1024;

  function authenticate(body) {
    var expected = Props_.get(Config_.PROPS.WORKER_API_KEY);
    if (!expected || expected.length < 32) throw new AppError_('not_configured', 'WORKER_API_KEY belum diatur.');
    if (!Util_.safeEqual(String(body.apiKey || ''), expected)) throw new AppError_('unauthorized', 'API key tidak valid.');
    var workerId = Util_.trimString(body.workerId, 100);
    if (!/^[A-Za-z0-9._-]{1,100}$/.test(workerId)) throw new AppError_('validation_error', 'workerId tidak valid.');
    return workerId;
  }

  function recordHeartbeat(workerId, version) {
    Settings_.setSystemValue('worker_last_heartbeat_at', Util_.nowIso());
    Settings_.setSystemValue('worker_last_heartbeat_id', workerId);
    Settings_.setSystemValue('worker_last_heartbeat_version', Util_.trimString(version, 50));
  }

  function claimedQueue(workerId, queueId) {
    var q = Db_.findById('ProcessingQueue', queueId);
    if (!q) throw new AppError_('not_found', 'Antrean tidak ditemukan.');
    if (q.status !== Config_.QUEUE_STATUS.CLAIMED || q.workerId !== workerId) {
      throw new AppError_('conflict', 'Antrean ini tidak sedang dikerjakan oleh worker ini.');
    }
    return q;
  }

  function touchQueue(q, patch) {
    patch.lastUpdateAt = Util_.nowIso();
    patch.updatedAt = patch.lastUpdateAt;
    return Db_.update('ProcessingQueue', q.id, patch);
  }

  function setMeeting(meetingId, patch) {
    patch.updatedAt = Util_.nowIso();
    return Db_.update('Meetings', meetingId, patch);
  }

  function workerLog(action, workerId, meetingId, details, status) {
    Log_.write({ action: action, status: status || 'success', username: 'ai-worker:' + workerId, targetType: 'meeting', targetId: meetingId, details: details || {} });
  }

  var handlers = {
    heartbeat: function (workerId, body) {
      return { serverTime: Util_.nowIso() };
    },

    /** Ambil satu antrean tertua yang menunggu. Mengembalikan {job: null} bila kosong. */
    claim: function (workerId) {
      var pending = Db_.findWhere('ProcessingQueue', function (q) { return q.status === Config_.QUEUE_STATUS.PENDING; })
        .sort(function (a, b) { return a.createdAt < b.createdAt ? -1 : 1; });
      if (!pending.length) return { job: null };
      var q = pending[0];
      var now = Util_.nowIso();
      touchQueue(q, { status: Config_.QUEUE_STATUS.CLAIMED, workerId: workerId, claimedAt: now, attempts: String(Util_.toInt(q.attempts, 0) + 1), errorMessage: '' });
      var m = setMeeting(q.meetingId, { status: Config_.MEETING_STATUS.PREPROCESSING, errorMessage: '' });
      workerLog('worker.claimed', workerId, m.id);
      return {
        job: {
          queueId: q.id, meetingId: m.id, title: m.title, meetingDate: m.meetingDate,
          recording: { fileName: m.recordingFileName, mimeType: m.recordingMimeType, sizeBytes: Util_.toInt(m.recordingSizeBytes, 0) }
        }
      };
    },

    /** Unduh rekaman bertahap: offset + length (maks 8 MB per panggilan). */
    getRecordingChunk: function (workerId, body) {
      var q = claimedQueue(workerId, body.queueId);
      var m = Db_.findById('Meetings', q.meetingId);
      var size = Util_.toInt(m.recordingSizeBytes, 0);
      var offset = Util_.toInt(body.offset, -1);
      var length = Math.min(Util_.toInt(body.length, MAX_CHUNK), MAX_CHUNK);
      if (offset < 0 || offset >= size || length <= 0) throw new AppError_('validation_error', 'Rentang byte tidak valid.');
      length = Math.min(length, size - offset);
      var bytes = Drive_.readRange(m.recordingFileId, offset, length);
      return { offset: offset, length: bytes.length, totalBytes: size, data: Utilities.base64Encode(bytes) };
    },

    updateStatus: function (workerId, body) {
      var q = claimedQueue(workerId, body.queueId);
      if (WORKER_STATUSES.indexOf(body.status) === -1) throw new AppError_('validation_error', 'Status tidak dikenal.');
      touchQueue(q, {});
      setMeeting(q.meetingId, { status: body.status });
      return { meetingId: q.meetingId, status: body.status };
    },

    /** Unggah hasil: kind "transcript" (ke folder Transcripts) atau "mom" (ke Generated MoM). */
    uploadResult: function (workerId, body) {
      var q = claimedQueue(workerId, body.queueId);
      var kind = body.kind;
      if (kind !== 'transcript' && kind !== 'mom') throw new AppError_('validation_error', 'Jenis hasil tidak dikenal.');
      var bytes = Utilities.base64Decode(String(body.data || ''));
      if (!bytes.length || bytes.length > MAX_RESULT_BYTES) throw new AppError_('validation_error', 'Ukuran file hasil tidak valid.');
      var m = Db_.findById('Meetings', q.meetingId);
      var fileName = Util_.safeFileName(body.fileName || (m.id + (kind === 'mom' ? '.docx' : '.txt')));
      var mime = String(body.mimeType || (kind === 'mom' ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' : 'text/plain'));
      var file = Drive_.folder(kind === 'mom' ? 'GENERATED_MOM' : 'TRANSCRIPTS').createFile(Utilities.newBlob(bytes, mime, fileName));
      var field = kind === 'mom' ? 'momFileId' : 'transcriptFileId';
      var previous = m[field];
      var patch = {};
      patch[field] = file.getId();
      Db_.withLock(function () {
        claimedQueue(workerId, body.queueId);
        setMeeting(m.id, patch);
        touchQueue(q, {});
      });
      if (previous) Drive_.trash(previous);
      workerLog('worker.result_uploaded', workerId, m.id, { kind: kind, sizeBytes: bytes.length });
      return { meetingId: m.id, kind: kind };
    },

    complete: function (workerId, body) {
      var q = claimedQueue(workerId, body.queueId);
      var finalStatus = body.status === 'awaiting_review' ? 'awaiting_review' : Config_.MEETING_STATUS.COMPLETED;
      touchQueue(q, { status: Config_.QUEUE_STATUS.DONE });
      setMeeting(q.meetingId, { status: finalStatus, errorMessage: '' });
      workerLog('worker.completed', workerId, q.meetingId, { status: finalStatus });
      return { meetingId: q.meetingId, status: finalStatus };
    },

    /** Pesan error disimpan singkat dan tanpa isi meeting. Worker wajib menyaring pesan sendiri. */
    fail: function (workerId, body) {
      var q = claimedQueue(workerId, body.queueId);
      var message = Util_.trimString(body.errorMessage, 300) || 'Proses gagal.';
      touchQueue(q, { status: Config_.QUEUE_STATUS.FAILED, errorMessage: message });
      setMeeting(q.meetingId, { status: Config_.MEETING_STATUS.FAILED, errorMessage: message });
      workerLog('worker.failed', workerId, q.meetingId, {}, 'failure');
      return { meetingId: q.meetingId, status: Config_.MEETING_STATUS.FAILED };
    }
  };

  // Aksi baca/unggah file besar berjalan di luar script lock agar pengguna lain tidak tertahan.
  var UNLOCKED = { getRecordingChunk: true, uploadResult: true };

  function handle(body) {
    body = body || {};
    var workerId = authenticate(body);
    var handler = handlers[body.action];
    if (!handler) throw new AppError_('unknown_action', 'Aksi tidak dikenal.');
    Db_.withLock(function () { recordHeartbeat(workerId, body.version); });
    if (UNLOCKED[body.action]) return handler(workerId, body);
    return Db_.withLock(function () { return handler(workerId, body); });
  }

  /** Status AI Worker untuk dashboard, berdasarkan heartbeat terakhir yang tercatat. */
  function status() {
    var last = Settings_.get('worker_last_heartbeat_at');
    var threshold = Settings_.getNumber('worker_offline_after_minutes', 5);
    if (!last) return { state: 'never', lastHeartbeatAt: '', workerId: '', offlineAfterMinutes: threshold };
    var ageMs = Date.now() - new Date(last).getTime();
    return {
      state: ageMs <= threshold * 60000 ? 'online' : 'offline',
      lastHeartbeatAt: last,
      workerId: Settings_.get('worker_last_heartbeat_id'),
      version: Settings_.get('worker_last_heartbeat_version'),
      offlineAfterMinutes: threshold
    };
  }

  return { handle: handle, status: status };
})();
