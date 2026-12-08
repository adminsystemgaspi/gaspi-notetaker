/**
 * Pemrosesan otomatis antrean rekaman, dijalankan oleh trigger waktu Apps Script.
 *
 * Alur satu rekaman (kolom "stage" di ProcessingQueue):
 *   upload     -> rekaman dari Drive dikirim bertahap ke Gemini Files API
 *   activate   -> tunggu file siap di Gemini, perkirakan durasi
 *   transcribe -> transkrip per segmen 10 menit, ditambahkan ke file transkrip di Drive
 *   summarize  -> analisis bagian 1: ringkasan, peserta, Activity / Development
 *   outcomes   -> analisis bagian 2: keputusan, action item, follow-up, appendix
 *   document   -> DOCX dari template aktif
 *   done
 *
 * Setiap langkah kecil dan disimpan ke sheet setelah selesai, sehingga proses bisa
 * dilanjutkan di eksekusi berikutnya (batas 6 menit per eksekusi, 60 detik per panggilan API).
 * Hanya satu eksekusi pemroses yang boleh berjalan pada satu waktu (lease di Script Properties),
 * sehingga satu rekaman tidak diproses dua kali.
 */

/** Handler trigger. Juga aman dipanggil manual dari editor. */
function processQueue() {
  return Processor_.run();
}

var Processor_ = (function () {
  var WORKER_ID = 'apps-script';
  var LEASE_MS = 6 * 60 * 1000;
  var BACKOFF_MIN = [1, 3, 10, 30, 60];
  var STAGES = ['upload', 'activate', 'transcribe', 'summarize', 'outcomes', 'document', 'done'];

  var GEMINI_MIME = {
    mp3: 'audio/mp3', wav: 'audio/wav', ogg: 'audio/ogg', oga: 'audio/ogg', flac: 'audio/flac',
    aac: 'audio/aac', m4a: 'audio/mp4', mp4: 'audio/mp4', webm: 'audio/webm'
  };

  function now() { return Date.now(); }

  // ---------- Lease: satu pemroses aktif ----------

  function acquireLease() {
    return Db_.withLock(function () {
      var until = Util_.toInt(Props_.get(Config_.PROPS.PROCESSOR_LEASE), 0);
      if (until > now()) return false;
      Props_.set(Config_.PROPS.PROCESSOR_LEASE, String(now() + LEASE_MS));
      Settings_.setSystemValue('processor_last_run_at', Util_.nowIso());
      return true;
    });
  }

  function releaseLease() {
    Props_.remove(Config_.PROPS.PROCESSOR_LEASE);
  }

  // ---------- Trigger ----------

  function triggersAvailable() {
    return typeof ScriptApp !== 'undefined' && typeof ScriptApp.newTrigger === 'function';
  }

  function oneOffTriggers() {
    var recurringId = Props_.get(Config_.PROPS.PROCESSOR_TRIGGER_ID);
    return ScriptApp.getProjectTriggers().filter(function (t) {
      return t.getHandlerFunction() === 'processQueue' && t.getUniqueId() !== recurringId;
    });
  }

  /** Jadwalkan satu eksekusi lagi dalam waktu dekat (bila belum ada yang terjadwal). */
  function scheduleSoon(delayMs) {
    if (!triggersAvailable()) return false;
    try {
      if (oneOffTriggers().length) return false;
      ScriptApp.newTrigger('processQueue').timeBased().after(delayMs || 60 * 1000).create();
      return true;
    } catch (e) {
      // Izin trigger belum diberikan: trigger berkala (installAutoProcessing) tetap mengambil antrean.
      console.warn('Tidak bisa menjadwalkan pemrosesan: ' + e.message);
      return false;
    }
  }

  function clearOneOffTriggers() {
    if (!triggersAvailable()) return;
    try { oneOffTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); }); } catch (e) { /* abaikan */ }
  }

  /** Dipanggil setelah upload selesai atau retry: mulai proses dalam beberapa detik. */
  function kick() {
    if (!Ai_.isConfigured()) return false;
    return scheduleSoon(10 * 1000);
  }

  function hasRecurringTrigger() {
    if (!triggersAvailable()) return false;
    try {
      var id = Props_.get(Config_.PROPS.PROCESSOR_TRIGGER_ID);
      return !!id && ScriptApp.getProjectTriggers().some(function (t) { return t.getUniqueId() === id; });
    } catch (e) { return false; }
  }

  function installRecurring() {
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getHandlerFunction() === 'processQueue') ScriptApp.deleteTrigger(t);
    });
    var trigger = ScriptApp.newTrigger('processQueue').timeBased().everyMinutes(Config_.PROCESSING.RECURRING_MINUTES).create();
    Props_.set(Config_.PROPS.PROCESSOR_TRIGGER_ID, trigger.getUniqueId());
    return trigger.getUniqueId();
  }

  // ---------- Antrean ----------

  function isDue(q) {
    return !q.nextAttemptAt || new Date(q.nextAttemptAt).getTime() <= now();
  }

  /** Ambil pekerjaan berikutnya: lanjutkan yang sedang berjalan, lalu yang menunggu paling lama. */
  function pickJob() {
    return Db_.withLock(function () {
      var rows = Db_.readAll('ProcessingQueue');
      var inProgress = rows.filter(function (q) {
        return q.status === Config_.QUEUE_STATUS.CLAIMED && q.workerId === WORKER_ID && isDue(q);
      }).sort(byCreated)[0];
      if (inProgress) return inProgress;
      var pending = rows.filter(function (q) { return q.status === Config_.QUEUE_STATUS.PENDING && isDue(q); }).sort(byCreated)[0];
      if (!pending) return null;
      var t = Util_.nowIso();
      var claimed = Db_.update('ProcessingQueue', pending.id, {
        status: Config_.QUEUE_STATUS.CLAIMED, workerId: WORKER_ID, claimedAt: t, lastUpdateAt: t, updatedAt: t,
        attempts: String(Util_.toInt(pending.attempts, 0) + 1),
        stage: STAGES.indexOf(pending.stage) !== -1 && pending.stage !== 'done' ? pending.stage : 'upload',
        errorMessage: '', stageAttempts: '0'
      });
      Db_.update('Meetings', claimed.meetingId, {
        status: Config_.MEETING_STATUS.PROCESSING, errorMessage: '', progressText: 'Memulai pemrosesan', updatedAt: t
      });
      return claimed;
    });
  }

  function byCreated(a, b) { return a.createdAt < b.createdAt ? -1 : a.createdAt > b.createdAt ? 1 : 0; }

  function saveJob(jobId, patch, meetingPatch) {
    return Db_.withLock(function () {
      var t = Util_.nowIso();
      patch.lastUpdateAt = t;
      patch.updatedAt = t;
      var job = Db_.update('ProcessingQueue', jobId, patch);
      if (meetingPatch) {
        meetingPatch.updatedAt = t;
        Db_.update('Meetings', job.meetingId, meetingPatch);
      }
      return job;
    });
  }

  function failJob(job, message) {
    saveJob(job.id, { status: Config_.QUEUE_STATUS.FAILED, errorMessage: message, nextAttemptAt: '' },
      { status: Config_.MEETING_STATUS.FAILED, errorMessage: message, progressText: '' });
    Log_.write({ action: 'meeting.processing_failed', status: 'failure', username: 'sistem', targetType: 'meeting', targetId: job.meetingId, details: { stage: job.stage } });
  }

  function handleError(job, e) {
    if (e instanceof AiError_ && e.retryable) {
      var attempt = Util_.toInt(job.stageAttempts, 0) + 1;
      if (attempt > Config_.PROCESSING.MAX_STAGE_ATTEMPTS) {
        failJob(job, e.message.replace(' Sistem akan mencoba lagi otomatis.', '') + ' Sudah dicoba ' + Config_.PROCESSING.MAX_STAGE_ATTEMPTS + ' kali.');
        return;
      }
      var wait = BACKOFF_MIN[Math.min(attempt - 1, BACKOFF_MIN.length - 1)] * 60000;
      saveJob(job.id, { stageAttempts: String(attempt), nextAttemptAt: new Date(now() + wait).toISOString(), errorMessage: e.message },
        { progressText: e.message });
      return;
    }
    if (e instanceof AiError_ || e instanceof AppError_) { failJob(job, e.message); return; }
    console.error('Pemrosesan gagal (' + job.meetingId + ', ' + job.stage + '): ' + (e && e.stack ? e.stack : e));
    failJob(job, 'Terjadi kesalahan sistem saat memproses rekaman.');
  }

  // ---------- Tahapan ----------

  function geminiMime(meeting) {
    return GEMINI_MIME[Util_.fileExtension(meeting.recordingFileName)] || 'audio/mp3';
  }

  function stageUpload(job, meeting, deadline) {
    var size = Util_.toInt(meeting.recordingSizeBytes, 0);
    if (!meeting.recordingFileId || size <= 0) throw new AppError_('no_recording', 'File rekaman tidak ditemukan.');
    var mime = geminiMime(meeting);
    if (!job.uploadUrl) {
      job = saveJob(job.id, { uploadUrl: Ai_.startUpload(meeting.id, mime, size), uploadOffset: '0', aiMimeType: mime },
        { progressText: 'Mengirim rekaman ke layanan AI', progressPercent: '2' });
    }
    var offset = Util_.toInt(job.uploadOffset, 0);
    var chunk = Config_.PROCESSING.UPLOAD_CHUNK_BYTES;
    while (offset < size && now() < deadline) {
      var len = Math.min(chunk, size - offset);
      var bytes = Drive_.readRange(meeting.recordingFileId, offset, len);
      var isLast = offset + len >= size;
      var file = Ai_.uploadChunk(job.uploadUrl, bytes, offset, isLast);
      offset += len;
      var pct = String(Math.min(10, 2 + Math.round((offset / size) * 8)));
      if (isLast) {
        if (!file || !file.name) throw new AiError_('ai_upload', 'Unggahan ke layanan AI tidak selesai.', true);
        return saveJob(job.id, {
          uploadOffset: String(offset), aiFileName: file.name, aiFileUri: file.uri, aiMimeType: file.mimeType || mime,
          uploadUrl: '', stage: 'activate', stageAttempts: '0', nextAttemptAt: ''
        }, { progressText: 'Rekaman diterima layanan AI', progressPercent: '10' });
      }
      job = saveJob(job.id, { uploadOffset: String(offset) }, { progressPercent: pct });
    }
    return job;
  }

  function restartUpload(job) {
    return saveJob(job.id, { stage: 'upload', uploadUrl: '', uploadOffset: '0', aiFileName: '', aiFileUri: '', segmentIndex: '0' },
      { progressText: 'Mengirim ulang rekaman ke layanan AI' });
  }

  function aiFile(job) {
    return { name: job.aiFileName, uri: job.aiFileUri, mimeType: job.aiMimeType };
  }

  function stageActivate(job, meeting, deadline) {
    while (now() < deadline) {
      var file;
      try { file = Ai_.getFile(job.aiFileName); }
      catch (e) {
        if (e instanceof AiError_ && e.code === 'ai_not_found') return restartUpload(job); // file Gemini kedaluwarsa (48 jam)
        throw e;
      }
      if (file.state === 'ACTIVE') {
        var est = Ai_.estimateDurationSec(file);
        var transcriptId = meeting.transcriptFileId;
        if (!transcriptId) {
          transcriptId = Drive_.folder('TRANSCRIPTS').createFile(Utilities.newBlob('', 'text/plain', meeting.id + ' - transkrip.txt')).getId();
        } else {
          DriveApp.getFileById(transcriptId).setContent('');
        }
        return saveJob(job.id, { stage: 'transcribe', segmentIndex: '0', estDurationSec: String(est), stageAttempts: '0', nextAttemptAt: '' },
          { transcriptFileId: transcriptId, progressText: 'Membuat transkrip', progressPercent: '12', aiModel: Ai_.model() });
      }
      if (file.state === 'FAILED') throw new AiError_('ai_file_failed', 'Layanan AI tidak dapat membaca file rekaman ini. Pastikan formatnya audio yang didukung.', false);
      if (now() + 15000 >= deadline) break;
      Utilities.sleep(10000);
    }
    return saveJob(job.id, { nextAttemptAt: new Date(now() + 30000).toISOString() });
  }

  /** Detik dari penanda waktu di awal baris, mis. "[12:34]" atau "[1:02:03]". -1 bila tidak ada. */
  function lineSec(line) {
    var m = /^\s*\[(\d{1,2}):(\d{2})(?::(\d{2}))?\]/.exec(line);
    if (!m) return -1;
    return m[3] !== undefined ? (+m[1]) * 3600 + (+m[2]) * 60 + (+m[3]) : (+m[1]) * 60 + (+m[2]);
  }

  function lastTimestampSec(text) {
    var lines = String(text || '').split('\n');
    for (var i = lines.length - 1; i >= 0; i--) {
      var t = lineSec(lines[i]);
      if (t >= 0) return t;
    }
    return -1;
  }

  /**
   * Model kadang menulis ulang audio di luar rentang yang diminta (mis. mengulang menit 20
   * saat diminta menit 30). Buang baris yang penanda waktunya di luar rentang segmen, atau
   * yang sudah tercakup segmen sebelumnya. Baris tanpa penanda waktu ikut nasib baris sebelumnya.
   */
  function cleanSegment(raw, startSec, endSec, prevLastSec) {
    var lines = String(raw || '').split('\n');
    var stamps = lines.map(lineSec).filter(function (t) { return t >= 0; });
    var inRange = stamps.some(function (t) { return t >= startSec - 2 && t <= endSec + 5; });
    if (startSec > 0 && stamps.length && !inRange && Math.max.apply(null, stamps) <= endSec - startSec + 5) {
      // Model memakai waktu relatif terhadap awal segmen: geser ke waktu absolut.
      lines = lines.map(function (line) {
        var t = lineSec(line);
        return t < 0 ? line : line.replace(/^\s*\[[\d:]+\]/, '[' + Ai_.mmss(t + startSec) + ']');
      });
    }
    var out = [], keep = true;
    lines.forEach(function (line) {
      var t = lineSec(line);
      if (t >= 0) keep = t >= startSec - 2 && t <= endSec + 5 && t > prevLastSec;
      if (keep && line.trim()) out.push(line);
    });
    return out.join('\n').trim();
  }

  function stageTranscribe(job, meeting, deadline) {
    var seg = Config_.PROCESSING.SEGMENT_SECONDS;
    var est = Util_.toInt(job.estDurationSec, 0);
    var transcriptFile = DriveApp.getFileById(meeting.transcriptFileId);
    var text = transcriptFile.getBlob().getDataAsString('UTF-8');
    var idx = Util_.toInt(job.segmentIndex, 0);
    while (now() < deadline) {
      var start = idx * seg;
      var end = start + seg;
      var res;
      try {
        res = Ai_.transcribeSegment(aiFile(job), start, end, text.slice(-1500));
      } catch (e) {
        if (e instanceof AiError_ && e.code === 'ai_not_found') return restartUpload(job);
        throw e;
      }
      var raw = res.text;
      res.text = cleanSegment(raw, start, end, lastTimestampSec(text));
      if (raw && !res.text && !res.ended && !(est > 0 && end >= est)) {
        throw new AiError_('ai_bad_output', 'Transkrip dari layanan AI tidak sesuai rentang waktu. Sistem akan mencoba lagi otomatis.', true);
      }
      if (res.text) {
        text = text ? text + '\n' + res.text : res.text;
        transcriptFile.setContent(text);
      }
      idx++;
      // Bila durasi audio diketahui (dari jumlah token), durasi itu yang menentukan akhir.
      // Penanda [AKHIR_AUDIO] dari model hanya dipercaya bila durasi tidak diketahui: pada uji
      // nyata model pernah menulisnya di menit 20 dari rekaman 32 menit.
      var finished = (est > 0 ? end >= est : (res.ended || (!res.text && start > 0))) || idx >= Config_.PROCESSING.MAX_SEGMENTS;
      var pct = est > 0 ? Math.min(85, 12 + Math.round((Math.min(end, est) / est) * 73)) : Math.min(85, 12 + idx * 8);
      var label = 'Membuat transkrip menit ' + Math.floor(start / 60) + ' sampai ' + Math.floor((est > 0 ? Math.min(end, est) : end) / 60) +
        (est > 0 ? ' dari sekitar ' + Math.max(1, Math.round(est / 60)) + ' menit' : '');
      if (finished) {
        return saveJob(job.id, { segmentIndex: String(idx), stage: 'summarize', stageAttempts: '0', nextAttemptAt: '' },
          { progressText: 'Menganalisis isi meeting', progressPercent: '88' });
      }
      job = saveJob(job.id, { segmentIndex: String(idx), stageAttempts: '0' }, { progressText: label, progressPercent: String(pct) });
    }
    return job;
  }

  function meta(meeting) { return { title: meeting.title, meetingDate: meeting.meetingDate }; }

  /** Analisis dibagi dua permintaan agar setiap jawaban AI tetap di bawah batas waktu UrlFetch. */
  function stageSummarize(job, meeting) {
    var transcript = Results_.transcriptText(meeting).trim();
    if (!transcript) throw new AppError_('no_speech', 'Tidak ada ucapan yang terdeteksi di rekaman ini.');
    var data = Ai_.analyzeOverview(transcript, meta(meeting));
    var resultId = Results_.save(meeting, data, 'ai-draft', 'AI');
    return saveJob(job.id, { stage: 'outcomes', stageAttempts: '0', nextAttemptAt: '' },
      { resultFileId: resultId, progressText: 'Menyusun keputusan, action item, dan tindak lanjut', progressPercent: '92' });
  }

  function stageOutcomes(job, meeting) {
    var transcript = Results_.transcriptText(meeting).trim();
    var draft = Results_.load(meeting);
    var data = draft ? draft.data : Results_.normalize({});
    var titles = data.activities.map(function (a) { return a.judul; }).filter(Boolean);
    var out = Results_.normalize(Ai_.analyzeOutcomes(transcript, meta(meeting), titles));
    ['keputusan', 'actionItems', 'followUps', 'appendix', 'perluKonfirmasi'].forEach(function (k) { data[k] = out[k]; });
    var resultId = Results_.save(Db_.findById('Meetings', meeting.id), data, 'ai', 'AI');
    return saveJob(job.id, { stage: 'document', stageAttempts: '0', nextAttemptAt: '' },
      { resultFileId: resultId, progressText: 'Membuat dokumen MoM', progressPercent: '96' });
  }

  function stageDocument(job, meeting) {
    Docx_.generateForMeeting(meeting);
    var done = saveJob(job.id, { stage: 'done', status: Config_.QUEUE_STATUS.DONE, errorMessage: '', nextAttemptAt: '' },
      { status: Config_.MEETING_STATUS.COMPLETED, errorMessage: '', progressText: 'Selesai', progressPercent: '100', processedAt: Util_.nowIso() });
    if (job.aiFileName) Ai_.deleteFile(job.aiFileName);
    Log_.write({ action: 'meeting.processed', username: 'sistem', targetType: 'meeting', targetId: job.meetingId, details: { model: Ai_.model() } });
    return done;
  }

  function step(job, deadline) {
    var meeting = Db_.findById('Meetings', job.meetingId);
    if (!meeting) { failJob(job, 'Data meeting tidak ditemukan.'); return null; }
    switch (job.stage) {
      case 'upload': return stageUpload(job, meeting, deadline);
      case 'activate': return stageActivate(job, meeting, deadline);
      case 'transcribe': return stageTranscribe(job, meeting, deadline);
      case 'summarize': return stageSummarize(job, meeting);
      case 'outcomes': return stageOutcomes(job, meeting);
      case 'document': return stageDocument(job, meeting);
      default: failJob(job, 'Tahap pemrosesan tidak dikenal.'); return null;
    }
  }

  /** Satu eksekusi pemroses. Mengembalikan ringkasan untuk log. */
  function run() {
    Db_.resetCache();
    var started = now();
    var deadline = started + Config_.PROCESSING.RUN_BUDGET_MS;
    if (!Ai_.isConfigured()) return { ran: false, reason: 'not_configured' };
    if (!acquireLease()) return { ran: false, reason: 'busy' };
    var steps = 0;
    try {
      clearOneOffTriggers();
      while (now() < deadline - 20000) {
        var job = pickJob();
        if (!job) break;
        try {
          var after = step(job, deadline - 20000);
          steps++;
          // Pekerjaan yang harus menunggu (backoff/aktivasi) dilewati; antrean lain tetap jalan.
          if (after && !isDue(after)) continue;
        } catch (e) {
          handleError(job, e);
          steps++;
        }
      }
      var remaining = Db_.readAll('ProcessingQueue').some(function (q) {
        return q.status === Config_.QUEUE_STATUS.PENDING || (q.status === Config_.QUEUE_STATUS.CLAIMED && q.workerId === WORKER_ID);
      });
      if (remaining) scheduleSoon(60 * 1000);
      return { ran: true, steps: steps, remaining: remaining, ms: now() - started };
    } finally {
      releaseLease();
    }
  }

  /** Coba lagi meeting yang gagal: lanjut dari tahap terakhir yang belum selesai. */
  function retry(user, meetingId) {
    var meeting = Db_.findById('Meetings', meetingId);
    if (!meeting || !Meetings_.canAccess(user, meeting)) throw new AppError_('not_found', 'Meeting tidak ditemukan.');
    if (meeting.status !== Config_.MEETING_STATUS.FAILED) throw new AppError_('not_failed', 'Meeting ini tidak sedang gagal.');
    Db_.withLock(function () {
      var t = Util_.nowIso();
      var job = Db_.findWhere('ProcessingQueue', function (q) { return q.meetingId === meeting.id; }).sort(byCreated).pop();
      if (job) {
        Db_.update('ProcessingQueue', job.id, {
          status: Config_.QUEUE_STATUS.PENDING, workerId: '', errorMessage: '', nextAttemptAt: '', stageAttempts: '0', updatedAt: t, lastUpdateAt: t
        });
      } else {
        Db_.insert('ProcessingQueue', {
          id: Util_.uuid(), meetingId: meeting.id, status: Config_.QUEUE_STATUS.PENDING, attempts: '0', workerId: '', claimedAt: '',
          lastUpdateAt: t, errorMessage: '', createdAt: t, updatedAt: t, stage: 'upload'
        });
      }
      Db_.update('Meetings', meeting.id, { status: Config_.MEETING_STATUS.QUEUED, errorMessage: '', progressText: 'Menunggu giliran diproses', updatedAt: t });
    });
    Log_.write({ action: 'meeting.retry', userId: user.id, username: user.username, targetType: 'meeting', targetId: meeting.id });
    kick();
    return Meetings_.detail(user, meeting.id);
  }

  /**
   * Proses ulang meeting yang sudah selesai atau gagal dari awal (unggah ulang ke AI, transkrip,
   * ringkasan, DOCX). Hanya dari editor (lihat reprocessMeeting di Setup). Ditolak bila hasil
   * sudah diedit manusia, agar suntingan tidak tertimpa.
   */
  function reprocess(meetingId) {
    var meeting = Db_.findById('Meetings', meetingId);
    if (!meeting) throw new AppError_('not_found', 'Meeting ' + meetingId + ' tidak ditemukan.');
    var S = Config_.MEETING_STATUS;
    if (meeting.status !== S.COMPLETED && meeting.status !== S.FAILED) {
      throw new AppError_('busy', 'Meeting ini sedang menunggu atau diproses.');
    }
    var current = meeting.resultFileId ? Results_.load(meeting) : null;
    if (current && current.source === 'edited') {
      throw new AppError_('edited', 'Hasil meeting ini sudah diedit oleh ' + (current.updatedBy || 'pengguna') + '. Proses ulang dibatalkan agar suntingan tidak hilang.');
    }
    Db_.withLock(function () {
      var t = Util_.nowIso();
      var job = Db_.findWhere('ProcessingQueue', function (q) { return q.meetingId === meeting.id; }).sort(byCreated).pop();
      var reset = { status: Config_.QUEUE_STATUS.PENDING, workerId: '', errorMessage: '', nextAttemptAt: '', stageAttempts: '0',
        stage: 'upload', uploadUrl: '', uploadOffset: '0', aiFileName: '', aiFileUri: '', segmentIndex: '0', estDurationSec: '',
        updatedAt: t, lastUpdateAt: t };
      if (job) Db_.update('ProcessingQueue', job.id, reset);
      else Db_.insert('ProcessingQueue', Object.assign({ id: Util_.uuid(), meetingId: meeting.id, attempts: '0', claimedAt: '', createdAt: t }, reset));
      Db_.update('Meetings', meeting.id, { status: S.QUEUED, errorMessage: '', progressText: 'Menunggu giliran diproses ulang', progressPercent: '0', updatedAt: t });
    });
    Log_.write({ action: 'meeting.reprocess', username: 'pemilik-script', targetType: 'meeting', targetId: meeting.id });
    kick();
    return meeting.id;
  }

  /** Status untuk dashboard: berdasarkan konfigurasi dan waktu pemeriksaan antrean yang benar-benar tercatat. */
  function status() {
    var configured = Ai_.isConfigured();
    var lastRun = Settings_.get('processor_last_run_at');
    var recurring = hasRecurringTrigger();
    var ageMin = lastRun ? (now() - new Date(lastRun).getTime()) / 60000 : Infinity;
    var state = !configured ? 'not_configured'
      : (!recurring && ageMin > 15) ? 'not_scheduled'
      : ageMin <= Config_.PROCESSING.RECURRING_MINUTES * 3 ? 'active' : 'stalled';
    var rows = Db_.readAll('ProcessingQueue');
    return {
      state: state,
      lastRunAt: lastRun,
      waiting: rows.filter(function (q) { return q.status === Config_.QUEUE_STATUS.PENDING; }).length,
      processing: rows.filter(function (q) { return q.status === Config_.QUEUE_STATUS.CLAIMED; }).length
    };
  }

  return { run: run, kick: kick, retry: retry, status: status, installRecurring: installRecurring, hasRecurringTrigger: hasRecurringTrigger, cleanSegment: cleanSegment, reprocess: reprocess, STAGES: STAGES };
})();
