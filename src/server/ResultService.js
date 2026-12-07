/**
 * Hasil pemrosesan meeting: ringkasan MoM terstruktur (JSON di Drive) dan transkrip (teks di Drive).
 *
 * Data disimpan di Drive, bukan di sel Sheets, karena transkrip rapat bisa jauh melebihi
 * batas 50.000 karakter per sel. Sheet Meetings hanya menyimpan ID file-nya.
 */
var Results_ = (function () {
  var LIMITS = { text: 20000, item: 1000, items: 100 };

  function cleanText(value, max) {
    return Util_.trimString(value === null || value === undefined ? '' : value, max || LIMITS.text);
  }

  function cleanList(list) {
    if (!Array.isArray(list)) return [];
    return list.map(function (x) { return cleanText(x, LIMITS.item); }).filter(Boolean).slice(0, LIMITS.items);
  }

  /** Bentuk baku hasil MoM. Dipakai untuk keluaran AI maupun hasil edit pengguna. */
  function normalize(data) {
    data = data || {};
    var items = Array.isArray(data.actionItems) ? data.actionItems : [];
    return {
      ringkasan: cleanText(data.ringkasan),
      poinPenting: cleanList(data.poinPenting),
      keputusan: cleanList(data.keputusan),
      actionItems: items.slice(0, LIMITS.items).map(function (a) {
        a = a || {};
        return { tugas: cleanText(a.tugas, LIMITS.item), pic: cleanText(a.pic, 200), deadline: cleanText(a.deadline, 100) };
      }).filter(function (a) { return a.tugas || a.pic || a.deadline; }),
      peserta: cleanList(data.peserta),
      perluKonfirmasi: cleanList(data.perluKonfirmasi)
    };
  }

  function readJsonFile(fileId) {
    if (!fileId) return null;
    try { return JSON.parse(DriveApp.getFileById(fileId).getBlob().getDataAsString('UTF-8')); }
    catch (e) { console.warn('Hasil meeting tidak terbaca: ' + e.message); return null; }
  }

  function load(meeting) {
    var doc = readJsonFile(meeting.resultFileId);
    return doc ? { data: normalize(doc.data), source: doc.source, updatedAt: doc.updatedAt, updatedBy: doc.updatedBy } : null;
  }

  /** Simpan hasil ke Drive. Mengembalikan ID file. Dipanggil di luar lock (operasi Drive). */
  function save(meeting, data, source, actorName) {
    var payload = JSON.stringify({ version: 1, source: source, updatedAt: Util_.nowIso(), updatedBy: actorName || '', data: normalize(data) });
    if (meeting.resultFileId) {
      try {
        DriveApp.getFileById(meeting.resultFileId).setContent(payload);
        return meeting.resultFileId;
      } catch (e) { console.warn('File hasil lama tidak bisa ditulis, membuat baru: ' + e.message); }
    }
    var file = Drive_.folder('TRANSCRIPTS').createFile(Utilities.newBlob(payload, 'application/json', meeting.id + ' - hasil.json'));
    return file.getId();
  }

  function transcriptText(meeting) {
    if (!meeting.transcriptFileId) return '';
    try { return DriveApp.getFileById(meeting.transcriptFileId).getBlob().getDataAsString('UTF-8'); }
    catch (e) { return ''; }
  }

  /** Halaman hasil: data meeting + MoM + transkrip, sesuai hak akses. */
  function get(user, meetingId) {
    var detail = Meetings_.detail(user, meetingId);
    var meeting = Db_.findById('Meetings', meetingId);
    var result = load(meeting);
    var transcript = transcriptText(meeting);
    return {
      meeting: detail,
      result: result ? result.data : null,
      resultSource: result ? result.source : '',
      resultUpdatedAt: result ? result.updatedAt : '',
      transcript: transcript.length > 300000 ? transcript.slice(0, 300000) + '\n[transkrip dipotong di tampilan, versi lengkap ada di file transkrip]' : transcript,
      canEdit: meeting.status === Config_.MEETING_STATUS.COMPLETED && !!result
    };
  }

  /** Simpan hasil edit pengguna, lalu buat ulang DOCX agar unduhan selalu sesuai isi terbaru. */
  function update(user, payload) {
    payload = payload || {};
    var meeting = Db_.findById('Meetings', payload.meetingId);
    if (!meeting || !Meetings_.canAccess(user, meeting)) throw new AppError_('not_found', 'Meeting tidak ditemukan.');
    if (meeting.status !== Config_.MEETING_STATUS.COMPLETED || !meeting.resultFileId) {
      throw new AppError_('not_ready', 'Hasil meeting belum tersedia untuk diedit.');
    }
    var data = normalize(payload.result);
    save(meeting, data, 'edited', user.fullName || user.username);
    var docx = Docx_.generateForMeeting(Db_.findById('Meetings', meeting.id));
    Log_.write({ action: 'meeting.result_edited', userId: user.id, username: user.username, targetType: 'meeting', targetId: meeting.id });
    return { result: data, momFileId: docx.fileId };
  }

  return { normalize: normalize, load: load, save: save, get: get, update: update, transcriptText: transcriptText };
})();
