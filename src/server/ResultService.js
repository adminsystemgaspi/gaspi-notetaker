/**
 * Hasil pemrosesan meeting: ringkasan MoM terstruktur (JSON di Drive) dan transkrip (teks di Drive).
 *
 * Data disimpan di Drive, bukan di sel Sheets, karena transkrip rapat bisa jauh melebihi
 * batas 50.000 karakter per sel. Sheet Meetings hanya menyimpan ID file-nya.
 */
var Results_ = (function () {
  var LIMITS = { text: 30000, item: 3000, items: 200 };

  function cleanText(value, max) {
    return Util_.trimString(value === null || value === undefined ? '' : value, max || LIMITS.text);
  }

  function cleanList(list) {
    if (!Array.isArray(list)) return [];
    return list.map(function (x) { return cleanText(typeof x === 'object' && x ? (x.uraian || x.teks || '') : x, LIMITS.item); })
      .filter(Boolean).slice(0, LIMITS.items);
  }

  /** Daftar objek: setiap field dibersihkan; baris yang semua field-nya kosong dibuang. */
  function cleanObjects(list, fields, fromString) {
    if (!Array.isArray(list)) return [];
    return list.slice(0, LIMITS.items).map(function (x) {
      if (typeof x === 'string') x = fromString(x);
      x = x || {};
      var o = {};
      Object.keys(fields).forEach(function (k) { o[k] = cleanText(x[k], fields[k]); });
      return o;
    }).filter(function (o) { return Object.keys(o).some(function (k) { return o[k]; }); });
  }

  var F = {
    peserta: { nama: 200, jabatan: 200 },
    activities: { judul: 300, uraian: LIMITS.item, pic: 300, status: 100, remarks: 1000 },
    keputusan: { judul: 300, uraian: LIMITS.item },
    actionItems: { tugas: LIMITS.item, pic: 300, deadline: 200, hasil: 1000, ketergantungan: 1000, status: 100 },
    appendix: { judul: 300, uraian: LIMITS.item }
  };

  /**
   * Bentuk baku hasil MoM. Dipakai untuk keluaran AI maupun hasil edit pengguna.
   * Hasil versi lama (poinPenting, keputusan berupa teks, peserta berupa nama) dikonversi.
   */
  function normalize(data) {
    data = data || {};
    var activities = data.activities;
    if (!Array.isArray(activities) && Array.isArray(data.poinPenting)) activities = data.poinPenting;
    var asBody = function (s) { return { judul: '', uraian: s }; };
    return {
      waktu: cleanText(data.waktu, 200),
      tempat: cleanText(data.tempat, 300),
      ringkasan: cleanText(data.ringkasan),
      peserta: cleanObjects(data.peserta, F.peserta, function (s) { return { nama: s }; }),
      activities: cleanObjects(activities, F.activities, asBody),
      keputusan: cleanObjects(data.keputusan, F.keputusan, asBody),
      actionItems: cleanObjects(data.actionItems, F.actionItems, function (s) { return { tugas: s }; }),
      followUps: cleanList(data.followUps),
      appendix: cleanObjects(data.appendix, F.appendix, asBody),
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
    var payload = JSON.stringify({ version: 2, source: source, updatedAt: Util_.nowIso(), updatedBy: actorName || '', data: normalize(data) });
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
