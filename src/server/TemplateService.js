/**
 * Template DOCX. File disimpan apa adanya di folder Templates (tidak diubah isinya).
 * Metadata judul dokumen dan logo disiapkan untuk generator DOCX di fase berikutnya.
 */
var Templates_ = (function () {
  var DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  var LOGO_TYPES = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg' };

  function view(t, names) {
    return {
      id: t.id,
      name: t.name,
      description: t.description,
      docxFileName: t.docxFileName,
      docxSizeBytes: Util_.toInt(t.docxSizeBytes, 0),
      documentTitle: t.documentTitle,
      hasLogo: !!t.logoFileId,
      logoFileName: t.logoFileName,
      isActive: Util_.toBool(t.isActive),
      uploadedBy: names[t.uploadedBy] || '',
      createdAt: t.createdAt,
      updatedAt: t.updatedAt
    };
  }

  function list() {
    var names = Users_.nameMap();
    var items = Db_.readAll('Templates').map(function (t) { return view(t, names); });
    items.sort(function (a, b) { return a.createdAt < b.createdAt ? 1 : -1; });
    return { items: items, total: items.length };
  }

  function text(value, field, required, max) {
    var v = Util_.trimString(value, 2000);
    if (required && !v) throw new AppError_('validation_error', field + ' wajib diisi.');
    if (v.length > max) throw new AppError_('validation_error', field + ' maksimal ' + max + ' karakter.');
    return v;
  }

  /** Validasi isi base64: ukuran dan tanda tangan file (DOCX = ZIP "PK", PNG, JPEG). */
  function decodeChecked(base64, maxBytes, kind) {
    var bytes;
    try { bytes = Utilities.base64Decode(String(base64 || '')); } catch (e) { bytes = []; }
    if (!bytes.length) throw new AppError_('validation_error', 'File kosong atau rusak.');
    if (bytes.length > maxBytes) throw new AppError_('validation_error', 'Ukuran file maksimal ' + Math.round(maxBytes / 1048576) + ' MB.');
    var b0 = bytes[0] & 0xff, b1 = bytes[1] & 0xff, b2 = bytes[2] & 0xff, b3 = bytes[3] & 0xff;
    var ok = kind === 'docx' ? (b0 === 0x50 && b1 === 0x4b && b2 === 0x03 && b3 === 0x04)
      : kind === 'png' ? (b0 === 0x89 && b1 === 0x50 && b2 === 0x4e && b3 === 0x47)
      : (b0 === 0xff && b1 === 0xd8);
    if (!ok) throw new AppError_('validation_error', 'Isi file tidak sesuai dengan formatnya.');
    return bytes;
  }

  function nameTaken(name, exceptId) {
    var lower = name.toLowerCase();
    return Db_.readAll('Templates').some(function (x) { return x.id !== exceptId && x.name.toLowerCase() === lower; });
  }

  function upload(actor, payload) {
    payload = payload || {};
    var name = text(payload.name, 'Nama template', true, 120);
    var description = text(payload.description, 'Keterangan', false, 500);
    var documentTitle = text(payload.documentTitle, 'Judul dokumen', false, 200);
    var fileName = Util_.safeFileName(payload.fileName);
    if (Util_.fileExtension(fileName) !== 'docx') throw new AppError_('validation_error', 'Template harus berformat .docx.');
    var bytes = decodeChecked(payload.data, Config_.UPLOAD.TEMPLATE_MAX_BYTES, 'docx');

    if (nameTaken(name, null)) throw new AppError_('name_taken', 'Nama template sudah dipakai.');

    var file = Drive_.folder('TEMPLATES').createFile(Utilities.newBlob(bytes, DOCX_MIME, fileName));
    var now = Util_.nowIso();
    var row = {
      id: Util_.uuid(), name: name, description: description,
      docxFileId: file.getId(), docxFileName: fileName, docxSizeBytes: String(bytes.length),
      documentTitle: documentTitle, logoFileId: '', logoFileName: '',
      isActive: 'false', uploadedBy: actor.id, createdAt: now, updatedAt: now
    };
    try {
      Db_.withLock(function () {
        // Cek ulang di dalam lock: dua unggahan bersamaan dengan nama sama tidak boleh lolos.
        if (nameTaken(name, null)) throw new AppError_('name_taken', 'Nama template sudah dipakai.');
        Db_.insert('Templates', row);
      });
    } catch (e) {
      Drive_.trash(file.getId());
      throw e;
    }
    Log_.write({ action: 'template.uploaded', userId: actor.id, username: actor.username, targetType: 'template', targetId: row.id, details: { name: name, sizeBytes: bytes.length } });
    return { template: view(row, Users_.nameMap()) };
  }

  function update(actor, payload) {
    payload = payload || {};
    var t = Db_.findById('Templates', payload.id);
    if (!t) throw new AppError_('not_found', 'Template tidak ditemukan.');
    var patch = {};
    var changed = [];
    if (payload.name !== undefined) {
      patch.name = text(payload.name, 'Nama template', true, 120);
      if (nameTaken(patch.name, t.id)) throw new AppError_('name_taken', 'Nama template sudah dipakai.');
      if (patch.name !== t.name) changed.push('name');
    }
    if (payload.description !== undefined) {
      patch.description = text(payload.description, 'Keterangan', false, 500);
      if (patch.description !== t.description) changed.push('description');
    }
    if (payload.documentTitle !== undefined) {
      patch.documentTitle = text(payload.documentTitle, 'Judul dokumen', false, 200);
      if (patch.documentTitle !== t.documentTitle) changed.push('documentTitle');
    }
    if (!changed.length) return { template: view(t, Users_.nameMap()) };
    patch.updatedAt = Util_.nowIso();
    var updated = Db_.withLock(function () {
      if (patch.name && nameTaken(patch.name, t.id)) throw new AppError_('name_taken', 'Nama template sudah dipakai.');
      return Db_.update('Templates', t.id, patch);
    });
    Log_.write({ action: 'template.updated', userId: actor.id, username: actor.username, targetType: 'template', targetId: t.id, details: { fields: changed } });
    return { template: view(updated, Users_.nameMap()) };
  }

  /** Hanya satu template aktif dalam satu waktu. */
  function setActive(actor, payload) {
    var t = Db_.findById('Templates', payload && payload.id);
    if (!t) throw new AppError_('not_found', 'Template tidak ditemukan.');
    var now = Util_.nowIso();
    Db_.withLock(function () {
      Db_.readAll('Templates').forEach(function (x) {
        var shouldBeActive = x.id === t.id;
        if (Util_.toBool(x.isActive) !== shouldBeActive) Db_.update('Templates', x.id, { isActive: String(shouldBeActive), updatedAt: now });
      });
    });
    Log_.write({ action: 'template.activated', userId: actor.id, username: actor.username, targetType: 'template', targetId: t.id, details: { name: t.name } });
    return list();
  }

  function uploadLogo(actor, payload) {
    payload = payload || {};
    var t = Db_.findById('Templates', payload.id);
    if (!t) throw new AppError_('not_found', 'Template tidak ditemukan.');
    var fileName = Util_.safeFileName(payload.fileName);
    var ext = Util_.fileExtension(fileName);
    if (!LOGO_TYPES[ext]) throw new AppError_('validation_error', 'Logo harus berformat PNG atau JPG.');
    var bytes = decodeChecked(payload.data, Config_.UPLOAD.LOGO_MAX_BYTES, ext === 'png' ? 'png' : 'jpg');
    var file = Drive_.folder('TEMPLATES').createFile(Utilities.newBlob(bytes, LOGO_TYPES[ext], fileName));
    var oldLogo = t.logoFileId;
    var updated = Db_.withLock(function () {
      return Db_.update('Templates', t.id, { logoFileId: file.getId(), logoFileName: fileName, updatedAt: Util_.nowIso() });
    });
    if (oldLogo) Drive_.trash(oldLogo);
    Log_.write({ action: 'template.logo_updated', userId: actor.id, username: actor.username, targetType: 'template', targetId: t.id, details: { name: t.name } });
    return { template: view(updated, Users_.nameMap()) };
  }

  return { list: list, upload: upload, update: update, setActive: setActive, uploadLogo: uploadLogo };
})();
