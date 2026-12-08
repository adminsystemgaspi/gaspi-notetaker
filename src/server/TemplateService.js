/**
 * Template MoM (DOCX). Banyak template bisa tersedia sekaligus; pengguna memilih template
 * per export. File DOCX disimpan apa adanya di folder Templates dan tidak pernah diubah.
 *
 * Status template:
 *   isActive  = tersedia untuk dipilih saat export (nonaktif: tidak bisa dipilih untuk export baru).
 *   isDefault = terpilih otomatis bila pengguna belum memilih; dipakai juga saat pemrosesan selesai.
 *   deletedAt = dihapus dari daftar (soft delete). File template dan dokumen MoM yang sudah
 *               pernah dibuat tetap ada di Drive, jadi export lama tidak terdampak.
 *
 * Setiap template dianalisis sekali (saat diunggah/diganti/dianalisis ulang): struktur dokumen
 * dipetakan ke isi MoM oleh AI (cadangan: pola struktur), lalu rencananya disimpan sebagai
 * JSON di folder Templates. Export memakai rencana itu tanpa memanggil AI lagi.
 */
var Templates_ = (function () {
  var DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  var LOGO_TYPES = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg' };
  var BUILTIN_ID = 'builtin';
  var SOURCE_LABEL = {
    ai: 'Dipetakan AI', heuristic: 'Dipetakan dari pola struktur', placeholder: 'Placeholder {{...}}',
    append: 'Isi ditambahkan di akhir dokumen', '': 'Belum dianalisis'
  };

  function isDeleted(t) { return !!t.deletedAt; }
  function isAvailable(t) { return !isDeleted(t) && Util_.toBool(t.isActive) && !!t.docxFileId; }

  function rows() { return Db_.readAll('Templates'); }

  /** Template default: ditandai default dan tersedia; data lama: template aktif paling awal. */
  function defaultTemplate() {
    var all = rows();
    var marked = all.filter(function (t) { return Util_.toBool(t.isDefault) && isAvailable(t); })[0];
    if (marked) return marked;
    var avail = all.filter(isAvailable).sort(function (a, b) { return a.createdAt < b.createdAt ? -1 : 1; });
    return avail[0] || null;
  }

  function parseInfo(t) {
    try { return t.docxInfo ? JSON.parse(t.docxInfo) : null; } catch (e) { return null; }
  }

  function view(t, names, defId) {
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
      isDefault: t.id === defId,
      mappingSource: t.mappingSource || '',
      formatLabel: SOURCE_LABEL[t.mappingSource || ''] || t.mappingSource,
      mappingSummary: t.mappingSummary ? String(t.mappingSummary).split('\n') : [],
      analyzedAt: t.analyzedAt || '',
      docxInfo: parseInfo(t),
      uploadedBy: names[t.uploadedBy] || '',
      createdAt: t.createdAt,
      updatedAt: t.updatedAt
    };
  }

  function list() {
    var names = Users_.nameMap();
    var def = defaultTemplate();
    var items = rows().filter(function (t) { return !isDeleted(t); }).map(function (t) { return view(t, names, def && def.id); });
    items.sort(function (a, b) { return a.createdAt < b.createdAt ? 1 : -1; });
    return { items: items, total: items.length, defaultId: def ? def.id : BUILTIN_ID };
  }

  /** Pilihan template untuk modal export (semua pengguna). */
  function options(user, payload) {
    var def = defaultTemplate();
    var meeting = payload && payload.meetingId ? Db_.findById('Meetings', payload.meetingId) : null;
    if (meeting && !Meetings_.canAccess(user, meeting)) meeting = null;
    var items = rows().filter(function (t) { return !isDeleted(t); }).map(function (t) {
      var info = parseInfo(t);
      return {
        id: t.id, name: t.name, description: t.description || '',
        format: 'DOCX' + (info ? ', ' + info.tables + ' tabel' + (info.images ? ', ' + info.images + ' gambar' : '') : ''),
        mapping: SOURCE_LABEL[t.mappingSource || ''] || '',
        isDefault: !!def && def.id === t.id,
        available: isAvailable(t)
      };
    });
    items.sort(function (a, b) { return (b.isDefault - a.isDefault) || (b.available - a.available) || a.name.localeCompare(b.name); });
    items.push({ id: BUILTIN_ID, name: 'Template bawaan', description: 'Dokumen sederhana tanpa logo, berisi semua bagian MoM.', format: 'DOCX', mapping: '', isDefault: !def, available: true });
    var last = meeting && meeting.templateId ? Db_.findById('Templates', meeting.templateId) : null;
    var selected = last && isAvailable(last) ? last.id : def ? def.id : BUILTIN_ID;
    return { items: items, selectedId: selected, lastTemplateId: meeting ? (meeting.templateId || (meeting.momFileId ? BUILTIN_ID : '')) : '' };
  }

  function text(value, field, required, max) {
    var v = Util_.trimString(value, 2000);
    if (required && !v) throw new AppError_('validation_error', field + ' wajib diisi.');
    if (v.length > max) throw new AppError_('validation_error', field + ' maksimal ' + max + ' karakter.');
    return v;
  }

  /** Validasi isi base64 logo: ukuran dan tanda tangan (PNG, JPEG). */
  function decodeChecked(base64, maxBytes, kind) {
    var bytes;
    try { bytes = Utilities.base64Decode(String(base64 || '')); } catch (e) { bytes = []; }
    if (!bytes.length) throw new AppError_('validation_error', 'File kosong atau rusak.');
    if (bytes.length > maxBytes) throw new AppError_('validation_error', 'Ukuran file maksimal ' + Math.round(maxBytes / 1048576) + ' MB.');
    var b0 = bytes[0] & 0xff, b1 = bytes[1] & 0xff, b2 = bytes[2] & 0xff, b3 = bytes[3] & 0xff;
    var ok = kind === 'docx' ? true
      : kind === 'png' ? (b0 === 0x89 && b1 === 0x50 && b2 === 0x4e && b3 === 0x47)
      : (b0 === 0xff && b1 === 0xd8);
    if (!ok) throw new AppError_('validation_error', 'Isi file tidak sesuai dengan formatnya.');
    return bytes;
  }

  /** DOCX dari unggahan: ekstensi, ukuran, lalu isi paket (ZIP, content type, XML dokumen). */
  function docxFromPayload(payload) {
    var fileName = Util_.safeFileName(payload.fileName);
    if (Util_.fileExtension(fileName) !== 'docx') throw new AppError_('validation_error', 'Template harus berformat .docx.');
    var bytes = decodeChecked(payload.data, Config_.UPLOAD.TEMPLATE_MAX_BYTES, 'docx');
    var pkg = Docx_.inspect(bytes);
    return { fileName: fileName, bytes: bytes, info: pkg.info };
  }

  function nameTaken(name, exceptId) {
    var lower = name.toLowerCase();
    return rows().some(function (x) { return x.id !== exceptId && !isDeleted(x) && x.name.toLowerCase() === lower; });
  }

  function getLive(id) {
    var t = Db_.findById('Templates', id);
    if (!t || isDeleted(t)) throw new AppError_('not_found', 'Template tidak ditemukan.');
    return t;
  }

  function log(actor, action, t, details) {
    Log_.write({ action: action, userId: actor.id, username: actor.username, targetType: 'template', targetId: t.id, details: details || { name: t.name } });
  }

  function upload(actor, payload) {
    payload = payload || {};
    var name = text(payload.name, 'Nama template', true, 120);
    var description = text(payload.description, 'Deskripsi', false, 500);
    var documentTitle = text(payload.documentTitle, 'Judul dokumen', false, 200);
    var docx = docxFromPayload(payload);
    if (nameTaken(name, null)) throw new AppError_('name_taken', 'Nama template sudah dipakai.');

    var file = Drive_.folder('TEMPLATES').createFile(Utilities.newBlob(docx.bytes, DOCX_MIME, docx.fileName));
    var now = Util_.nowIso();
    var row = {
      id: Util_.uuid(), name: name, description: description,
      docxFileId: file.getId(), docxFileName: docx.fileName, docxSizeBytes: String(docx.bytes.length),
      documentTitle: documentTitle, logoFileId: '', logoFileName: '',
      isActive: 'true', uploadedBy: actor.id, createdAt: now, updatedAt: now,
      isDefault: 'false', deletedAt: '', mappingFileId: '', mappingSource: '', mappingSummary: '', analyzedAt: '',
      docxInfo: JSON.stringify(docx.info)
    };
    try {
      Db_.withLock(function () {
        // Cek ulang di dalam lock: dua unggahan bersamaan dengan nama sama tidak boleh lolos.
        if (nameTaken(name, null)) throw new AppError_('name_taken', 'Nama template sudah dipakai.');
        if (!rows().some(function (x) { return Util_.toBool(x.isDefault) && isAvailable(x); }) && !defaultTemplate()) row.isDefault = 'true';
        Db_.insert('Templates', row);
      });
    } catch (e) {
      Drive_.trash(file.getId());
      throw e;
    }
    log(actor, 'template.uploaded', row, { name: name, sizeBytes: docx.bytes.length });
    var analysis = analyzeRow(Db_.findById('Templates', row.id));
    return { template: viewOne(row.id), analysis: analysis };
  }

  /** Ganti file DOCX template. File lama tetap disimpan di Drive (tidak dihapus). */
  function replaceFile(actor, payload) {
    payload = payload || {};
    var t = getLive(payload.id);
    var docx = docxFromPayload(payload);
    var file = Drive_.folder('TEMPLATES').createFile(Utilities.newBlob(docx.bytes, DOCX_MIME, docx.fileName));
    Db_.withLock(function () {
      Db_.update('Templates', t.id, {
        docxFileId: file.getId(), docxFileName: docx.fileName, docxSizeBytes: String(docx.bytes.length),
        docxInfo: JSON.stringify(docx.info), mappingSource: '', mappingSummary: '', analyzedAt: '', updatedAt: Util_.nowIso()
      });
    });
    log(actor, 'template.file_replaced', t, { name: t.name, previousFileId: t.docxFileId });
    var analysis = analyzeRow(Db_.findById('Templates', t.id));
    return { template: viewOne(t.id), analysis: analysis };
  }

  function update(actor, payload) {
    payload = payload || {};
    var t = getLive(payload.id);
    var patch = {};
    var changed = [];
    if (payload.name !== undefined) {
      patch.name = text(payload.name, 'Nama template', true, 120);
      if (nameTaken(patch.name, t.id)) throw new AppError_('name_taken', 'Nama template sudah dipakai.');
      if (patch.name !== t.name) changed.push('name');
    }
    if (payload.description !== undefined) {
      patch.description = text(payload.description, 'Deskripsi', false, 500);
      if (patch.description !== t.description) changed.push('description');
    }
    if (payload.documentTitle !== undefined) {
      patch.documentTitle = text(payload.documentTitle, 'Judul dokumen', false, 200);
      if (patch.documentTitle !== t.documentTitle) changed.push('documentTitle');
    }
    if (!changed.length) return { template: viewOne(t.id) };
    patch.updatedAt = Util_.nowIso();
    Db_.withLock(function () {
      if (patch.name && nameTaken(patch.name, t.id)) throw new AppError_('name_taken', 'Nama template sudah dipakai.');
      Db_.update('Templates', t.id, patch);
    });
    log(actor, 'template.updated', t, { fields: changed });
    return { template: viewOne(t.id) };
  }

  /** Aktif = bisa dipilih saat export. Template default tidak bisa dinonaktifkan. */
  function setActive(actor, payload) {
    payload = payload || {};
    var t = getLive(payload.id);
    var active = payload.active === undefined ? true : !!payload.active;
    var def = defaultTemplate();
    if (!active && def && def.id === t.id) {
      throw new AppError_('is_default', 'Template default tidak bisa dinonaktifkan. Jadikan template lain sebagai default terlebih dahulu.');
    }
    Db_.withLock(function () { Db_.update('Templates', t.id, { isActive: String(active), updatedAt: Util_.nowIso() }); });
    log(actor, active ? 'template.activated' : 'template.deactivated', t);
    return list();
  }

  function setDefault(actor, payload) {
    var t = getLive(payload && payload.id);
    if (!Util_.toBool(t.isActive)) throw new AppError_('inactive', 'Aktifkan template ini terlebih dahulu sebelum dijadikan default.');
    var now = Util_.nowIso();
    Db_.withLock(function () {
      rows().forEach(function (x) {
        var should = x.id === t.id;
        if (Util_.toBool(x.isDefault) !== should) Db_.update('Templates', x.id, { isDefault: String(should), updatedAt: now });
      });
    });
    log(actor, 'template.default_set', t);
    return list();
  }

  /** Hapus dari daftar (soft delete). File template dan dokumen MoM yang sudah dibuat tetap ada. */
  function remove(actor, payload) {
    var t = getLive(payload && payload.id);
    Db_.withLock(function () {
      Db_.update('Templates', t.id, { deletedAt: Util_.nowIso(), isActive: 'false', isDefault: 'false', updatedAt: Util_.nowIso() });
    });
    log(actor, 'template.deleted', t);
    var def = defaultTemplate();
    return { ok: true, newDefault: def ? def.name : 'Template bawaan' };
  }

  function uploadLogo(actor, payload) {
    payload = payload || {};
    var t = getLive(payload.id);
    var fileName = Util_.safeFileName(payload.fileName);
    var ext = Util_.fileExtension(fileName);
    if (!LOGO_TYPES[ext]) throw new AppError_('validation_error', 'Logo harus berformat PNG atau JPG.');
    var bytes = decodeChecked(payload.data, Config_.UPLOAD.LOGO_MAX_BYTES, ext === 'png' ? 'png' : 'jpg');
    var file = Drive_.folder('TEMPLATES').createFile(Utilities.newBlob(bytes, LOGO_TYPES[ext], fileName));
    var oldLogo = t.logoFileId;
    Db_.withLock(function () {
      Db_.update('Templates', t.id, { logoFileId: file.getId(), logoFileName: fileName, updatedAt: Util_.nowIso() });
    });
    if (oldLogo) Drive_.trash(oldLogo);
    log(actor, 'template.logo_updated', t);
    return { template: viewOne(t.id) };
  }

  function viewOne(id) {
    var def = defaultTemplate();
    return view(Db_.findById('Templates', id), Users_.nameMap(), def && def.id);
  }

  // ---------- Analisis struktur ----------

  /**
   * Analisis struktur satu template dan simpan rencana pemetaannya.
   * AI dipakai bila aktif; bila gagal atau tidak yakin, pola struktur dipakai sebagai cadangan.
   */
  function analyzeRow(t) {
    var blob = DriveApp.getFileById(t.docxFileId).getBlob();
    var pkg = Docx_.inspect(blob);
    var stored = { version: 2, templateId: t.id, docxFileId: t.docxFileId, source: '', plan: null, aiError: '', info: pkg.info, analyzedAt: Util_.nowIso() };
    if (pkg.info.hasPlaceholder) {
      stored.source = 'placeholder';
    } else {
      var model = Mapper_.parse(pkg.documentXml);
      var heur = Mapper_.validate(model, Mapper_.heuristicPlan(model));
      stored.plan = heur;
      stored.source = Mapper_.isEmptyPlan(heur) ? 'append' : 'heuristic';
      if (Ai_.isConfigured()) {
        try {
          var ai = Mapper_.validate(model, Mapper_.aiPlan(model));
          if (!Mapper_.isEmptyPlan(ai)) {
            stored.plan = Mapper_.merge(model, ai, heur);
            stored.source = 'ai';
          } else {
            stored.aiError = 'AI tidak menemukan bagian yang bisa dipetakan dengan yakin.';
          }
        } catch (e) {
          stored.aiError = String(e && e.message || e).slice(0, 300);
          console.warn('Analisis AI template gagal: ' + stored.aiError);
        }
      } else {
        stored.aiError = 'Pemrosesan AI belum diaktifkan; memakai pola struktur.';
      }
    }
    var summary = Mapper_.describe(stored.plan, stored.source, pkg.info.hasPlaceholder ? null : Mapper_.parse(pkg.documentXml));
    if (stored.aiError && stored.source !== 'ai' && stored.source !== 'placeholder') summary.push('Analisis AI: ' + stored.aiError);
    stored.summary = summary;
    var json = JSON.stringify(stored);
    var fileId = t.mappingFileId;
    var written = false;
    if (fileId) {
      try { DriveApp.getFileById(fileId).setContent(json); written = true; } catch (e) { written = false; }
    }
    if (!written) fileId = Drive_.folder('TEMPLATES').createFile(Utilities.newBlob(json, 'application/json', t.id + ' - pemetaan.json')).getId();
    Db_.withLock(function () {
      Db_.update('Templates', t.id, {
        mappingFileId: fileId, mappingSource: stored.source, mappingSummary: summary.join('\n').slice(0, 3000),
        analyzedAt: stored.analyzedAt, docxInfo: JSON.stringify(pkg.info), updatedAt: Util_.nowIso()
      });
    });
    return { source: stored.source, summary: summary, aiError: stored.aiError };
  }

  /** Analisis ulang semua template yang belum dihapus (dari editor, mis. setelah pembaruan sistem). */
  function analyzeAll() {
    return rows().filter(function (t) { return !isDeleted(t) && t.docxFileId; }).map(function (t) {
      try {
        var r = analyzeRow(t);
        return { name: t.name, ok: true, source: r.source, aiError: r.aiError, summary: r.summary };
      } catch (e) {
        return { name: t.name, ok: false, error: e.message };
      }
    });
  }

  function analyze(actor, payload) {
    var t = getLive(payload && payload.id);
    var r = analyzeRow(t);
    log(actor, 'template.analyzed', t, { name: t.name, source: r.source });
    return { template: viewOne(t.id), analysis: r };
  }

  /** Rencana tersimpan untuk template; dianalisis dulu bila belum ada atau file template berganti. */
  function planFor(t) {
    if (t.mappingFileId) {
      try {
        var stored = JSON.parse(DriveApp.getFileById(t.mappingFileId).getBlob().getDataAsString('UTF-8'));
        if (stored && stored.docxFileId === t.docxFileId) return stored;
      } catch (e) { console.warn('Rencana pemetaan tidak terbaca, dianalisis ulang: ' + e.message); }
    }
    analyzeRow(t);
    var fresh = Db_.findById('Templates', t.id);
    return JSON.parse(DriveApp.getFileById(fresh.mappingFileId).getBlob().getDataAsString('UTF-8'));
  }

  /**
   * Template untuk satu export. templateId: pilihan pengguna ('builtin' = template bawaan).
   * Tanpa pilihan: template terakhir meeting ini bila masih tersedia, lalu default, lalu bawaan.
   */
  function resolveForExport(templateId, lastTemplateId) {
    var builtin = function () { return { template: null, blob: Docx_.defaultTemplateBlob(), plan: null }; };
    if (templateId === BUILTIN_ID) return builtin();
    var t = null;
    if (templateId) {
      t = Db_.findById('Templates', templateId);
      if (!t || isDeleted(t)) throw new AppError_('template_unavailable', 'Template yang dipilih sudah dihapus. Pilih template lain.');
      if (!isAvailable(t)) throw new AppError_('template_unavailable', 'Template "' + t.name + '" sedang nonaktif dan tidak bisa dipakai untuk export baru.');
    } else {
      var last = lastTemplateId ? Db_.findById('Templates', lastTemplateId) : null;
      t = last && isAvailable(last) ? last : defaultTemplate();
    }
    if (!t) return builtin();
    var blob;
    try { blob = DriveApp.getFileById(t.docxFileId).getBlob(); } catch (e) {
      if (templateId) throw new AppError_('template_unavailable', 'File template "' + t.name + '" tidak bisa dibaca di Drive.');
      console.warn('Template tidak bisa dibaca, memakai template bawaan: ' + e.message);
      return builtin();
    }
    return { template: t, blob: blob, plan: planFor(t) };
  }

  /** Detail untuk pratinjau: info file, isi paket, dan rencana pemetaan. */
  function detail(payload) {
    var t = getLive(payload && payload.id);
    var v = viewOne(t.id);
    var stored = null;
    try { stored = t.mappingFileId ? JSON.parse(DriveApp.getFileById(t.mappingFileId).getBlob().getDataAsString('UTF-8')) : null; } catch (e) { stored = null; }
    v.aiError = stored ? stored.aiError || '' : '';
    return { template: v };
  }

  return {
    list: list, options: options, upload: upload, replaceFile: replaceFile, update: update, setActive: setActive,
    setDefault: setDefault, remove: remove, uploadLogo: uploadLogo, analyze: analyze, analyzeAll: analyzeAll, detail: detail,
    defaultTemplate: defaultTemplate, planFor: planFor, resolveForExport: resolveForExport, BUILTIN_ID: BUILTIN_ID
  };
})();
