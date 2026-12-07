/**
 * Integrasi Google Drive.
 *
 * Semua file dibuat di Drive milik akun yang men-deploy Web App dan TIDAK pernah dibagikan
 * (tidak ada setSharing / addViewer). Pengguna aplikasi mengunduh file lewat aplikasi
 * setelah server memeriksa hak aksesnya.
 */
var Drive_ = (function () {
  var DRIVE_UPLOAD_URL = 'https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id,name,mimeType,size';
  var DRIVE_FILES_URL = 'https://www.googleapis.com/drive/v3/files/';

  // Dibaca saat dipanggil (bukan saat file dimuat) agar tidak bergantung urutan file .gs.
  function folderProp(kind) {
    return Config_.PROPS[kind + '_FOLDER_ID'];
  }

  function folder(kind) {
    return DriveApp.getFolderById(folderId(kind));
  }

  function folderId(kind) {
    var id = Props_.get(folderProp(kind));
    if (!id) throw new AppError_('not_configured', 'Folder Google Drive belum disiapkan. Jalankan fungsi setup.');
    return id;
  }

  /** Simpan file kecil (template, logo, transkrip, MoM) dari base64. */
  function saveBase64(kind, fileName, mimeType, base64) {
    var bytes = Utilities.base64Decode(base64);
    var blob = Utilities.newBlob(bytes, mimeType, Util_.safeFileName(fileName));
    var file = folder(kind).createFile(blob);
    return { id: file.getId(), name: file.getName(), size: bytes.length };
  }

  function trash(fileId) {
    if (!fileId) return;
    try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) { console.warn('Gagal memindahkan file ke trash: ' + e.message); }
  }

  /** Isi file sebagai base64 untuk diunduh lewat aplikasi (dibatasi ukurannya). */
  function readForDownload(fileId) {
    var file = DriveApp.getFileById(fileId);
    if (file.getSize() > Config_.UPLOAD.DOWNLOAD_MAX_BYTES) {
      throw new AppError_('file_too_large', 'File terlalu besar untuk diunduh lewat aplikasi.');
    }
    var blob = file.getBlob();
    return { fileName: file.getName(), mimeType: blob.getContentType(), base64: Utilities.base64Encode(blob.getBytes()) };
  }

  // ---------- Resumable upload untuk rekaman berukuran besar ----------

  function authHeaders() {
    return { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  }

  /** Membuka sesi upload Drive dan mengembalikan URL sesi (hanya disimpan di server). */
  function startResumable(kind, fileName, mimeType, sizeBytes) {
    var headers = authHeaders();
    headers['X-Upload-Content-Type'] = mimeType;
    headers['X-Upload-Content-Length'] = String(sizeBytes);
    var res = UrlFetchApp.fetch(DRIVE_UPLOAD_URL, {
      method: 'post',
      contentType: 'application/json; charset=UTF-8',
      headers: headers,
      payload: JSON.stringify({ name: Util_.safeFileName(fileName), mimeType: mimeType, parents: [folderId(kind)] }),
      muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    var location = res.getHeaders()['Location'] || res.getHeaders()['location'];
    if (code !== 200 || !location) {
      console.error('Drive resumable start gagal: HTTP ' + code);
      throw new AppError_('upload_failed', 'Gagal memulai unggahan ke Google Drive. Coba lagi.');
    }
    return location;
  }

  /**
   * Kirim satu potongan file. Mengembalikan {done:false} atau {done:true, fileId}.
   * Google Drive membalas 308 untuk potongan yang belum terakhir.
   */
  function uploadChunk(sessionUrl, bytes, offset, totalBytes) {
    var end = offset + bytes.length - 1;
    var res = UrlFetchApp.fetch(sessionUrl, {
      method: 'put',
      contentType: 'application/octet-stream',
      headers: { 'Content-Range': 'bytes ' + offset + '-' + end + '/' + totalBytes },
      payload: bytes,
      muteHttpExceptions: true,
      followRedirects: false
    });
    var code = res.getResponseCode();
    if (code === 308) return { done: false };
    if (code === 200 || code === 201) {
      var body = JSON.parse(res.getContentText());
      return { done: true, fileId: body.id };
    }
    console.error('Drive resumable chunk gagal: HTTP ' + code);
    throw new AppError_('upload_failed', 'Unggahan ke Google Drive terputus. Coba unggah ulang.');
  }

  function cancelResumable(sessionUrl) {
    try {
      UrlFetchApp.fetch(sessionUrl, { method: 'delete', muteHttpExceptions: true });
    } catch (e) { /* sesi upload akan kedaluwarsa sendiri */ }
  }

  /** Baca sebagian file (untuk AI Worker mengunduh rekaman bertahap). */
  function readRange(fileId, offset, length) {
    var res = UrlFetchApp.fetch(DRIVE_FILES_URL + encodeURIComponent(fileId) + '?alt=media', {
      method: 'get',
      headers: (function () { var h = authHeaders(); h.Range = 'bytes=' + offset + '-' + (offset + length - 1); return h; })(),
      muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    if (code !== 200 && code !== 206) {
      console.error('Drive range read gagal: HTTP ' + code);
      throw new AppError_('drive_error', 'Gagal membaca file rekaman.');
    }
    return res.getContent();
  }

  /** Dipakai setup: cari subfolder dengan nama tertentu, buat bila belum ada. */
  function ensureChildFolder(parent, name) {
    var it = parent.getFoldersByName(name);
    return it.hasNext() ? it.next() : parent.createFolder(name);
  }

  return {
    folder: folder,
    saveBase64: saveBase64,
    trash: trash,
    readForDownload: readForDownload,
    startResumable: startResumable,
    uploadChunk: uploadChunk,
    cancelResumable: cancelResumable,
    readRange: readRange,
    ensureChildFolder: ensureChildFolder,
    folderProp: folderProp
  };
})();
