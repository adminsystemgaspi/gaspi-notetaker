/**
 * Klien Gemini API (Google AI Studio) untuk transkripsi dan ringkasan rapat.
 *
 * - API key dibaca dari Script Property GEMINI_API_KEY dan dikirim lewat header
 *   x-goog-api-key, tidak pernah lewat URL, log, atau respons ke browser.
 * - Setiap panggilan dibuat kecil (< 60 detik, batas UrlFetch) supaya proses panjang
 *   bisa dipecah ke beberapa eksekusi trigger.
 * - Error dikelompokkan: retryable (kuota, jaringan, server sibuk) diulang otomatis;
 *   selain itu langsung ditandai gagal dengan pesan yang bisa dibaca pengguna.
 */
function AiError_(code, message, retryable) {
  this.name = 'AiError';
  this.code = code;
  this.message = message;
  this.retryable = !!retryable;
}
AiError_.prototype = Object.create(Error.prototype);
AiError_.prototype.constructor = AiError_;

var Ai_ = (function () {
  var BASE = 'https://generativelanguage.googleapis.com';

  function apiKey() {
    var key = Props_.get(Config_.PROPS.GEMINI_API_KEY);
    if (!key) throw new AiError_('not_configured', 'Pemrosesan AI belum diaktifkan oleh Superadmin.', false);
    return key;
  }

  function model() {
    return Props_.get(Config_.PROPS.GEMINI_MODEL) || Config_.PROCESSING.DEFAULT_MODEL;
  }

  function isConfigured() {
    return !!Props_.get(Config_.PROPS.GEMINI_API_KEY);
  }

  /** Ubah respons gagal menjadi AiError_ tanpa membocorkan detail teknis ke pengguna. */
  function toError(code, bodyText) {
    var detail = '';
    try { detail = (JSON.parse(bodyText).error || {}).message || ''; } catch (e) { detail = ''; }
    detail = String(detail).slice(0, 200);
    console.warn('Gemini HTTP ' + code + ': ' + detail);
    if (code === 429) return new AiError_('rate_limited', 'Kuota layanan AI sedang penuh. Sistem akan mencoba lagi otomatis.', true);
    if (code >= 500) return new AiError_('ai_unavailable', 'Layanan AI sedang sibuk. Sistem akan mencoba lagi otomatis.', true);
    if (code === 401 || code === 403) return new AiError_('ai_auth', 'API key layanan AI tidak valid atau tidak punya akses. Hubungi Superadmin.', false);
    if (code === 404) return new AiError_('ai_not_found', 'File atau model AI tidak ditemukan.', false);
    return new AiError_('ai_rejected', 'Layanan AI menolak permintaan' + (detail ? ': ' + detail : '.'), false);
  }

  function fetch(url, options) {
    options = options || {};
    options.muteHttpExceptions = true;
    options.headers = options.headers || {};
    options.headers['x-goog-api-key'] = apiKey();
    var res;
    try {
      res = UrlFetchApp.fetch(url, options);
    } catch (e) {
      console.warn('Gemini fetch error: ' + (e && e.message));
      throw new AiError_('network', 'Koneksi ke layanan AI terputus. Sistem akan mencoba lagi otomatis.', true);
    }
    return res;
  }

  function json(url, payload) {
    var res = fetch(url, { method: 'post', contentType: 'application/json', payload: JSON.stringify(payload) });
    var code = res.getResponseCode();
    if (code !== 200) throw toError(code, res.getContentText());
    return JSON.parse(res.getContentText());
  }

  function header(res, name) {
    var headers = res.getHeaders();
    var lower = name.toLowerCase();
    for (var k in headers) if (k.toLowerCase() === lower) return headers[k];
    return '';
  }

  // ---------- Files API (unggah bertahap) ----------

  function startUpload(displayName, mimeType, sizeBytes) {
    var res = fetch(BASE + '/upload/v1beta/files', {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'X-Goog-Upload-Protocol': 'resumable',
        'X-Goog-Upload-Command': 'start',
        'X-Goog-Upload-Header-Content-Length': String(sizeBytes),
        'X-Goog-Upload-Header-Content-Type': mimeType
      },
      payload: JSON.stringify({ file: { display_name: displayName } })
    });
    var code = res.getResponseCode();
    var url = header(res, 'X-Goog-Upload-URL');
    if (code !== 200 || !url) throw toError(code === 200 ? 500 : code, res.getContentText());
    return url;
  }

  /** Kirim satu potongan. Potongan terakhir menyertakan "finalize" dan mengembalikan objek File. */
  function uploadChunk(uploadUrl, bytes, offset, isLast) {
    var res = fetch(uploadUrl, {
      method: 'post',
      contentType: 'application/octet-stream',
      headers: {
        'X-Goog-Upload-Command': isLast ? 'upload, finalize' : 'upload',
        'X-Goog-Upload-Offset': String(offset)
      },
      payload: bytes
    });
    var code = res.getResponseCode();
    if (code !== 200) throw toError(code, res.getContentText());
    if (!isLast) return null;
    var body = JSON.parse(res.getContentText());
    return body.file || body;
  }

  function getFile(name) {
    var res = fetch(BASE + '/v1beta/' + name, { method: 'get' });
    var code = res.getResponseCode();
    if (code !== 200) throw toError(code, res.getContentText());
    return JSON.parse(res.getContentText());
  }

  function deleteFile(name) {
    try { fetch(BASE + '/v1beta/' + name, { method: 'delete' }); } catch (e) { /* file terhapus otomatis setelah 48 jam */ }
  }

  // ---------- Generate ----------

  function textOf(response) {
    var cand = (response.candidates || [])[0];
    if (!cand) {
      var block = response.promptFeedback && response.promptFeedback.blockReason;
      throw new AiError_('ai_blocked', 'Layanan AI tidak mengembalikan hasil' + (block ? ' (' + block + ')' : '') + '.', false);
    }
    if (cand.finishReason === 'SAFETY' || cand.finishReason === 'RECITATION' || cand.finishReason === 'PROHIBITED_CONTENT') {
      throw new AiError_('ai_blocked', 'Layanan AI menolak memproses rekaman ini (' + cand.finishReason + ').', false);
    }
    var parts = (cand.content && cand.content.parts) || [];
    var text = parts.map(function (p) { return p.text || ''; }).join('');
    return { text: text, truncated: cand.finishReason === 'MAX_TOKENS' };
  }

  function generate(parts, generationConfig) {
    return json(BASE + '/v1beta/models/' + encodeURIComponent(model()) + ':generateContent', {
      contents: [{ role: 'user', parts: parts }],
      generationConfig: generationConfig
    });
  }

  function filePart(file) {
    return { file_data: { mime_type: file.mimeType, file_uri: file.uri } };
  }

  /** Perkiraan durasi audio (detik) dari jumlah token. Hanya untuk menampilkan progres. */
  function estimateDurationSec(file) {
    try {
      var r = json(BASE + '/v1beta/models/' + encodeURIComponent(model()) + ':countTokens', {
        contents: [{ role: 'user', parts: [filePart(file)] }]
      });
      var tokens = Number(r.totalTokens) || 0;
      return tokens > 0 ? Math.round(tokens / Config_.PROCESSING.AUDIO_TOKENS_PER_SECOND) : 0;
    } catch (e) {
      if (e instanceof AiError_ && e.retryable) throw e;
      return 0; // tidak fatal: progres tanpa perkiraan durasi
    }
  }

  function mmss(sec) {
    var m = Math.floor(sec / 60), s = sec % 60;
    return (m < 10 ? '0' : '') + m + ':' + (s < 10 ? '0' : '') + s;
  }

  var END_MARK = '[AKHIR_AUDIO]';

  /**
   * Transkrip satu rentang waktu. Mengembalikan {text, ended}.
   * ended=true bila rentang sudah melewati akhir audio.
   */
  function transcribeSegment(file, startSec, endSec, previousTail) {
    var prompt = [
      'Transkripsikan rekaman rapat ini HANYA untuk rentang waktu ' + mmss(startSec) + ' sampai ' + mmss(endSec) + '.',
      'Tulis kata demi kata dalam bahasa aslinya. Jangan menerjemahkan, meringkas, atau menambah komentar.',
      'Format setiap giliran bicara: [MM:SS] Pembicara N: teks. Gunakan label Pembicara 1, Pembicara 2, dan seterusnya secara konsisten.',
      'Gunakan nama asli hanya jika nama itu jelas disebut di rekaman sebagai nama pembicara tersebut.',
      'Bagian yang tidak jelas ditulis [tidak jelas].',
      'Jika tidak ada ucapan pada rentang ini, tulis [TIDAK ADA UCAPAN].',
      'Jika rekaman berakhir sebelum ' + mmss(endSec) + ', tulis transkrip sampai akhir lalu tambahkan baris ' + END_MARK + '.',
      'Jika rentang ini dimulai setelah rekaman berakhir, balas hanya ' + END_MARK + '.'
    ];
    if (previousTail) {
      prompt.push('Sebagai konteks label pembicara, ini akhir transkrip segmen sebelumnya (jangan ditulis ulang):\n' + previousTail);
    }
    var out = textOf(generate([filePart(file), { text: prompt.join('\n') }], { temperature: 0.1, maxOutputTokens: 8192 }));
    var text = out.text.trim();
    var ended = text.indexOf(END_MARK) !== -1;
    text = text.split(END_MARK).join('').trim();
    if (text === '[TIDAK ADA UCAPAN]') text = '';
    if (out.truncated) text += '\n[transkrip segmen ini terpotong]';
    return { text: text, ended: ended };
  }

  var SUMMARY_SCHEMA = {
    type: 'OBJECT',
    properties: {
      ringkasan: { type: 'STRING' },
      poinPenting: { type: 'ARRAY', items: { type: 'STRING' } },
      keputusan: { type: 'ARRAY', items: { type: 'STRING' } },
      actionItems: {
        type: 'ARRAY',
        items: {
          type: 'OBJECT',
          properties: { tugas: { type: 'STRING' }, pic: { type: 'STRING' }, deadline: { type: 'STRING' } },
          required: ['tugas', 'pic', 'deadline']
        }
      },
      peserta: { type: 'ARRAY', items: { type: 'STRING' } },
      perluKonfirmasi: { type: 'ARRAY', items: { type: 'STRING' } }
    },
    required: ['ringkasan', 'poinPenting', 'keputusan', 'actionItems', 'peserta', 'perluKonfirmasi']
  };

  /** Ringkasan MoM terstruktur dari transkrip. Tidak boleh mengarang isi yang tidak ada di transkrip. */
  function summarize(transcript, meta) {
    var prompt = [
      'Kamu menyusun notulen rapat (Minutes of Meeting) dalam Bahasa Indonesia dari transkrip di bawah.',
      'Judul rapat: ' + meta.title + '. Tanggal: ' + meta.meetingDate + '.',
      'Aturan wajib:',
      '- Gunakan hanya informasi yang ada di transkrip. Jangan mengarang nama, angka, keputusan, PIC, atau tenggat.',
      '- Jika PIC atau deadline tidak disebut, isi string kosong.',
      '- Jika keputusan tidak tegas, jangan masukkan ke "keputusan"; masukkan ke "perluKonfirmasi".',
      '- "peserta" hanya berisi nama yang jelas disebut. Jika tidak ada, biarkan kosong.',
      '- "ringkasan" 1 sampai 3 paragraf singkat. Pisahkan paragraf dengan baris kosong.',
      '- "poinPenting" berisi pokok bahasan utama, satu kalimat per poin.',
      '',
      'TRANSKRIP:',
      transcript
    ].join('\n');
    var out = textOf(generate([{ text: prompt }], { temperature: 0.2, responseMimeType: 'application/json', responseSchema: SUMMARY_SCHEMA }));
    var data;
    try { data = JSON.parse(out.text); } catch (e) {
      throw new AiError_('ai_bad_output', 'Hasil ringkasan dari layanan AI tidak terbaca. Sistem akan mencoba lagi otomatis.', true);
    }
    return Results_.normalize(data);
  }

  /** Untuk fungsi cek koneksi di editor: daftar model yang bisa generateContent. */
  function listModels() {
    var res = fetch(BASE + '/v1beta/models?pageSize=200', { method: 'get' });
    var code = res.getResponseCode();
    if (code !== 200) throw toError(code, res.getContentText());
    return (JSON.parse(res.getContentText()).models || [])
      .filter(function (m) { return (m.supportedGenerationMethods || []).indexOf('generateContent') !== -1; })
      .map(function (m) { return String(m.name).replace(/^models\//, ''); });
  }

  return {
    isConfigured: isConfigured,
    model: model,
    startUpload: startUpload,
    uploadChunk: uploadChunk,
    getFile: getFile,
    deleteFile: deleteFile,
    estimateDurationSec: estimateDurationSec,
    transcribeSegment: transcribeSegment,
    summarize: summarize,
    listModels: listModels,
    mmss: mmss
  };
})();
