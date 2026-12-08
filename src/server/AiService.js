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

  /** Model cadangan (opsional) bila model utama sedang kelebihan beban (HTTP 503). */
  function fallbackModel() {
    var m = Props_.get(Config_.PROPS.GEMINI_FALLBACK_MODEL);
    return m && m !== model() ? m : '';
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
    var body = { contents: [{ role: 'user', parts: parts }], generationConfig: generationConfig };
    var url = function (m) { return BASE + '/v1beta/models/' + encodeURIComponent(m) + ':generateContent'; };
    try {
      return json(url(model()), body);
    } catch (e) {
      var fb = fallbackModel();
      if (!(e instanceof AiError_) || e.code !== 'ai_unavailable' || !fb) throw e;
      console.warn('Model ' + model() + ' sibuk, mencoba model cadangan ' + fb);
      try { return json(url(fb), body); }
      catch (e2) { throw e2 instanceof AiError_ && !e2.retryable ? e : e2; } // cadangan salah konfigurasi: laporkan galat asli
    }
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

  var STR = { type: 'STRING' };
  function obj(props) {
    var p = {};
    props.forEach(function (k) { p[k] = STR; });
    return { type: 'OBJECT', properties: p, required: props };
  }
  function arr(items) { return { type: 'ARRAY', items: items }; }

  /** Bagian 1: gambaran meeting dan pembahasan (Activity / Development). */
  var OVERVIEW_SCHEMA = {
    type: 'OBJECT',
    properties: {
      waktu: STR,
      tempat: STR,
      ringkasan: STR,
      peserta: arr(obj(['nama', 'jabatan'])),
      activities: arr(obj(['judul', 'uraian', 'pic', 'status', 'remarks']))
    },
    required: ['waktu', 'tempat', 'ringkasan', 'peserta', 'activities']
  };

  /** Bagian 2: keputusan, action item, tindak lanjut, lampiran. */
  var OUTCOME_SCHEMA = {
    type: 'OBJECT',
    properties: {
      keputusan: arr(obj(['judul', 'uraian'])),
      actionItems: arr(obj(['tugas', 'pic', 'deadline', 'hasil', 'ketergantungan', 'status'])),
      followUps: arr(STR),
      appendix: arr(obj(['judul', 'uraian'])),
      perluKonfirmasi: arr(STR)
    },
    required: ['keputusan', 'actionItems', 'followUps', 'appendix', 'perluKonfirmasi']
  };

  var COMMON_RULES = [
    'Kamu adalah notulis rapat profesional yang sangat teliti. Kamu menyusun Minutes of Meeting (MoM) dalam Bahasa Indonesia yang baku dan jelas dari transkrip rapat di bawah.',
    'Pembaca MoM adalah orang yang TIDAK menghadiri rapat; mereka harus bisa memahami apa yang dibahas, apa yang diputuskan, dan siapa mengerjakan apa.',
    '',
    'ATURAN KEJUJURAN (wajib):',
    '- Gunakan hanya informasi yang ada di transkrip. Jangan mengarang nama, jabatan, angka, tanggal, keputusan, PIC, status, atau tenggat.',
    '- Label "Pembicara 1", "Pembicara 2", dst. bukan nama orang. Jangan pernah menulisnya sebagai PIC atau peserta.',
    '- Pembicara tidak otomatis menjadi PIC. PIC hanya diisi bila transkrip jelas menyebut siapa yang bertanggung jawab atau menyanggupi.',
    '- Usulan, pendapat, atau rencana yang belum disepakati jangan ditulis seolah-olah keputusan atau komitmen.',
    '- Pertahankan nama orang, perusahaan, produk, istilah teknis, angka, satuan, mata uang, dan tanggal persis seperti di transkrip.',
    '- Bila sebuah nama, angka, atau istilah tidak terdengar jelas di transkrip, tulis apa adanya lalu tambahkan "(perlu dicek)".',
    '- Field yang informasinya tidak ada di transkrip diisi string kosong "". Sistem akan menampilkannya sebagai "Belum ditentukan" atau "Perlu konfirmasi".',
    '- Analisis SELURUH transkrip dari awal sampai akhir. Jangan hanya bagian awal. Jangan memangkas detail penting demi membuat hasil lebih pendek.',
    '- Tulis dengan bahasa profesional, spesifik, dan tidak bertele-tele. Jangan mengulang kalimat yang sama di beberapa bagian.'
  ];

  function meetingHeader(meta) {
    return 'Judul rapat: ' + meta.title + '. Tanggal rapat: ' + meta.meetingDate + '.';
  }

  function runJson(prompt, schema, label) {
    var out = textOf(generate([{ text: prompt }], {
      temperature: 0.2, maxOutputTokens: 32768, responseMimeType: 'application/json', responseSchema: schema
    }));
    try { return JSON.parse(out.text); } catch (e) {
      throw new AiError_('ai_bad_output', 'Hasil analisis ' + label + ' dari layanan AI tidak terbaca' +
        (out.truncated ? ' (terlalu panjang)' : '') + '. Sistem akan mencoba lagi otomatis.', true);
    }
  }

  /** Bagian 1: waktu, tempat, ringkasan komprehensif, peserta, dan seluruh pembahasan. */
  function analyzeOverview(transcript, meta) {
    var prompt = COMMON_RULES.concat([
      '',
      meetingHeader(meta),
      '',
      'TUGAS: isi field berikut.',
      '- "waktu": jam rapat bila disebut (mis. "09.00 - 10.30 WIB"). Kosong bila tidak disebut.',
      '- "tempat": lokasi atau media rapat bila disebut (mis. ruang rapat, Zoom, Google Meet). Kosong bila tidak disebut.',
      '- "ringkasan": ringkasan komprehensif beberapa paragraf (pisahkan paragraf dengan satu baris kosong).',
      '  Paragraf pertama: konteks dan tujuan rapat serta daftar topik utama.',
      '  Lalu satu paragraf per topik utama: latar belakang, kondisi/situasi yang disampaikan, pendapat dan masukan penting, kendala, alternatif solusi yang dibahas, dan kesimpulan topik itu.',
      '  Panjang ringkasan mengikuti isi rapat. Rapat yang membahas banyak topik harus menghasilkan ringkasan yang mencakup semua topik.',
      '- "peserta": orang yang jelas disebut namanya sebagai peserta atau ikut berbicara. "jabatan" diisi hanya bila disebut (mis. jabatan, divisi, atau perusahaan). Jangan menduplikasi orang yang sama.',
      '- "activities": daftar pembahasan / pekerjaan untuk tabel "Activity / Development". Ini bagian terpenting.',
      '  * Satu baris untuk setiap pokok bahasan, proyek, pekerjaan, atau isu yang BERBEDA. Jangan menggabungkan beberapa pembahasan berbeda menjadi satu baris umum. Tidak ada batas jumlah baris; rapat panjang biasanya menghasilkan belasan hingga puluhan baris.',
      '  * Urutkan sesuai urutan pembahasan di rapat.',
      '  * "judul": nama pokok bahasan singkat dan spesifik (2 sampai 8 kata), mis. "Sewa isotank T75".',
      '  * "uraian": 2 sampai 5 kalimat: apa yang dibahas atau dikerjakan; kondisi atau progres saat ini (sertakan angka, nama vendor, dokumen, tanggal); permasalahan atau kebutuhan yang ditemukan; tindak lanjut yang diperlukan bila ada.',
      '  * "pic": orang/tim yang bertanggung jawab atas pokok bahasan ini, hanya bila disebut jelas. Bila lebih dari satu, pisahkan dengan koma.',
      '  * "status": salah satu dari "Done", "On Progress", "Pending", "Planned", hanya bila kondisinya jelas dari transkrip. Selain itu kosong.',
      '  * "remarks": deadline, tanggal target, ketergantungan, atau catatan penting singkat. Kosong bila tidak ada.',
      '',
      'TRANSKRIP:',
      transcript
    ]).join('\n');
    return runJson(prompt, OVERVIEW_SCHEMA, 'pembahasan');
  }

  /** Bagian 2: keputusan, action item, follow-up, appendix, hal yang perlu dikonfirmasi. */
  function analyzeOutcomes(transcript, meta, activityTitles) {
    var prompt = COMMON_RULES.concat([
      '',
      meetingHeader(meta),
      activityTitles && activityTitles.length ? 'Pokok bahasan yang sudah dicatat (sebagai acuan, jangan ditulis ulang): ' + activityTitles.join('; ') + '.' : '',
      '',
      'TUGAS: isi field berikut.',
      '- "keputusan": SEMUA keputusan yang benar-benar disepakati atau ditetapkan dalam rapat. Tidak ada batas jumlah.',
      '  * "judul": inti keputusan dalam satu frasa singkat.',
      '  * "uraian": apa yang diputuskan, konteks atau alasannya, dan implikasi atau konsekuensinya bila disebut.',
      '  * Usulan, opini, atau hal yang masih akan dibahas BUKAN keputusan; masukkan ke "followUps" atau "perluKonfirmasi".',
      '- "actionItems": SEMUA pekerjaan atau komitmen yang harus dilakukan setelah rapat. Tidak ada batas jumlah.',
      '  * Setiap kalimat seperti "X akan ...", "X diminta ...", "tolong X ...", "X menyiapkan/mengirim/mengecek ...", atau tugas yang disanggupi seseorang WAJIB masuk "actionItems" (bukan "followUps"), meskipun tenggatnya tidak disebut.',
      '  * "tugas": kalimat spesifik dan lengkap: siapa melakukan apa, kepada/dengan siapa, tentang apa, dan untuk tujuan apa. Hindari kalimat umum seperti "melakukan koordinasi lebih lanjut" atau "follow-up vendor" bila transkrip menjelaskan isinya.',
      '  * "pic": penanggung jawab, hanya bila disebut atau jelas menyanggupi.',
      '  * "deadline": target waktu persis seperti disebut (mis. "12 Desember 2026", "minggu depan", "sebelum rapat berikutnya"). Kosong bila tidak disebut.',
      '  * "hasil": hasil atau keluaran yang diharapkan, bila disebut atau jelas dari konteks.',
      '  * "ketergantungan": pekerjaan, persetujuan, atau pihak lain yang ditunggu, bila ada.',
      '  * "status": "Belum mulai", "On Progress", atau "Menunggu konfirmasi" bila jelas; selain itu kosong.',
      '- "followUps": hanya tindak lanjut yang BUKAN tugas seseorang: hal yang masih menunggu keputusan, persetujuan, atau respons pihak luar; isu yang dibawa ke rapat berikutnya; dan jadwal rapat berikutnya bila disebut. Jangan mengulang isi "actionItems". Satu kalimat spesifik per butir.',
      '- "appendix": data pendukung yang BELUM tertulis di pokok bahasan, mis. rincian angka (harga, volume, kapasitas, HPP), daftar dokumen, nomor/nama regulasi, spesifikasi teknis, atau kutipan informasi penting dari peserta. Jangan menyalin atau merangkum ulang pokok bahasan; jangan memakai judul pokok bahasan sebagai judul appendix. Boleh kosong bila tidak ada data tambahan. "judul" singkat, "uraian" berisi detailnya.',
      '- "perluKonfirmasi": hal yang tidak jelas atau ambigu dan perlu dicek ulang: bagian audio yang tidak jelas, PIC atau tenggat yang tidak pasti, angka yang diragukan, atau keputusan yang belum tegas. Satu kalimat spesifik per butir.',
      '',
      'TRANSKRIP:',
      transcript
    ]).join('\n');
    return runJson(prompt, OUTCOME_SCHEMA, 'keputusan dan tindak lanjut');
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
    fallbackModel: fallbackModel,
    startUpload: startUpload,
    uploadChunk: uploadChunk,
    getFile: getFile,
    deleteFile: deleteFile,
    estimateDurationSec: estimateDurationSec,
    transcribeSegment: transcribeSegment,
    analyzeOverview: analyzeOverview,
    generateJson: runJson,
    analyzeOutcomes: analyzeOutcomes,
    listModels: listModels,
    mmss: mmss
  };
})();
