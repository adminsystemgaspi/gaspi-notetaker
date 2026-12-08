/**
 * Pembuatan dokumen MoM (DOCX) dari template.
 *
 * Template DOCX diisi langsung di level XML (Utilities.unzip/zip), tanpa konversi ke
 * Google Docs, sehingga logo, font, ukuran teks, warna, border, header, footer (termasuk
 * nomor halaman), dan tata letak template tidak berubah. File template asli hanya dibaca;
 * hasilnya selalu file DOCX baru.
 *
 * Tiga cara pengisian, dipilih otomatis:
 * 1. Template ber-placeholder ({{...}}): placeholder diganti. Lihat README bagian 7b.
 * 2. Template berbentuk contoh MoM (mis. "Template MOM GTI"): bagian dikenali dari strukturnya:
 *    judul "[JUDUL ...]", "Date / Time / Venue", sel "Nama [Jabatan]", tabel berkolom
 *    "No | Activity / Development | PIC | DOC | Remarks", serta judul bagian "Key Decisions",
 *    "Follow-ups", dan "Appendix". Baris/paragraf contoh dipakai sebagai cetakan format dan
 *    digandakan sebanyak data (tanpa batas jumlah), lalu contoh aslinya dibuang.
 * 3. Template lain: isi MoM ditambahkan di akhir dokumen.
 */
var Docx_ = (function () {
  var DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  var TO_CONFIRM = 'Perlu dikonfirmasi';
  var LIST_KEYS = ['PESERTA', 'RINGKASAN', 'POIN_PENTING', 'ACTIVITIES', 'KEPUTUSAN', 'PERLU_KONFIRMASI', 'ACTION_ITEMS', 'FOLLOW_UPS', 'APPENDIX'];

  // Paragraf/baris tabel tanpa elemen sejenis di dalamnya (tempered pattern).
  var PARA_RE = /<w:p(?:\s[^>]*)?>(?:(?!<w:p[\s>])[\s\S])*?<\/w:p>/g;
  var ROW_RE = /<w:tr(?:\s[^>]*)?>(?:(?!<w:tr[\s>])[\s\S])*?<\/w:tr>/g;
  var TEXT_RE = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g;

  function esc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function unesc(s) {
    return String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  }

  function paraText(p) {
    var out = '';
    p.replace(TEXT_RE, function (_, t) { out += unesc(t); return _; });
    return out;
  }

  /** Bangun paragraf baru dengan properti paragraf dan run (font, ukuran) dari paragraf asal. */
  function buildPara(sourcePara, text) {
    var pPr = (sourcePara.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || [''])[0];
    var firstRun = (sourcePara.match(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/) || [''])[0];
    var rPr = (firstRun.match(/<w:rPr>[\s\S]*?<\/w:rPr>/) || [''])[0];
    var lines = String(text).split('\n');
    var runs = lines.map(function (line, i) {
      return (i > 0 ? '<w:br/>' : '') + '<w:t xml:space="preserve">' + esc(line) + '</w:t>';
    }).join('');
    return '<w:p>' + pPr + '<w:r>' + rPr + runs + '</w:r></w:p>';
  }

  var NONE = 'Belum ditentukan';

  function titled(x) { return x.judul ? x.judul + ': ' + x.uraian : x.uraian; }

  function sentence(t) { t = String(t || '').trim(); return /[.!?:)]$/.test(t) ? t : t + '.'; }

  /** Action item sebagai potongan teks; label (PIC, Target, ...) ditandai tebal. */
  function actionSegs(a) {
    var segs = [{ text: sentence(a.tugas || TO_CONFIRM) }];
    var add = function (label, value) {
      segs.push({ text: ' ' + label + ': ', bold: true });
      segs.push({ text: sentence(value) });
    };
    add('PIC', a.pic || NONE);
    add('Target', a.deadline || TO_CONFIRM);
    if (a.hasil) add('Hasil yang diharapkan', a.hasil);
    if (a.ketergantungan) add('Ketergantungan', a.ketergantungan);
    if (a.status) add('Status', a.status);
    return segs;
  }

  function actionText(a, i) {
    return (i !== undefined ? (i + 1) + '. ' : '') + actionSegs(a).map(function (g) { return g.text; }).join('');
  }

  function listItems(key, v) {
    switch (key) {
      case 'RINGKASAN': return v.ringkasan ? v.ringkasan.split(/\n\s*\n/).map(function (s) { return s.trim(); }).filter(Boolean) : [];
      case 'ACTION_ITEMS': return v.actionItems.map(actionText);
      case 'PESERTA': return v.peserta.map(function (p) { return p.nama + (p.jabatan ? ' (' + p.jabatan + ')' : ''); });
      case 'POIN_PENTING':
      case 'ACTIVITIES': return v.activities.map(function (a) {
        var meta = ['PIC: ' + (a.pic || NONE), 'Status: ' + (a.status || TO_CONFIRM)];
        if (a.remarks) meta.push(a.remarks);
        return titled(a) + ' (' + meta.join('; ') + ')';
      });
      case 'KEPUTUSAN': return v.keputusan.map(titled);
      case 'FOLLOW_UPS': return v.followUps;
      case 'APPENDIX': return v.appendix.map(titled);
      case 'PERLU_KONFIRMASI': return v.perluKonfirmasi;
    }
    return [];
  }

  function emptyText(key) {
    return {
      PESERTA: 'Tidak disebutkan di rekaman.', KEPUTUSAN: 'Tidak ada keputusan yang tercatat.',
      ACTION_ITEMS: 'Tidak ada action item yang tercatat.', ACTIVITIES: 'Tidak ada pembahasan yang tercatat.',
      POIN_PENTING: 'Tidak ada pembahasan yang tercatat.', FOLLOW_UPS: 'Tidak ada tindak lanjut yang tercatat.',
      APPENDIX: 'Tidak ada.', PERLU_KONFIRMASI: 'Tidak ada.'
    }[key] || '-';
  }

  function scalarValues(v) {
    return {
      JUDUL_DOKUMEN: v.documentTitle || 'Minutes of Meeting',
      JUDUL_MEETING: v.title,
      TANGGAL: v.dateText,
      WAKTU: v.waktu || TO_CONFIRM,
      TEMPAT: v.tempat || TO_CONFIRM,
      WAKTU_UNGGAH: v.uploadedText,
      PENGUNGGAH: v.uploader,
      MEETING_ID: v.meetingId
    };
  }

  function replaceInline(text, v) {
    var scalars = scalarValues(v);
    return text.replace(/\{\{\s*([A-Z_]+)\s*\}\}/g, function (all, key) {
      if (Object.prototype.hasOwnProperty.call(scalars, key)) return scalars[key] || '';
      if (LIST_KEYS.indexOf(key) !== -1) {
        var items = listItems(key, v);
        return items.length ? items.join('; ') : emptyText(key);
      }
      return all; // placeholder tak dikenal dibiarkan apa adanya
    });
  }

  /**
   * Baris tabel berisi {{AI_*}} (action item) atau {{ACT_*}} (Activity / Development)
   * digandakan: satu baris per data, format baris dipertahankan.
   */
  function fillRepeatRows(xml, v) {
    return xml.replace(ROW_RE, function (row) {
      var norm = normalizeParagraphs(row);
      var isAction = /\{\{\s*AI_(NO|TUGAS|PIC|DEADLINE|HASIL)\s*\}\}/.test(norm);
      var isAct = /\{\{\s*ACT_(NO|JUDUL|URAIAN|PIC|STATUS|REMARKS)\s*\}\}/.test(norm);
      if (!isAction && !isAct) return row;
      var list = isAction ? v.actionItems : v.activities;
      var items = list.length ? list : [null];
      return items.map(function (a, i) {
        return cantSplit(norm.replace(PARA_RE, function (p) {
          var t = paraText(p);
          if (t.indexOf('{{') === -1) return p;
          var filled = !a
            ? t.replace(/\{\{\s*(AI|ACT)_URAIAN\s*\}\}|\{\{\s*AI_TUGAS\s*\}\}/g, emptyText(isAction ? 'ACTION_ITEMS' : 'ACTIVITIES')).replace(/\{\{\s*(AI|ACT)_[A-Z]+\s*\}\}/g, '')
            : t.replace(/\{\{\s*(AI|ACT)_NO\s*\}\}/g, String(i + 1))
              .replace(/\{\{\s*AI_TUGAS\s*\}\}/g, a.tugas || TO_CONFIRM)
              .replace(/\{\{\s*AI_DEADLINE\s*\}\}/g, a.deadline || TO_CONFIRM)
              .replace(/\{\{\s*AI_HASIL\s*\}\}/g, a.hasil || '-')
              .replace(/\{\{\s*ACT_JUDUL\s*\}\}/g, a.judul || '')
              .replace(/\{\{\s*ACT_URAIAN\s*\}\}/g, a.judul && !/\{\{\s*ACT_JUDUL\s*\}\}/.test(t) ? a.judul + ': ' + (a.uraian || '') : (a.uraian || ''))
              .replace(/\{\{\s*ACT_STATUS\s*\}\}/g, a.status || TO_CONFIRM)
              .replace(/\{\{\s*ACT_REMARKS\s*\}\}/g, a.remarks || '-')
              .replace(/\{\{\s*(AI|ACT)_PIC\s*\}\}/g, a.pic || NONE);
          return buildPara(p, filled);
        }));
      }).join('');
    });
  }

  /**
   * Baris salinan: buang ID paragraf Word (w14:paraId/textId) agar tidak ganda, dan cegah
   * satu baris terpotong di dua halaman. trPr harus sesudah tblPrEx (urutan skema Word).
   */
  function cantSplit(row) {
    row = row.replace(/\s+w14:(paraId|textId)="[^"]*"/g, '');
    if (/<w:cantSplit\/>/.test(row)) return row;
    if (/<w:trPr>/.test(row)) return row.replace('<w:trPr>', '<w:trPr><w:cantSplit/>');
    if (/<w:trPr\/>/.test(row)) return row.replace('<w:trPr/>', '<w:trPr><w:cantSplit/></w:trPr>');
    var ex = row.match(/^<w:tr(?:\s[^>]*)?>\s*<w:tblPrEx>[\s\S]*?<\/w:tblPrEx>/);
    if (ex) return ex[0] + '<w:trPr><w:cantSplit/></w:trPr>' + row.slice(ex[0].length);
    return row.replace(/^(<w:tr(?:\s[^>]*)?>)/, '$1<w:trPr><w:cantSplit/></w:trPr>');
  }

  /** Word sering memecah "{{KATA}}" ke beberapa run. Satukan run di paragraf yang memuat placeholder. */
  function normalizeParagraphs(xml) {
    return xml.replace(PARA_RE, function (p) {
      var t = paraText(p);
      return t.indexOf('{{') !== -1 && t.indexOf('}}') !== -1 ? buildPara(p, t) : p;
    });
  }

  function fillParagraphs(xml, v) {
    return xml.replace(PARA_RE, function (p) {
      var t = paraText(p);
      if (t.indexOf('{{') === -1) return p;
      var only = t.trim().match(/^\{\{\s*([A-Z_]+)\s*\}\}$/);
      if (only && LIST_KEYS.indexOf(only[1]) !== -1) {
        var items = listItems(only[1], v);
        if (!items.length) items = [emptyText(only[1])];
        return items.map(function (item) { return buildPara(p, item); }).join('');
      }
      return buildPara(p, replaceInline(t, v));
    });
  }

  // ---------- Helper XML (dipakai juga oleh Mapper_) ----------

  var RUN_RE = /<w:r(?:\s[^>]*)?>(?:(?!<w:r[\s>])[\s\S])*?<\/w:r>/g;

  /** rPr dari run pertama yang tebal / tidak tebal; bila tidak ada, turunkan dari run pertama. */
  function runProps(p, bold) {
    var runs = (p.match(RUN_RE) || []).filter(function (r) { return /<w:t[\s>]/.test(r); });
    var rprs = runs.map(function (r) { return (r.match(/<w:rPr>[\s\S]*?<\/w:rPr>/) || ['<w:rPr></w:rPr>'])[0]; });
    var isBold = function (rp) { return /<w:b\/>|<w:b w:val="(1|true|on)"\/>/.test(rp); };
    for (var i = 0; i < rprs.length; i++) if (isBold(rprs[i]) === bold) return rprs[i];
    var base = rprs[0] || (p.match(/<w:pPr>[\s\S]*?(<w:rPr>[\s\S]*?<\/w:rPr>)[\s\S]*?<\/w:pPr>/) || [null, '<w:rPr></w:rPr>'])[1];
    base = base.replace(/<w:b(?:Cs)?(?: w:val="[^"]*")?\/>/g, '');
    return bold ? base.replace('<w:rPr>', '<w:rPr><w:b/><w:bCs/>') : base;
  }

  function run(rPr, text) {
    return '<w:r>' + rPr + String(text).split('\n').map(function (line, i) {
      return (i ? '<w:br/>' : '') + '<w:t xml:space="preserve">' + esc(line) + '</w:t>';
    }).join('') + '</w:r>';
  }

  /** Paragraf baru dengan pPr paragraf contoh. segs: [{text, bold}]. */
  function para(sample, segs) {
    var pPr = (sample.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || [''])[0];
    return '<w:p>' + pPr + segs.filter(function (g) { return g.text !== ''; }).map(function (g) {
      return run(runProps(sample, !!g.bold), g.text);
    }).join('') + '</w:p>';
  }

  /** Template tanpa placeholder dan tanpa struktur dikenal: tambahkan isi MoM di akhir dokumen. */
  function appendBlock(xml, v) {
    var b = function (text) { return '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">' + esc(text) + '</w:t></w:r></w:p>'; };
    var p = function (text) { return '<w:p><w:r><w:t xml:space="preserve">' + esc(text) + '</w:t></w:r></w:p>'; };
    var section = function (title, key) {
      var items = listItems(key, v);
      return b(title) + (items.length ? items : [emptyText(key)]).map(p).join('');
    };
    var block = b(v.title) + p('Tanggal: ' + v.dateText) + p('Waktu: ' + (v.waktu || TO_CONFIRM)) + p('Tempat: ' + (v.tempat || TO_CONFIRM)) +
      section('Peserta', 'PESERTA') + section('Ringkasan', 'RINGKASAN') + section('Activity / Development', 'ACTIVITIES') +
      section('Key Decisions', 'KEPUTUSAN') + section('Action items', 'ACTION_ITEMS') + section('Follow-ups', 'FOLLOW_UPS') +
      section('Appendix', 'APPENDIX') + section('Perlu dikonfirmasi', 'PERLU_KONFIRMASI');
    var idx = xml.lastIndexOf('<w:sectPr');
    if (idx === -1) idx = xml.lastIndexOf('</w:body>');
    return xml.slice(0, idx) + block + xml.slice(idx);
  }

  function isTextPart(name) {
    return /^word\/(document|header\d*|footer\d*)\.xml$/.test(name);
  }

  function sig(bytes, list) {
    for (var i = 0; i < list.length; i++) if (((bytes[i] + 256) % 256) !== list[i]) return false;
    return true;
  }

  /**
   * Buka DOCX sebagai ZIP. Utilities.unzip hanya menerima blob bertipe application/zip,
   * sedangkan file dari Drive bertipe DOCX; karena itu salinan isi dibaca sebagai ZIP.
   * Isi file tidak diubah dan file asli di Drive tidak disentuh.
   */
  function readZip(blobOrBytes) {
    var bytes = Array.isArray(blobOrBytes) || (blobOrBytes && blobOrBytes.length !== undefined && !blobOrBytes.getBytes) ? blobOrBytes : blobOrBytes.getBytes();
    if (!bytes || bytes.length < 4) throw new AppError_('template_invalid', 'File kosong atau terlalu kecil untuk menjadi DOCX.');
    if (sig(bytes, [0xD0, 0xCF, 0x11, 0xE0])) {
      throw new AppError_('template_invalid', 'File ini berformat Word lama (.doc) atau DOCX yang dilindungi kata sandi. Buka di Microsoft Word, hapus kata sandinya bila ada, lalu simpan sebagai "Word Document (.docx)".');
    }
    if (!sig(bytes, [0x50, 0x4B, 0x03, 0x04])) {
      throw new AppError_('template_invalid', 'Isi file bukan DOCX (bukan paket Office Open XML). Mengganti ekstensi menjadi .docx tidak cukup; simpan ulang dari Microsoft Word sebagai .docx.');
    }
    try {
      return Utilities.unzip(Utilities.newBlob(bytes, 'application/zip', 'template.zip'));
    } catch (e) {
      console.warn('Unzip template gagal: ' + (e && e.message));
      throw new AppError_('template_invalid', 'Paket ZIP di dalam file DOCX rusak atau tidak lengkap (mungkin unggahan terpotong). Simpan ulang dari Microsoft Word lalu unggah lagi.');
    }
  }

  function wellFormed(xml, name) {
    try {
      var root = XmlService.parse(xml).getRootElement();
      return root.getName();
    } catch (e) {
      throw new AppError_('template_invalid', 'XML di dalam DOCX rusak (' + name + '): ' + String(e && e.message || '').slice(0, 120));
    }
  }

  /**
   * Validasi DOCX berdasarkan isinya (bukan ekstensi): tanda tangan ZIP, isi paket,
   * content type dokumen Word, XML dokumen utama, dan body. Placeholder tidak wajib ada.
   * Mengembalikan bagian-bagian paket dan ringkasan isi.
   */
  function inspect(blobOrBytes) {
    var parts = readZip(blobOrBytes);
    var byName = {};
    parts.forEach(function (p) { byName[p.getName()] = p; });
    var ct = byName['[Content_Types].xml'];
    if (!ct) throw new AppError_('template_invalid', 'File bukan dokumen Office: [Content_Types].xml tidak ada di dalam paket.');
    var ctXml = ct.getDataAsString('UTF-8');
    if (/macroEnabled/i.test(ctXml)) throw new AppError_('template_invalid', 'Dokumen ber-makro (.docm/.dotm) tidak didukung. Simpan sebagai "Word Document (.docx)".');
    if (!/wordprocessingml\.(document|template)\.main\+xml/.test(ctXml)) {
      throw new AppError_('template_invalid', 'File ini paket Office tetapi bukan dokumen Word (mungkin Excel atau PowerPoint).');
    }
    var doc = byName['word/document.xml'];
    if (!doc) throw new AppError_('template_invalid', 'Bagian isi dokumen (word/document.xml) tidak ada di dalam file.');
    var xml = doc.getDataAsString('UTF-8');
    if (wellFormed(xml, 'word/document.xml') !== 'document' || xml.indexOf('<w:body') === -1) {
      throw new AppError_('template_invalid', 'Isi dokumen tidak berformat WordprocessingML yang valid.');
    }
    var names = Object.keys(byName);
    var texts = {};
    var hasPlaceholder = false;
    names.forEach(function (n) {
      if (!isTextPart(n)) return;
      var x = n === 'word/document.xml' ? xml : byName[n].getDataAsString('UTF-8');
      if (n !== 'word/document.xml') wellFormed(x, n);
      texts[n] = x;
      if (/\{\{\s*[A-Z_]+\s*\}\}/.test(paraTextAll(x))) hasPlaceholder = true;
    });
    var info = {
      parts: names.length,
      tables: (xml.match(/<w:tbl>/g) || []).length,
      paragraphs: (xml.match(/<w:p[\s>]/g) || []).length,
      images: names.filter(function (n) { return /^word\/media\//.test(n); }).length,
      headers: names.filter(function (n) { return /^word\/header\d*\.xml$/.test(n); }).length,
      footers: names.filter(function (n) { return /^word\/footer\d*\.xml$/.test(n); }).length,
      hasPlaceholder: hasPlaceholder
    };
    return { parts: parts, texts: texts, documentXml: xml, info: info };
  }

  /**
   * Isi template. plan (opsional): rencana pemetaan tersimpan untuk template ini.
   * Tanpa rencana: placeholder bila ada, lalu pola struktur, lalu ditambahkan di akhir.
   */
  function fill(templateBlob, v, fileName, plan) {
    var pkg = inspect(templateBlob);
    var mode;
    var report = null;
    var out = pkg.parts.map(function (part) {
      var name = part.getName();
      if (!pkg.texts[name]) return part;
      var xml = pkg.texts[name];
      if (pkg.info.hasPlaceholder) {
        mode = 'placeholder';
        xml = fillRepeatRows(xml, v);
        xml = normalizeParagraphs(xml);
        xml = fillParagraphs(xml, v);
      } else if (name === 'word/document.xml') {
        var p = plan && plan.plan && !Mapper_.isEmptyPlan(plan.plan) ? plan.plan : null;
        mode = p ? plan.source : 'heuristic';
        if (!p) {
          var model = Mapper_.parse(xml);
          p = Mapper_.validate(model, Mapper_.heuristicPlan(model));
        }
        if (Mapper_.isEmptyPlan(p)) { mode = 'append'; xml = appendBlock(xml, v); }
        else { var r = Mapper_.apply(xml, p, v); xml = r.xml; report = r.report; }
      } else {
        return part;
      }
      return Utilities.newBlob(xml, 'application/xml', name);
    });
    var zipped = Utilities.zip(out, fileName);
    var result = Utilities.newBlob(zipped.getBytes(), DOCX_MIME, fileName);
    result.fillMode = mode;
    result.fillReport = report;
    return result;
  }

  function paraTextAll(xml) {
    var out = '';
    xml.replace(TEXT_RE, function (_, t) { out += unesc(t); return _; });
    return out;
  }

  // ---------- Template bawaan (dipakai bila belum ada template aktif) ----------

  function defaultTemplateBlob() {
    var W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    var para = function (text, style) {
      return '<w:p>' + (style ? '<w:pPr><w:pStyle w:val="' + style + '"/></w:pPr>' : '') +
        '<w:r><w:t xml:space="preserve">' + esc(text) + '</w:t></w:r></w:p>';
    };
    var row = function (cells, bold) {
      return '<w:tr>' + cells.map(function (c) {
        return '<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r>' + (bold ? '<w:rPr><w:b/></w:rPr>' : '') +
          '<w:t xml:space="preserve">' + esc(c) + '</w:t></w:r></w:p></w:tc>';
      }).join('') + '</w:tr>';
    };
    var border = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(function (s) {
      return '<w:' + s + ' w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>';
    }).join('') + '</w:tblBorders>';
    var table = function (head, cellsRow) {
      return '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/>' + border + '</w:tblPr>' + row(head, true) + row(cellsRow, false) + '</w:tbl>';
    };
    var body = [
      para('{{JUDUL_DOKUMEN}}', 'Title'),
      para('{{JUDUL_MEETING}}', 'Heading1'),
      para('Tanggal: {{TANGGAL}}'),
      para('Waktu: {{WAKTU}}'),
      para('Tempat: {{TEMPAT}}'),
      para('Peserta', 'Heading2'), para('{{PESERTA}}'),
      para('Ringkasan', 'Heading2'), para('{{RINGKASAN}}'),
      para('Activity / Development', 'Heading2'),
      table(['No', 'Activity / Development', 'PIC', 'DOC', 'Remarks'], ['{{ACT_NO}}', '{{ACT_URAIAN}}', '{{ACT_PIC}}', '{{ACT_STATUS}}', '{{ACT_REMARKS}}']),
      para('Key Decisions', 'Heading2'), para('{{KEPUTUSAN}}'),
      para('Action items', 'Heading2'),
      table(['No', 'Tugas', 'PIC', 'Target', 'Hasil yang diharapkan'], ['{{AI_NO}}', '{{AI_TUGAS}}', '{{AI_PIC}}', '{{AI_DEADLINE}}', '{{AI_HASIL}}']),
      para('Follow-ups', 'Heading2'), para('{{FOLLOW_UPS}}'),
      para('Appendix', 'Heading2'), para('{{APPENDIX}}'),
      para('Perlu dikonfirmasi', 'Heading2'), para('{{PERLU_KONFIRMASI}}')
    ].join('');
    var files = {
      '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>',
      '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
      'word/_rels/document.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
      'word/styles.xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ' + W + '>' +
        '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="240"/></w:pPr><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="240" w:after="80"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style>' +
        '</w:styles>',
      'word/document.xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ' + W + '><w:body>' + body +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>'
    };
    var blobs = Object.keys(files).map(function (name) { return Utilities.newBlob(files[name], 'application/xml', name); });
    return Utilities.zip(blobs, 'template-bawaan.docx');
  }

  var MONTHS = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];

  /** "2026-12-05" -> "5 Desember 2026". */
  function longDate(iso) {
    var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(iso || ''));
    return m ? (+m[3]) + ' ' + MONTHS[+m[2] - 1] + ' ' + m[1] : String(iso || '');
  }

  function formatDate(iso) {
    if (!iso) return '';
    var d = iso.length === 10 ? new Date(iso + 'T00:00:00+07:00') : new Date(iso);
    return Utilities.formatDate(d, 'Asia/Jakarta', iso.length === 10 ? 'dd/MM/yyyy' : 'dd/MM/yyyy HH:mm') + (iso.length === 10 ? '' : ' WIB');
  }

  function valuesFor(meeting, result, template) {
    var owner = Db_.findById('Users', meeting.ownerId);
    var values = result.data;
    values.documentTitle = template && template.documentTitle ? template.documentTitle : 'Minutes of Meeting';
    values.title = meeting.title;
    values.meetingId = meeting.id;
    values.dateText = formatDate(meeting.meetingDate);
    values.dateLong = longDate(meeting.meetingDate);
    values.uploadedText = formatDate(meeting.uploadedAt);
    values.uploader = owner ? (owner.fullName || owner.username) : '';
    return values;
  }

  /**
   * Buat DOCX untuk satu meeting dari hasil tersimpan, simpan sebagai file baru di folder
   * Generated MoM. templateId: template pilihan pengguna untuk export ini; kosong = template yang
   * terakhir dipakai meeting ini bila masih tersedia, lalu template default, lalu template bawaan.
   * Pilihan ini tidak mengubah template default. File export lama dengan template lain tidak
   * disentuh; hanya file lama dengan template yang SAMA yang diganti (dibuat ulang).
   */
  function generateForMeeting(meeting, templateId) {
    var result = Results_.load(meeting);
    if (!result) throw new AppError_('not_ready', 'Hasil meeting belum tersedia.');
    var chosen = Templates_.resolveForExport(templateId, meeting.templateId);
    var values = valuesFor(meeting, result, chosen.template);
    var tplName = chosen.template ? chosen.template.name : 'Template bawaan';
    var fileName = Util_.safeFileName('MoM - ' + meeting.title + ' - ' + meeting.meetingDate + ' - ' + tplName + '.docx');
    var blob = fill(chosen.blob, values, fileName, chosen.plan);
    var file = Drive_.folder('GENERATED_MOM').createFile(blob);
    var previous = meeting.momFileId;
    var previousTemplate = meeting.templateId || '';
    var newTemplateId = chosen.template ? chosen.template.id : '';
    Db_.withLock(function () {
      Db_.update('Meetings', meeting.id, { momFileId: file.getId(), templateId: newTemplateId, updatedAt: Util_.nowIso() });
    });
    if (previous && previous !== file.getId() && previousTemplate === newTemplateId) Drive_.trash(previous);
    return { fileId: file.getId(), fileName: fileName, templateId: newTemplateId, templateName: tplName, fillMode: blob.fillMode, report: blob.fillReport };
  }

  /**
   * Pemeriksaan template aktif untuk Superadmin (dijalankan dari editor): lokasi file, tipe,
   * ukuran, tanda tangan ZIP, isi paket, cara pengisian yang akan dipakai, dan uji isi data contoh.
   * Tidak menyimpan apa pun; file template tidak diubah.
   */
  function diagnose() {
    var t = Templates_.defaultTemplate();
    if (!t) return { ok: true, message: 'Tidak ada template default. Dokumen memakai template bawaan.' };
    var info = { template: t.name, fileId: t.docxFileId, fileName: t.docxFileName };
    var file;
    try { file = DriveApp.getFileById(t.docxFileId); } catch (e) {
      info.error = 'File template tidak ditemukan atau tidak bisa diakses di Drive: ' + e.message;
      return { ok: false, info: info, message: info.error };
    }
    info.driveMimeType = file.getMimeType();
    info.driveSize = file.getSize();
    info.inTrash = file.isTrashed();
    var blob = file.getBlob();
    var bytes = blob.getBytes();
    info.blobContentType = blob.getContentType();
    info.firstBytes = bytes.slice(0, 4).map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join(' ');
    try { Utilities.unzip(blob); info.unzipOriginalBlob = 'berhasil'; } catch (e) { info.unzipOriginalBlob = 'gagal: ' + e.message; }
    try {
      var pkg = inspect(blob);
      info.parts = pkg.parts.map(function (x) { return x.getName(); });
      info.docx = pkg.info;
      var sample = Results_.normalize({
        ringkasan: 'Uji.', peserta: [{ nama: 'Uji', jabatan: '' }],
        activities: [{ judul: 'Uji', uraian: 'Uji isi tabel.', pic: '', status: '', remarks: '' }],
        keputusan: [{ judul: 'Uji', uraian: 'Uji.' }], followUps: ['Uji.'], appendix: [], perluKonfirmasi: []
      });
      sample.title = 'Uji template'; sample.dateText = '01/01/2026'; sample.dateLong = '1 Januari 2026';
      var out = fill(blob, sample, 'uji.docx', Templates_.planFor(t));
      info.fillMode = out.fillMode;
      info.outputBytes = out.getBytes().length;
      Utilities.unzip(Utilities.newBlob(out.getBytes(), 'application/zip', 'uji.zip'));
      info.outputValid = true;
    } catch (e) {
      info.error = e.message;
      return { ok: false, info: info, message: e.message };
    }
    return { ok: true, info: info, message: 'Template "' + t.name + '" bisa dibaca dan diisi (mode: ' + info.fillMode + ').' };
  }

  return {
    diagnose: diagnose, fill: fill, inspect: inspect, defaultTemplateBlob: defaultTemplateBlob, generateForMeeting: generateForMeeting,
    longDate: longDate, _paraText: paraText,
    h: { esc: esc, para: para, runProps: runProps, cantSplit: cantSplit, paraText: paraText, paraTextAll: paraTextAll, actionSegs: actionSegs, actionText: actionText, TO_CONFIRM: TO_CONFIRM, NONE: NONE }
  };
})();
