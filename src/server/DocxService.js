/**
 * Pembuatan dokumen MoM (DOCX) dari template.
 *
 * Template DOCX diisi langsung di level XML (Utilities.unzip/zip), tanpa konversi ke
 * Google Docs, sehingga logo, font, ukuran teks, header, footer, dan tata letak template
 * tidak berubah. Hanya teks placeholder yang diganti.
 *
 * Placeholder yang dikenali (tulis persis, termasuk kurung kurawal):
 *   {{JUDUL_DOKUMEN}} {{JUDUL_MEETING}} {{TANGGAL}} {{WAKTU_UNGGAH}} {{PENGUNGGAH}} {{MEETING_ID}}
 *   {{PESERTA}} {{RINGKASAN}} {{POIN_PENTING}} {{KEPUTUSAN}} {{PERLU_KONFIRMASI}} {{ACTION_ITEMS}}
 *   Baris tabel action item: {{AI_NO}} {{AI_TUGAS}} {{AI_PIC}} {{AI_DEADLINE}}
 * Placeholder daftar (PESERTA, RINGKASAN, POIN_PENTING, KEPUTUSAN, PERLU_KONFIRMASI,
 * ACTION_ITEMS) sebaiknya diletakkan sendirian di satu paragraf: paragraf itu digandakan
 * per butir dengan format yang sama. Template tanpa placeholder tetap dipakai: isi MoM
 * ditambahkan di akhir dokumen.
 */
var Docx_ = (function () {
  var DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  var TO_CONFIRM = 'Perlu dikonfirmasi';
  var LIST_KEYS = ['PESERTA', 'RINGKASAN', 'POIN_PENTING', 'KEPUTUSAN', 'PERLU_KONFIRMASI', 'ACTION_ITEMS'];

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

  function listItems(key, v) {
    if (key === 'RINGKASAN') return v.ringkasan ? v.ringkasan.split(/\n\s*\n/).map(function (s) { return s.trim(); }).filter(Boolean) : [];
    if (key === 'ACTION_ITEMS') {
      return v.actionItems.map(function (a, i) {
        return (i + 1) + '. ' + (a.tugas || TO_CONFIRM) + ' (PIC: ' + (a.pic || TO_CONFIRM) + ', Deadline: ' + (a.deadline || TO_CONFIRM) + ')';
      });
    }
    return { PESERTA: v.peserta, POIN_PENTING: v.poinPenting, KEPUTUSAN: v.keputusan, PERLU_KONFIRMASI: v.perluKonfirmasi }[key] || [];
  }

  function emptyText(key) {
    return { PESERTA: 'Tidak disebutkan di rekaman.', KEPUTUSAN: 'Tidak ada keputusan yang tercatat.', ACTION_ITEMS: 'Tidak ada action item yang tercatat.', PERLU_KONFIRMASI: 'Tidak ada.' }[key] || '-';
  }

  function scalarValues(v) {
    return {
      JUDUL_DOKUMEN: v.documentTitle || 'Minutes of Meeting',
      JUDUL_MEETING: v.title,
      TANGGAL: v.dateText,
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

  /** Ganti baris tabel berisi {{AI_*}} menjadi satu baris per action item. */
  function fillActionRows(xml, v) {
    return xml.replace(ROW_RE, function (row) {
      if (!/\{\{\s*AI_(NO|TUGAS|PIC|DEADLINE)\s*\}\}/.test(normalizeParagraphs(row))) return row;
      var template = normalizeParagraphs(row);
      var items = v.actionItems.length ? v.actionItems : [{ tugas: emptyText('ACTION_ITEMS'), pic: '-', deadline: '-' }];
      return items.map(function (a, i) {
        return template.replace(PARA_RE, function (p) {
          var t = paraText(p);
          if (t.indexOf('{{') === -1) return p;
          var filled = t.replace(/\{\{\s*AI_NO\s*\}\}/g, v.actionItems.length ? String(i + 1) : '')
            .replace(/\{\{\s*AI_TUGAS\s*\}\}/g, a.tugas || TO_CONFIRM)
            .replace(/\{\{\s*AI_PIC\s*\}\}/g, a.pic || TO_CONFIRM)
            .replace(/\{\{\s*AI_DEADLINE\s*\}\}/g, a.deadline || TO_CONFIRM);
          return buildPara(p, filled);
        });
      }).join('');
    });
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

  /** Template tanpa placeholder: tambahkan isi MoM di akhir isi dokumen, sebelum pengaturan halaman. */
  function appendBlock(xml, v) {
    var b = function (text) { return '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">' + esc(text) + '</w:t></w:r></w:p>'; };
    var p = function (text) { return '<w:p><w:r><w:t xml:space="preserve">' + esc(text) + '</w:t></w:r></w:p>'; };
    var section = function (title, key) {
      var items = listItems(key, v);
      return b(title) + (items.length ? items : [emptyText(key)]).map(p).join('');
    };
    var block = b(v.title) + p('Tanggal: ' + v.dateText) + p('Diunggah oleh: ' + v.uploader) +
      section('Peserta', 'PESERTA') + section('Ringkasan', 'RINGKASAN') + section('Poin penting', 'POIN_PENTING') +
      section('Keputusan', 'KEPUTUSAN') + section('Action items', 'ACTION_ITEMS') + section('Perlu dikonfirmasi', 'PERLU_KONFIRMASI');
    var idx = xml.lastIndexOf('<w:sectPr');
    if (idx === -1) idx = xml.lastIndexOf('</w:body>');
    return xml.slice(0, idx) + block + xml.slice(idx);
  }

  function isTextPart(name) {
    return /^word\/(document|header\d*|footer\d*)\.xml$/.test(name);
  }

  /** Isi template. templateBlob: DOCX. Mengembalikan Blob DOCX baru. */
  function fill(templateBlob, v, fileName) {
    var parts;
    try { parts = Utilities.unzip(templateBlob); } catch (e) {
      throw new AppError_('template_invalid', 'File template DOCX rusak atau bukan DOCX.');
    }
    var hasDocument = false;
    var hasPlaceholder = false;
    var texts = {};
    parts.forEach(function (part) {
      if (!isTextPart(part.getName())) return;
      var xml = part.getDataAsString('UTF-8');
      texts[part.getName()] = xml;
      if (part.getName() === 'word/document.xml') hasDocument = true;
      if (paraTextAll(xml).indexOf('{{') !== -1) hasPlaceholder = true;
    });
    if (!hasDocument) throw new AppError_('template_invalid', 'File template DOCX tidak memiliki isi dokumen.');

    var out = parts.map(function (part) {
      var name = part.getName();
      if (!texts[name]) return part;
      var xml = texts[name];
      if (hasPlaceholder) {
        xml = fillActionRows(xml, v);
        xml = normalizeParagraphs(xml);
        xml = fillParagraphs(xml, v);
      } else if (name === 'word/document.xml') {
        xml = appendBlock(xml, v);
      }
      return Utilities.newBlob(xml, 'application/xml', name);
    });
    var zipped = Utilities.zip(out, fileName);
    return Utilities.newBlob(zipped.getBytes(), DOCX_MIME, fileName);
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
    var body = [
      para('{{JUDUL_DOKUMEN}}', 'Title'),
      para('{{JUDUL_MEETING}}', 'Heading1'),
      para('Tanggal: {{TANGGAL}}'),
      para('Diunggah oleh: {{PENGUNGGAH}}'),
      para('Meeting ID: {{MEETING_ID}}'),
      para('Peserta', 'Heading2'), para('{{PESERTA}}'),
      para('Ringkasan', 'Heading2'), para('{{RINGKASAN}}'),
      para('Poin penting', 'Heading2'), para('{{POIN_PENTING}}'),
      para('Keputusan', 'Heading2'), para('{{KEPUTUSAN}}'),
      para('Action items', 'Heading2'),
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/>' + border + '</w:tblPr>' +
        row(['No', 'Tugas', 'PIC', 'Deadline'], true) + row(['{{AI_NO}}', '{{AI_TUGAS}}', '{{AI_PIC}}', '{{AI_DEADLINE}}'], false) + '</w:tbl>',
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

  function activeTemplate() {
    return Db_.findWhere('Templates', function (t) { return Util_.toBool(t.isActive) && t.docxFileId; })[0] || null;
  }

  function formatDate(iso) {
    if (!iso) return '';
    var d = iso.length === 10 ? new Date(iso + 'T00:00:00+07:00') : new Date(iso);
    return Utilities.formatDate(d, 'Asia/Jakarta', iso.length === 10 ? 'dd/MM/yyyy' : 'dd/MM/yyyy HH:mm') + (iso.length === 10 ? '' : ' WIB');
  }

  /** Buat DOCX untuk satu meeting dari hasil tersimpan, simpan ke folder Generated MoM. */
  function generateForMeeting(meeting) {
    var result = Results_.load(meeting);
    if (!result) throw new AppError_('not_ready', 'Hasil meeting belum tersedia.');
    var template = activeTemplate();
    var templateBlob = null;
    if (template) {
      try { templateBlob = DriveApp.getFileById(template.docxFileId).getBlob(); }
      catch (e) { console.warn('Template aktif tidak bisa dibaca, memakai template bawaan: ' + e.message); template = null; }
    }
    if (!templateBlob) templateBlob = defaultTemplateBlob();

    var owner = Db_.findById('Users', meeting.ownerId);
    var values = result.data;
    values.documentTitle = template && template.documentTitle ? template.documentTitle : 'Minutes of Meeting';
    values.title = meeting.title;
    values.meetingId = meeting.id;
    values.dateText = formatDate(meeting.meetingDate);
    values.uploadedText = formatDate(meeting.uploadedAt);
    values.uploader = owner ? (owner.fullName || owner.username) : '';

    var fileName = Util_.safeFileName('MoM - ' + meeting.title + ' - ' + meeting.meetingDate + '.docx');
    var blob = fill(templateBlob, values, fileName);
    var file = Drive_.folder('GENERATED_MOM').createFile(blob);
    var previous = meeting.momFileId;
    Db_.withLock(function () {
      Db_.update('Meetings', meeting.id, { momFileId: file.getId(), templateId: template ? template.id : '', updatedAt: Util_.nowIso() });
    });
    if (previous && previous !== file.getId()) Drive_.trash(previous);
    return { fileId: file.getId(), templateId: template ? template.id : '' };
  }

  return { fill: fill, defaultTemplateBlob: defaultTemplateBlob, generateForMeeting: generateForMeeting, _paraText: paraText };
})();
