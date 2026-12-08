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

  // ---------- Pengisian berdasarkan struktur (template contoh MoM, mis. MOM GTI) ----------

  var TBL_RE = /<w:tbl>(?:(?!<w:tbl>)[\s\S])*?<\/w:tbl>/g;
  var CELL_RE = /<w:tc(?:\s[^>]*)?>(?:(?!<w:tc[\s>])[\s\S])*?<\/w:tc>/g;
  var RUN_RE = /<w:r(?:\s[^>]*)?>(?:(?!<w:r[\s>])[\s\S])*?<\/w:r>/g;

  function norm(t) { return String(t).toLowerCase().replace(/[^a-z0-9]+/g, ''); }
  function cells(row) { return row.match(CELL_RE) || []; }
  function paras(xml) { return xml.match(PARA_RE) || []; }
  function cellText(c) { return paraTextAll(c); }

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

  /** Ganti isi sel (paragraf) dengan paragraf baru, tcPr dipertahankan. */
  function setCell(cell, parasXml) {
    var open = cell.match(/^<w:tc(?:\s[^>]*)?>/)[0];
    var tcPr = (cell.match(/<w:tcPr>[\s\S]*?<\/w:tcPr>/) || [''])[0];
    return open + tcPr + parasXml + '</w:tc>';
  }

  function replaceCells(row, newCells) {
    var i = 0;
    return row.replace(CELL_RE, function () { return newCells[i++]; });
  }

  function labelled(judul, uraian) {
    return judul ? [{ text: judul + ': ', bold: true }, { text: uraian || '' }] : [{ text: uraian || '' }];
  }

  /** Tabel "No | Activity / Development | PIC | DOC | Remarks": baris contoh diganti data. */
  function fillActivityTable(tbl, v, report) {
    var rows = tbl.match(ROW_RE) || [];
    var h = -1;
    for (var i = 0; i < rows.length; i++) {
      var t = cells(rows[i]).map(function (c) { return norm(cellText(c)); });
      if (t.length >= 3 && t.some(function (x) { return x.indexOf('activity') === 0 || x.indexOf('development') !== -1; }) && t.indexOf('pic') !== -1) { h = i; break; }
    }
    if (h === -1 || h === rows.length - 1) return tbl;
    var header = cells(rows[h]).map(function (c) { return norm(cellText(c)); });
    var col = function (pred) { for (var k = 0; k < header.length; k++) if (pred(header[k])) return k; return -1; };
    var C = {
      no: col(function (x) { return x === 'no' || x === 'nomor'; }),
      act: col(function (x) { return x.indexOf('activity') === 0 || x.indexOf('development') !== -1 || x.indexOf('pembahasan') !== -1; }),
      pic: col(function (x) { return x === 'pic'; }),
      doc: col(function (x) { return x === 'doc' || x === 'status'; }),
      rem: col(function (x) { return x.indexOf('remark') === 0 || x.indexOf('keterangan') === 0 || x.indexOf('catatan') === 0; })
    };
    var proto = rows[h + 1];
    var protoCells = cells(proto);
    if (protoCells.length !== header.length) return tbl;
    var list = v.activities.length ? v.activities : [null];
    var built = list.map(function (a, n) {
      var out = protoCells.map(function (c, k) {
        var sample = paras(c)[0] || '<w:p></w:p>';
        var segs;
        if (!a) segs = k === C.act ? [{ text: emptyText('ACTIVITIES') }] : [{ text: '' }];
        else if (k === C.no) segs = [{ text: String(n + 1) }];
        else if (k === C.act) segs = labelled(a.judul, a.uraian);
        else if (k === C.pic) segs = [{ text: a.pic || NONE }];
        else if (k === C.doc) segs = [{ text: a.status || TO_CONFIRM, bold: /<w:b\/>/.test(c) }];
        else if (k === C.rem) segs = [{ text: a.remarks || '-' }];
        else segs = [{ text: '' }];
        return setCell(c, para(sample, segs));
      });
      return cantSplit(replaceCells(proto, out));
    }).join('');
    // Baris contoh (semua baris setelah header di tabel ini) diganti baris data.
    var before = rows.slice(0, h + 1).join('');
    var start = tbl.indexOf(rows[h]) + rows[h].length;
    var end = tbl.lastIndexOf(rows[rows.length - 1]) + rows[rows.length - 1].length;
    report.activities = list.length;
    return tbl.slice(0, start) + built + tbl.slice(end);
  }

  /** Sel peserta "Nama [Jabatan]": diisi berurutan; baris ditambah bila peserta lebih banyak. */
  function fillParticipants(tbl, v, report) {
    var rows = tbl.match(ROW_RE) || [];
    var isSlot = function (c) { return /^nama\s*\[?jabatan\]?$/.test(cellText(c).toLowerCase().replace(/\s+/g, ' ').trim()); };
    var idx = [];
    rows.forEach(function (r, i) { if (cells(r).some(isSlot)) idx.push(i); });
    if (!idx.length) return tbl;
    var first = rows[idx[0]];
    var firstCells = cells(first);
    var slotCols = [];
    firstCells.forEach(function (c, k) { if (isSlot(c)) slotCols.push(k); });
    var perRow = slotCols.length;
    var people = v.peserta;
    var nRows = Math.max(1, Math.ceil(people.length / perRow));
    var contRow = idx.length > 1 ? rows[idx[1]] : null;
    var out = [];
    for (var r = 0; r < nRows; r++) {
      var base = r === 0 ? first : (contRow || first);
      var baseCells = cells(base);
      var newCells = baseCells.map(function (c, k) {
        var slot = slotCols.indexOf(k);
        if (slot === -1) {
          if (r > 0 && !contRow && /<w:vMerge w:val="restart"\/>/.test(c)) {
            return setCell(c.replace('<w:vMerge w:val="restart"/>', '<w:vMerge/>'), '<w:p>' + ((paras(c)[0] || '').match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || [''])[0] + '</w:p>');
          }
          return c;
        }
        var src = firstCells[k]; // format dari baris pertama (tanpa coretan/format sisa)
        var ps = paras(src);
        var person = people[r * perRow + slot];
        var name = person ? person.nama : '';
        var title = person ? person.jabatan : '';
        var xml = para(ps[0] || '<w:p></w:p>', [{ text: name }]);
        if (ps.length > 1) xml += para(ps[1], [{ text: title ? '[' + title + ']' : '' }]);
        else if (title) xml = para(ps[0], [{ text: name + '\n[' + title + ']' }]);
        return setCell(c, xml);
      });
      out.push(cantSplit(replaceCells(base, newCells)));
    }
    var startPos = tbl.indexOf(first);
    var last = rows[idx[idx.length - 1]];
    var endPos = tbl.indexOf(last, startPos) + last.length;
    report.participants = people.length;
    return tbl.slice(0, startPos) + out.join('') + tbl.slice(endPos);
  }

  /** Judul "[JUDUL ...]" dan baris "Date : ... / Time : ... / Venue : ...". */
  function fillHeaderFields(xml, v, report) {
    return xml.replace(PARA_RE, function (p) {
      var t = paraText(p).trim();
      if (/^\[\s*judul[^\]]*\]$/i.test(t)) { report.title = true; return para(p, [{ text: v.title, bold: true }]); }
      var m = /^(date|tanggal|time|waktu|jam|venue|tempat|lokasi)\s*:/i.exec(t);
      if (!m) {
        if (/^(tanggal|jam)$/i.test(t)) { // nilai di paragraf terpisah di bawah label "Date :"
          report.date = true;
          return para(p, [{ text: /^tanggal$/i.test(t) ? v.dateLong : (v.waktu || TO_CONFIRM) }]);
        }
        return p;
      }
      var key = m[1].toLowerCase();
      var rest = t.slice(m[0].length).trim();
      var value = /date|tanggal/.test(key) ? v.dateLong : /time|waktu|jam/.test(key) ? (v.waktu || TO_CONFIRM) : (v.tempat || TO_CONFIRM);
      if (/date|tanggal/.test(key) && !rest) return p; // label saja; nilainya di paragraf berikut
      report.info = true;
      var label = t.slice(0, m[0].length).replace(/\s*:$/, '');
      return para(p, [{ text: label, bold: true }, { text: ' : ' + value }]);
    });
  }

  var SECTION_KEYS = {
    keydecisions: 'keputusan', keputusan: 'keputusan', decisions: 'keputusan',
    followups: 'followups', followup: 'followups', tindaklanjut: 'followups',
    appendix: 'appendix', lampiran: 'appendix'
  };

  function ilvl(p) { var m = /<w:ilvl w:val="(\d+)"\/>/.exec(p); return m ? +m[1] : -1; }

  /** Bagian Key Decisions / Follow-ups / Appendix: paragraf contoh diganti seluruh data. */
  function fillSections(xml, v, report) {
    var bodyStart = xml.indexOf('<w:body>') + '<w:body>'.length;
    var sect = xml.lastIndexOf('<w:sectPr');
    if (sect < bodyStart) sect = xml.lastIndexOf('</w:body>');
    var body = xml.slice(bodyStart, sect);
    // Pisah body menjadi blok tingkat atas (paragraf dan tabel).
    var blocks = [];
    var re = /<w:tbl>[\s\S]*?<\/w:tbl>|<w:p(?:\s[^>]*)?>(?:(?!<w:p[\s>])[\s\S])*?<\/w:p>|<w:p(?:\s[^>]*)?\/>/g;
    var m, pos = 0;
    while ((m = re.exec(body))) {
      if (m.index > pos) blocks.push({ xml: body.slice(pos, m.index), raw: true });
      blocks.push({ xml: m[0], para: m[0].indexOf('<w:p') === 0 });
      pos = m.index + m[0].length;
    }
    if (pos < body.length) blocks.push({ xml: body.slice(pos), raw: true });
    var heads = [];
    blocks.forEach(function (b, i) {
      if (!b.para) return;
      var key = SECTION_KEYS[norm(paraText(b.xml))];
      if (key && ilvl(b.xml) === -1) heads.push({ i: i, key: key });
    });
    if (!heads.length) return xml;
    for (var h = heads.length - 1; h >= 0; h--) {
      var from = heads[h].i + 1;
      var to = h + 1 < heads.length ? heads[h + 1].i : blocks.length;
      var content = blocks.slice(from, to);
      // Sampel: paragraf berteks; paragraf kosong/raw di akhir bagian dipertahankan.
      var lastText = -1;
      content.forEach(function (b, k) { if (b.para && paraText(b.xml).trim()) lastText = k; });
      if (lastText === -1) continue;
      var samples = content.slice(0, lastText + 1).filter(function (b) { return b.para && paraText(b.xml).trim(); }).map(function (b) { return b.xml; });
      var top = samples.filter(function (p) { return ilvl(p) <= 0; })[0] || samples[0];
      var sub = samples.filter(function (p) { return ilvl(p) > ilvl(top); })[0] || null;
      var built = buildSection(heads[h].key, v, top, sub);
      report[heads[h].key] = true;
      blocks.splice(from, lastText + 1, { xml: built, para: false });
    }
    return xml.slice(0, bodyStart) + blocks.map(function (b) { return b.xml; }).join('') + xml.slice(sect);
  }

  /** Butir dua tingkat: "Judul:" (tebal) lalu uraian di bawahnya; tanpa sub-tingkat: satu paragraf. */
  function twoLevel(items, top, sub) {
    return items.map(function (x) {
      var lines = String(x.uraian || '').split('\n').map(function (l) { return l.trim(); }).filter(Boolean);
      if (!sub) return para(top, labelled(x.judul, lines.join(' ')));
      if (!x.judul) return para(top, [{ text: lines.join(' ') }]);
      return para(top, [{ text: x.judul + ':', bold: true }]) + lines.map(function (l) { return para(sub, [{ text: l }]); }).join('');
    }).join('');
  }

  function buildSection(key, v, top, sub) {
    if (key === 'keputusan') {
      return v.keputusan.length ? twoLevel(v.keputusan, top, sub) : para(top, [{ text: emptyText('KEPUTUSAN') }]);
    }
    if (key === 'followups') {
      var items = v.actionItems.map(actionSegs).concat(v.followUps.map(function (t) { return [{ text: t }]; }));
      if (!items.length) return para(top, [{ text: emptyText('FOLLOW_UPS') }]);
      return items.map(function (segs) { return para(top, segs); }).join('');
    }
    var appendix = v.appendix.slice();
    if (v.perluKonfirmasi.length) appendix.push({ judul: TO_CONFIRM, uraian: v.perluKonfirmasi.join('\n') });
    return appendix.length ? twoLevel(appendix, top, sub) : para(top, [{ text: emptyText('APPENDIX') }]);
  }

  /** Isi template berdasarkan strukturnya. Mengembalikan null bila struktur tidak dikenali. */
  function fillStructured(xml, v) {
    var report = {};
    // Urutan penting: kolom judul/tanggal/waktu/tempat diisi sebelum data AI masuk ke dokumen,
    // agar teks pembahasan yang kebetulan diawali "Tempat:" tidak ikut dianggap label.
    xml = fillHeaderFields(xml, v, report);
    xml = fillSections(xml, v, report);
    xml = xml.replace(TBL_RE, function (tbl) {
      tbl = fillParticipants(tbl, v, report);
      return fillActivityTable(tbl, v, report);
    });
    var recognized = report.activities !== undefined || report.keputusan || report.followups || report.appendix;
    return recognized ? { xml: xml, report: report } : null;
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

  /**
   * Buka DOCX sebagai ZIP. Utilities.unzip hanya menerima blob bertipe application/zip,
   * sedangkan file dari Drive bertipe DOCX; karena itu tipe salinan blob diganti dulu.
   * Isi file tidak diubah dan file asli di Drive tidak disentuh.
   */
  function readZip(blob) {
    var bytes = blob.getBytes();
    if (!bytes || bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4B) {
      throw new AppError_('template_invalid', 'File template bukan DOCX (isi file tidak berformat ZIP/Office Open XML). Unggah ulang file .docx dari Microsoft Word.');
    }
    try {
      return Utilities.unzip(Utilities.newBlob(bytes, 'application/zip', 'template.zip'));
    } catch (e) {
      console.warn('Unzip template gagal: ' + (e && e.message));
      throw new AppError_('template_invalid', 'File template DOCX tidak bisa dibuka (ZIP rusak atau terenkripsi). Simpan ulang dari Microsoft Word sebagai .docx lalu unggah lagi.');
    }
  }

  /** Isi template. templateBlob: DOCX. Mengembalikan Blob DOCX baru. */
  function fill(templateBlob, v, fileName) {
    var parts = readZip(templateBlob);
    var hasDocument = false;
    var hasPlaceholder = false;
    var texts = {};
    parts.forEach(function (part) {
      if (!isTextPart(part.getName())) return;
      var xml = part.getDataAsString('UTF-8');
      texts[part.getName()] = xml;
      if (part.getName() === 'word/document.xml') hasDocument = true;
      if (/\{\{\s*[A-Z_]+\s*\}\}/.test(paraTextAll(xml))) hasPlaceholder = true;
    });
    if (!hasDocument) throw new AppError_('template_invalid', 'File template DOCX tidak memiliki isi dokumen (word/document.xml).');

    var mode = hasPlaceholder ? 'placeholder' : 'append';
    var out = parts.map(function (part) {
      var name = part.getName();
      if (!texts[name]) return part;
      var xml = texts[name];
      if (hasPlaceholder) {
        xml = fillRepeatRows(xml, v);
        xml = normalizeParagraphs(xml);
        xml = fillParagraphs(xml, v);
      } else if (name === 'word/document.xml') {
        var structured = fillStructured(xml, v);
        if (structured) { xml = structured.xml; mode = 'structured'; }
        else xml = appendBlock(xml, v);
      } else {
        return part;
      }
      return Utilities.newBlob(xml, 'application/xml', name);
    });
    var zipped = Utilities.zip(out, fileName);
    var result = Utilities.newBlob(zipped.getBytes(), DOCX_MIME, fileName);
    result.fillMode = mode;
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

  function activeTemplate() {
    return Db_.findWhere('Templates', function (t) { return Util_.toBool(t.isActive) && t.docxFileId; })[0] || null;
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
    values.dateLong = longDate(meeting.meetingDate);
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

  /**
   * Pemeriksaan template aktif untuk Superadmin (dijalankan dari editor): lokasi file, tipe,
   * ukuran, tanda tangan ZIP, isi paket, cara pengisian yang akan dipakai, dan uji isi data contoh.
   * Tidak menyimpan apa pun; file template tidak diubah.
   */
  function diagnose() {
    var t = activeTemplate();
    if (!t) return { ok: true, message: 'Tidak ada template aktif. Dokumen memakai template bawaan.' };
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
      var parts = readZip(blob);
      info.parts = parts.map(function (x) { return x.getName(); });
      var sample = Results_.normalize({
        ringkasan: 'Uji.', peserta: [{ nama: 'Uji', jabatan: '' }],
        activities: [{ judul: 'Uji', uraian: 'Uji isi tabel.', pic: '', status: '', remarks: '' }],
        keputusan: [{ judul: 'Uji', uraian: 'Uji.' }], followUps: ['Uji.'], appendix: [], perluKonfirmasi: []
      });
      sample.title = 'Uji template'; sample.dateText = '01/01/2026'; sample.dateLong = '1 Januari 2026';
      var out = fill(blob, sample, 'uji.docx');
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

  return { diagnose: diagnose, fill: fill, defaultTemplateBlob: defaultTemplateBlob, generateForMeeting: generateForMeeting, _paraText: paraText };
})();
