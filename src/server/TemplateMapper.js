/**
 * Pemetaan isi MoM ke struktur template DOCX apa pun.
 *
 * Alur:
 * 1. parse()      : isi word/document.xml dipecah menjadi blok tingkat atas (paragraf, tabel,
 *                   content control) dengan penghitung kedalaman, sehingga tabel bersarang aman.
 *                   Setiap blok, baris, sel, dan paragraf punya ID tetap, mis. "B0.r5.c1.p0".
 * 2. Rencana      : daftar "isi ini masuk ke bagian itu", dibuat oleh
 *                   - aiPlan(): Gemini membaca outline dokumen (judul bagian, tabel, kolom, label)
 *                     dan memetakan secara semantik; atau
 *                   - heuristicPlan(): pola yang dikenali tanpa AI (cadangan bila AI tidak tersedia).
 *                   Rencana divalidasi (ID harus ada, tipe blok harus cocok) dan disimpan per template,
 *                   jadi AI hanya dipanggil saat template diunggah/diganti/dianalisis ulang.
 * 3. apply()      : rencana dijalankan secara deterministik. Paragraf/baris contoh dipakai sebagai
 *                   cetakan format lalu digandakan sebanyak data. Hanya isi teks yang berubah;
 *                   bagian lain (logo, header, footer, style, numbering, margin) tidak disentuh.
 *
 * Bagian yang tidak bisa dipetakan dengan yakin dibiarkan apa adanya. Isi penting yang tidak
 * punya tempat di template (ringkasan, pembahasan, keputusan, action item, tindak lanjut)
 * ditambahkan di akhir dokumen agar tidak hilang.
 */
var Mapper_ = (function () {
  function H() { return Docx_.h; }

  var VALUE_FIELDS = ['title', 'documentTitle', 'date', 'time', 'venue', 'participantsInline', 'uploader', 'meetingId'];
  var SECTION_FIELDS = ['summary', 'keyPoints', 'notes', 'activities', 'decisions', 'actionItems', 'followUps', 'pendingIssues', 'appendix', 'participants'];
  var TABLE_SOURCES = ['activities', 'actionItems', 'decisions', 'followUps', 'pendingIssues', 'appendix', 'participants'];
  var COLUMN_FIELDS = ['no', 'title', 'description', 'titleDescription', 'pic', 'deadline', 'status', 'remarks', 'expectedResult', 'dependency', 'name', 'role', 'text', 'ignore'];

  var LABEL = {
    title: 'Judul meeting', documentTitle: 'Judul dokumen', date: 'Tanggal', time: 'Waktu', venue: 'Tempat',
    participantsInline: 'Daftar peserta', uploader: 'Pengunggah', meetingId: 'Meeting ID',
    summary: 'Ringkasan', keyPoints: 'Poin pembahasan', notes: 'Catatan rinci', activities: 'Activity / Development',
    decisions: 'Key Decisions', actionItems: 'Action items', followUps: 'Follow-ups', pendingIssues: 'Perlu dikonfirmasi',
    appendix: 'Appendix', participants: 'Peserta',
    no: 'No', titleDescription: 'Judul + uraian', description: 'Uraian', pic: 'PIC', deadline: 'Deadline', status: 'Status',
    remarks: 'Remarks', expectedResult: 'Hasil', dependency: 'Ketergantungan', name: 'Nama', role: 'Jabatan', text: 'Teks', ignore: '(kosong)'
  };

  // ---------- Parsing berbasis kedalaman ----------

  var TOKEN_RE = /<(\/?)w:(tbl|tr|tc|p|sdt)(?=[\s>\/])[^>]*?(\/?)>/g;

  /** Elemen anak tingkat atas (nama dalam `names`) di dalam potongan XML. */
  function children(xml, names) {
    var out = [];
    var depth = 0, start = -1, startName = null, m;
    var re = new RegExp(TOKEN_RE.source, 'g');
    while ((m = re.exec(xml))) {
      var closing = m[1] === '/', name = m[2], self = m[3] === '/';
      if (self) {
        if (depth === 0 && names.indexOf(name) !== -1) out.push({ name: name, start: m.index, end: m.index + m[0].length });
        continue;
      }
      if (!closing) {
        if (depth === 0) { start = m.index; startName = name; }
        depth++;
      } else {
        depth--;
        if (depth === 0 && names.indexOf(startName) !== -1) out.push({ name: startName, start: start, end: m.index + m[0].length });
        if (depth < 0) depth = 0;
      }
    }
    return out;
  }

  /** Pecah XML wadah menjadi {pre, items:[{name, xml}], post}. */
  function split(xml, names) {
    var openEnd = xml.indexOf('>') + 1;
    var closeStart = xml.lastIndexOf('</');
    var inner = xml.slice(openEnd, closeStart);
    var kids = children(inner, names);
    var pre = kids.length ? inner.slice(0, kids[0].start) : inner;
    var items = [], gaps = [];
    kids.forEach(function (k, i) {
      items.push({ name: k.name, xml: inner.slice(k.start, k.end) });
      gaps.push(i + 1 < kids.length ? inner.slice(k.end, kids[i + 1].start) : '');
    });
    var post = kids.length ? inner.slice(kids[kids.length - 1].end) : '';
    return { open: xml.slice(0, openEnd), pre: pre, items: items, gaps: gaps, post: post, close: xml.slice(closeStart) };
  }

  function join(s) {
    return s.open + s.pre + s.items.map(function (it, i) { return it.xml + (s.gaps[i] || ''); }).join('') + s.post + s.close;
  }

  function parse(xml) {
    var bodyOpen = xml.indexOf('<w:body>');
    if (bodyOpen === -1) throw new AppError_('template_invalid', 'Isi dokumen (w:body) tidak ditemukan di template.');
    var bodyStart = bodyOpen + '<w:body>'.length;
    var bodyEnd = xml.lastIndexOf('</w:body>');
    var body = xml.slice(bodyStart, bodyEnd);
    var kids = children(body, ['p', 'tbl', 'sdt']);
    // sectPr terakhir milik body (bukan elemen blok) ikut di "tail".
    var blocks = [];
    var pos = 0, n = 0;
    kids.forEach(function (k) {
      if (k.start > pos) blocks.push({ kind: 'raw', xml: body.slice(pos, k.start) });
      blocks.push({ kind: k.name, xml: body.slice(k.start, k.end), id: 'B' + (n++) });
      pos = k.end;
    });
    var tail = body.slice(pos);
    return { head: xml.slice(0, bodyStart), blocks: blocks, tail: tail, foot: xml.slice(bodyEnd) };
  }

  function serialize(model) {
    return model.head + model.blocks.map(function (b) { return b.xml; }).join('') + model.tail + model.foot;
  }

  function blockById(model, id) {
    for (var i = 0; i < model.blocks.length; i++) if (model.blocks[i].id === id) return i;
    return -1;
  }

  /** Tabel terurai: rows[r].cells[c].paras[p]. Disimpan di blok agar perubahan bertumpuk. */
  function tableOf(block) {
    if (block.table) return block.table;
    var t = split(block.xml, ['tr']);
    t.items.forEach(function (row) {
      row.row = split(row.xml, ['tc']);
      row.row.items.forEach(function (cell) { cell.cell = split(cell.xml, ['p', 'tbl']); });
    });
    block.table = t;
    return t;
  }

  function rowCells(row) { return row.row.items; }
  function cellParas(cell) { return cell.cell.items.filter(function (x) { return x.name === 'p'; }); }

  function rebuildTable(block) {
    var t = block.table;
    if (!t) return;
    t.items.forEach(function (row) {
      if (row.row) {
        row.row.items.forEach(function (cell) { if (cell.cell) cell.xml = join(cell.cell); });
        row.xml = join(row.row);
      }
    });
    block.xml = join(t);
  }

  // ---------- Teks dan format ----------

  function text(xml) { return H().paraTextAll(xml); }
  function ilvl(p) { var m = /<w:ilvl w:val="(\d+)"\/>/.exec(p); return m ? +m[1] : -1; }
  function isList(p) { return /<w:numPr>/.test(p) || /<w:pStyle w:val="List[^"]*"\/>/.test(p); }
  function norm(t) { return String(t).toLowerCase().replace(/[^a-z0-9]+/g, ''); }
  function firstRunBold(p) {
    var runs = (p.match(/<w:r(?:\s[^>]*)?>(?:(?!<w:r[\s>])[\s\S])*?<\/w:r>/g) || []).filter(function (r) { return /<w:t[\s>]/.test(r); });
    return runs.length ? /<w:b\/>|<w:b w:val="(1|true|on)"\/>/.test(runs[0]) : false;
  }
  function styleOf(p) { var m = /<w:pStyle w:val="([^"]+)"\/>/.exec(p); return m ? m[1] : ''; }
  function looksHeading(p) {
    var t = text(p).trim();
    if (!t || t.length > 80 || isList(p)) return false;
    return /<w:outlineLvl /.test(p) || /^(Heading|Judul|Title)/i.test(styleOf(p)) || firstRunBold(p);
  }

  // ---------- Outline untuk AI ----------

  function cellSummary(cell) {
    var ps = cellParas(cell).map(function (p) { return text(p.xml).trim(); });
    var img = /<w:drawing|<w:pict/.test(cell.xml) ? '[gambar] ' : '';
    var span = /<w:gridSpan w:val="(\d+)"/.exec(cell.xml);
    var vm = /<w:vMerge\/>/.test(cell.xml) ? ' (gabung-atas)' : '';
    var parts = ps.length > 1 ? ps.map(function (t, i) { return 'p' + i + '="' + t.slice(0, 60) + '"'; }).join(' ') : '"' + (ps[0] || '').slice(0, 90) + '"';
    return img + parts + (span ? ' (lebar ' + span[1] + ')' : '') + vm;
  }

  function rowPattern(row) {
    return rowCells(row).map(function (c) { return text(c.xml).replace(/\d+/g, '#').trim(); }).join('|');
  }

  function outline(model) {
    var lines = [];
    model.blocks.forEach(function (b) {
      if (!b.id) return;
      if (b.kind === 'p') {
        var t = text(b.xml).trim();
        var tags = [];
        if (styleOf(b.xml)) tags.push('style=' + styleOf(b.xml));
        if (isList(b.xml)) tags.push('daftar lvl' + Math.max(0, ilvl(b.xml)));
        if (firstRunBold(b.xml)) tags.push('tebal');
        if (/<w:outlineLvl /.test(b.xml)) tags.push('judul-bagian');
        if (/<w:drawing|<w:pict/.test(b.xml)) tags.push('gambar');
        lines.push(b.id + ' PARAGRAF' + (tags.length ? ' [' + tags.join(', ') + ']' : '') + ' "' + t.slice(0, 160) + '"' + (t ? '' : ' (kosong)'));
      } else if (b.kind === 'tbl') {
        var t2 = tableOf(b);
        lines.push(b.id + ' TABEL ' + t2.items.length + ' baris');
        var prev = null, repeat = 0, repeatFrom = -1;
        var flush = function (r) {
          if (repeat > 0) lines.push('    r' + repeatFrom + '-r' + (r - 1) + ': ' + repeat + ' baris lagi dengan pola sama seperti baris sebelumnya');
          repeat = 0;
        };
        t2.items.forEach(function (row, r) {
          var pat = rowPattern(row);
          if (pat === prev && pat.replace(/[|#\s]/g, '')) {
            if (!repeat) repeatFrom = r;
            repeat++;
            return;
          }
          flush(r);
          prev = pat;
          lines.push('    r' + r + ': ' + rowCells(row).map(function (c, ci) { return 'c' + ci + ' ' + cellSummary(c); }).join(' | '));
        });
        flush(t2.items.length);
      } else if (b.kind === 'sdt') {
        lines.push(b.id + ' CONTENT-CONTROL "' + text(b.xml).trim().slice(0, 120) + '"');
      }
    });
    var out = lines.join('\n');
    return out.length > 24000 ? out.slice(0, 24000) + '\n...(terpotong)' : out;
  }

  // ---------- Rencana dari pola (tanpa AI) ----------

  var HEADING_FIELDS = [
    [/^(executivesummary|ringkasan|ringkasaneksekutif|summary|ikhtisar|resume)/, 'summary'],
    [/^(keydiscussion|discussionpoints|keypoints|poinpembahasan|pokokbahasan|pembahasan|agenda|topik)/, 'keyPoints'],
    [/^(detailedmeetingnotes|meetingnotes|notes|catatan|notulen)/, 'notes'],
    [/^(activity|development|kegiatan)/, 'activities'],
    [/^(keydecisions|decisions|keputusan|kesimpulan)/, 'decisions'],
    [/^(actionitems|actionitem|actionplan|tindakan|tugas|rencanatindak)/, 'actionItems'],
    [/^(followups|followup|tindaklanjut)/, 'followUps'],
    [/^(pendingissues|pending|openissues|perlukonfirmasi|isuterbuka)/, 'pendingIssues'],
    [/^(appendix|lampiran|attachment)/, 'appendix'],
    [/^(peserta|participants|participant|attendees|hadir|daftarhadir)/, 'participants']
  ];

  function headingField(t) {
    var n = norm(t);
    if (!n || n.length > 40) return null;
    for (var i = 0; i < HEADING_FIELDS.length; i++) if (HEADING_FIELDS[i][0].test(n)) return HEADING_FIELDS[i][1];
    return null;
  }

  var COLUMN_PATTERNS = [
    [/^(no|nomor|num|#)$/, 'no'],
    [/^(activity|development|activitydevelopment|pembahasan|topik|uraian|kegiatan|agenda|discussion|item)/, 'titleDescription'],
    [/^(actionitem|action|tugas|task|tindakan|pekerjaan)/, 'text'],
    [/^(keputusan|decision)/, 'titleDescription'],
    [/^(pic|personincharge|penanggungjawab|pj|owner|responsible)/, 'pic'],
    [/^(doc|status|progress|progres)/, 'status'],
    [/^(deadline|duedate|target|tenggat|batas|tanggaltarget|due)/, 'deadline'],
    [/^(remark|remarks|keterangan|catatan|notes|note)/, 'remarks'],
    [/^(hasil|output|expected)/, 'expectedResult'],
    [/^(nama|name)$/, 'name'],
    [/^(jabatan|position|role|title|divisi)$/, 'role']
  ];

  function columnField(t) {
    var n = norm(t);
    for (var i = 0; i < COLUMN_PATTERNS.length; i++) if (COLUMN_PATTERNS[i][0].test(n)) return COLUMN_PATTERNS[i][1];
    return null;
  }

  function sourceFromHeader(fields, headerTexts) {
    var joined = headerTexts.map(norm).join(' ');
    if (/actionitem|tugas|task|tindakan/.test(joined)) return 'actionItems';
    if (/keputusan|decision/.test(joined) && !/activity|pembahasan/.test(joined)) return 'decisions';
    if (fields.indexOf('name') !== -1 && fields.indexOf('pic') === -1) return 'participants';
    if (/activity|development|pembahasan|topik|uraian|kegiatan|agenda|discussion/.test(joined)) return 'activities';
    return null;
  }

  var SLOT_RE = /^nama\s*\[?jabatan\]?$/;

  function heuristicPlan(model) {
    var plan = { values: [], sections: [], tables: [], participantGrids: [], notes: 'Dipetakan otomatis dari pola struktur.' };
    model.blocks.forEach(function (b, bi) {
      if (b.kind === 'tbl') {
        var t = tableOf(b);
        var rows = t.items;
        // Grid peserta "Nama [Jabatan]".
        var gridRows = [], gridCols = null;
        rows.forEach(function (row, r) {
          var cols = [];
          rowCells(row).forEach(function (c, ci) { if (SLOT_RE.test(text(c.xml).toLowerCase().replace(/\s+/g, ' ').trim())) cols.push(ci); });
          if (cols.length) { gridRows.push(r); if (!gridCols) gridCols = cols; }
        });
        if (gridRows.length) plan.participantGrids.push({ table: b.id, rows: gridRows, cols: gridCols });
        // Tabel data: baris header dengan kolom yang dikenali.
        for (var r = 0; r < rows.length - 1; r++) {
          var heads = rowCells(rows[r]).map(function (c) { return text(c.xml).trim(); });
          var fields = heads.map(columnField);
          var known = fields.filter(Boolean).length;
          if (known < 2) continue;
          var source = sourceFromHeader(fields, heads);
          if (!source) continue;
          if (rowCells(rows[r + 1]).length !== heads.length) continue;
          plan.tables.push({
            table: b.id, source: source, headerRow: r, firstDataRow: r + 1, lastDataRow: rows.length - 1,
            columns: fields.map(function (f, ci) {
              if (source === 'actionItems' && f === 'titleDescription') f = 'text';
              return { col: ci, field: f || 'ignore' };
            })
          });
          break;
        }
        // Isian label di sel tabel.
        rows.forEach(function (row, r) {
          if (plan.tables.some(function (x) { return x.table === b.id && r >= x.firstDataRow; })) return;
          rowCells(row).forEach(function (c, ci) {
            cellParas(c).forEach(function (p, pi) { labelValue(plan, b.id + '.r' + r + '.c' + ci + '.p' + pi, p.xml); });
          });
        });
      } else if (b.kind === 'p') {
        labelValue(plan, b.id, b.xml);
        var field = !isList(b.xml) ? headingField(text(b.xml)) : null;
        if (field && looksHeading(b.xml)) plan.sections.push({ heading: b.id, field: field });
      }
    });
    // Rentang paragraf contoh tiap bagian: sampai judul berikutnya, tabel, atau akhir dokumen.
    plan.sections.forEach(function (s) {
      var i = blockById(model, s.heading);
      var last = null, first = null;
      for (var k = i + 1; k < model.blocks.length; k++) {
        var b = model.blocks[k];
        if (!b.id) continue;
        if (b.kind !== 'p') break;
        if (plan.sections.some(function (x) { return x.heading === b.id; }) || (looksHeading(b.xml) && !isList(b.xml))) break;
        if (text(b.xml).trim()) { if (!first) first = b.id; last = b.id; }
      }
      if (first) { s.sampleFrom = first; s.sampleTo = last; }
    });
    return plan;
  }

  /** "Date : x", "Time : x", "Venue : x", "[JUDUL ...]", atau nilai terpisah "tanggal"/"jam". */
  function labelValue(plan, id, p) {
    var t = text(p).trim();
    if (!t) return;
    if (/^\[\s*judul[^\]]*\]$/i.test(t)) { plan.values.push({ target: id, field: 'title', keepLabel: false }); return; }
    var m = /^(date|tanggal|hari\/tanggal|time|waktu|jam|venue|tempat|lokasi|location)\s*:/i.exec(t);
    if (m) {
      var key = m[1].toLowerCase();
      var field = /date|tanggal/.test(key) ? 'date' : /time|waktu|jam/.test(key) ? 'time' : 'venue';
      if (t.slice(m[0].length).trim()) plan.values.push({ target: id, field: field, keepLabel: true });
      return;
    }
    if (/^(tanggal|jam|waktu|tempat)$/i.test(t)) {
      plan.values.push({ target: id, field: /tanggal/i.test(t) ? 'date' : /tempat/i.test(t) ? 'venue' : 'time', keepLabel: false });
    }
  }

  // ---------- Rencana dari AI ----------

  var STR = { type: 'STRING' };
  function en(list) { return { type: 'STRING', enum: list }; }
  var PLAN_SCHEMA = {
    type: 'OBJECT',
    properties: {
      values: { type: 'ARRAY', items: { type: 'OBJECT', properties: { target: STR, field: en(VALUE_FIELDS), keepLabel: { type: 'BOOLEAN' } }, required: ['target', 'field', 'keepLabel'] } },
      sections: { type: 'ARRAY', items: { type: 'OBJECT', properties: { heading: STR, field: en(SECTION_FIELDS), sampleFrom: STR, sampleTo: STR }, required: ['heading', 'field', 'sampleFrom', 'sampleTo'] } },
      tables: {
        type: 'ARRAY', items: {
          type: 'OBJECT',
          properties: {
            table: STR, source: en(TABLE_SOURCES), headerRow: { type: 'INTEGER' }, firstDataRow: { type: 'INTEGER' }, lastDataRow: { type: 'INTEGER' },
            columns: { type: 'ARRAY', items: { type: 'OBJECT', properties: { col: { type: 'INTEGER' }, field: en(COLUMN_FIELDS) }, required: ['col', 'field'] } }
          },
          required: ['table', 'source', 'headerRow', 'firstDataRow', 'lastDataRow', 'columns']
        }
      },
      participantGrids: { type: 'ARRAY', items: { type: 'OBJECT', properties: { table: STR, rows: { type: 'ARRAY', items: { type: 'INTEGER' } }, cols: { type: 'ARRAY', items: { type: 'INTEGER' } } }, required: ['table', 'rows', 'cols'] } },
      notes: STR
    },
    required: ['values', 'sections', 'tables', 'participantGrids', 'notes']
  };

  function aiPrompt(outlineText) {
    return [
      'Kamu menganalisis struktur template dokumen Minutes of Meeting (MoM) berformat DOCX. Template ini akan diisi otomatis dengan hasil rapat.',
      'Di bawah ini outline dokumen: setiap blok tingkat atas punya ID (B0, B1, ...). Tabel ditulis per baris (r0, r1, ...) dan sel (c0, c1, ...). Sel dengan beberapa paragraf ditulis p0, p1, ...',
      'ID paragraf di dalam sel ditulis lengkap, mis. "B0.r1.c0.p1". Teks di template biasanya CONTOH (mis. "Poin: isi.", "Nama PIC", "tanggal") yang akan diganti.',
      '',
      'Petakan bagian template ke isi berikut, HANYA bila kamu yakin. Bagian yang tidak jelas jangan dipetakan.',
      'values (isian satu nilai): title=judul rapat, documentTitle=judul dokumen, date=tanggal rapat, time=jam rapat, venue=tempat/media rapat, participantsInline=daftar nama peserta dalam satu baris, uploader=pembuat notulen, meetingId=nomor/ID rapat.',
      '  target = ID paragraf yang teksnya akan diganti. keepLabel=true bila paragraf berisi label lalu nilai contoh di paragraf yang sama (mis. "Venue : Online"): label dipertahankan, nilai setelah titik dua diganti. keepLabel=false bila seluruh teks paragraf diganti (mis. paragraf "tanggal" di bawah label "Date :", atau "[JUDUL MEETING]").',
      '  Jangan memetakan label yang bukan contoh nilai (mis. teks judul tabel "Activity / Development").',
      'sections (bagian berjudul berisi daftar atau paragraf): summary=ringkasan eksekutif, keyPoints=poin-poin pembahasan, notes=catatan rapat rinci, activities=daftar pembahasan/pekerjaan, decisions=keputusan, actionItems=tugas tindak lanjut ber-PIC, followUps=tindak lanjut/agenda berikutnya, pendingIssues=hal yang belum jelas/perlu konfirmasi, appendix=lampiran/data pendukung, participants=daftar peserta.',
      '  heading = ID paragraf judul bagian. sampleFrom..sampleTo = rentang blok paragraf CONTOH tepat di bawah judul itu (akan diganti isi). Isi string kosong "" bila tidak ada paragraf contoh. Rentang tidak boleh melewati judul bagian lain atau tabel.',
      'tables (tabel yang barisnya diulang per data): source = jenis data per baris (activities, actionItems, decisions, followUps, pendingIssues, appendix, participants). headerRow = indeks baris judul kolom (-1 bila tidak ada). firstDataRow..lastDataRow = baris contoh yang akan diganti data (semua baris contoh berurutan).',
      '  columns: untuk SETIAP sel di baris firstDataRow (c0, c1, ...), pilih field: no=nomor urut, title=judul singkat, description=uraian, titleDescription=judul tebal + uraian, pic=penanggung jawab, deadline=tenggat, status=status pekerjaan, remarks=keterangan, expectedResult=hasil yang diharapkan, dependency=ketergantungan, name=nama, role=jabatan, text=teks utama, ignore=biarkan kosong.',
      '  Baris di atas header (judul, tanggal, peserta) BUKAN baris data.',
      'participantGrids: sel-sel berisi contoh nama peserta (mis. "Nama [Jabatan]") yang tersusun sebagai grid. rows = indeks baris, cols = indeks sel di baris itu.',
      'notes: satu kalimat ringkas dalam Bahasa Indonesia tentang struktur template ini.',
      '',
      'OUTLINE:',
      outlineText
    ].join('\n');
  }

  function aiPlan(model) {
    var raw = Ai_.generateJson(aiPrompt(outline(model)), PLAN_SCHEMA, 'pemetaan template');
    return raw;
  }

  // ---------- Validasi rencana ----------

  /** Paragraf tujuan dari ID: {block, row, cell, para} atau null. */
  function resolvePara(model, id) {
    var m = /^(B\d+)(?:\.r(\d+)\.c(\d+)\.p(\d+))?$/.exec(String(id || ''));
    if (!m) return null;
    var bi = blockById(model, m[1]);
    if (bi === -1) return null;
    var b = model.blocks[bi];
    if (m[2] === undefined) return b.kind === 'p' ? { bi: bi } : null;
    if (b.kind !== 'tbl') return null;
    var t = tableOf(b);
    var row = t.items[+m[2]];
    var cell = row && rowCells(row)[+m[3]];
    var p = cell && cellParas(cell)[+m[4]];
    return p ? { bi: bi, r: +m[2], c: +m[3], p: +m[4] } : null;
  }

  function validate(model, plan) {
    plan = plan || {};
    var out = { values: [], sections: [], tables: [], participantGrids: [], notes: String(plan.notes || '').slice(0, 300) };
    var usedRows = {};
    var markRows = function (table, rows) { rows.forEach(function (r) { usedRows[table + ':' + r] = true; }); };
    var rowUsed = function (table, r) { return !!usedRows[table + ':' + r]; };

    (plan.tables || []).forEach(function (t) {
      var bi = blockById(model, t.table);
      if (bi === -1 || model.blocks[bi].kind !== 'tbl' || TABLE_SOURCES.indexOf(t.source) === -1) return;
      var rows = tableOf(model.blocks[bi]).items;
      var f = +t.firstDataRow, l = +t.lastDataRow, h = t.headerRow === undefined ? -1 : +t.headerRow;
      if (!(f >= 0 && f < rows.length && l >= f && l < rows.length) || h >= f) return;
      var range = [];
      for (var r = f; r <= l; r++) { if (rowUsed(t.table, r)) return; range.push(r); }
      var nCells = rowCells(rows[f]).length;
      var cols = (t.columns || []).filter(function (c) { return c.col >= 0 && c.col < nCells && COLUMN_FIELDS.indexOf(c.field) !== -1; });
      if (!cols.length || !cols.some(function (c) { return c.field !== 'ignore' && c.field !== 'no'; })) return;
      markRows(t.table, range);
      out.tables.push({ table: t.table, source: t.source, headerRow: h, firstDataRow: f, lastDataRow: l, columns: cols.map(function (c) { return { col: +c.col, field: c.field }; }) });
    });

    (plan.participantGrids || []).forEach(function (g) {
      var bi = blockById(model, g.table);
      if (bi === -1 || model.blocks[bi].kind !== 'tbl') return;
      var rows = tableOf(model.blocks[bi]).items;
      var rs = (g.rows || []).map(Number).filter(function (r) { return r >= 0 && r < rows.length && !rowUsed(g.table, r); });
      if (!rs.length) return;
      var nCells = rowCells(rows[rs[0]]).length;
      var cs = (g.cols || []).map(Number).filter(function (c) { return c >= 0 && c < nCells; });
      if (!cs.length) return;
      rs.sort(function (a, b) { return a - b; });
      markRows(g.table, rs);
      out.participantGrids.push({ table: g.table, rows: rs, cols: cs });
    });

    var seen = {};
    (plan.values || []).forEach(function (v) {
      if (VALUE_FIELDS.indexOf(v.field) === -1 || seen[v.target]) return;
      var loc = resolvePara(model, v.target);
      if (!loc) return;
      var tableId = model.blocks[loc.bi].id;
      if (loc.r !== undefined && rowUsed(tableId, loc.r)) return;
      seen[v.target] = true;
      out.values.push({ target: v.target, field: v.field, keepLabel: !!v.keepLabel });
    });

    var headings = {};
    (plan.sections || []).forEach(function (s) {
      var hi = blockById(model, s.heading);
      if (hi === -1 || model.blocks[hi].kind !== 'p' || SECTION_FIELDS.indexOf(s.field) === -1 || headings[s.heading] || seen[s.heading]) return;
      var sec = { heading: s.heading, field: s.field };
      if (s.sampleFrom) {
        var a = blockById(model, s.sampleFrom), z = blockById(model, s.sampleTo || s.sampleFrom);
        var ok = a > hi && z >= a;
        for (var k = a; ok && k <= z; k++) {
          var b = model.blocks[k];
          if (b.id && (b.kind !== 'p' || seen[b.id])) ok = false;
        }
        if (ok) { sec.sampleFrom = s.sampleFrom; sec.sampleTo = s.sampleTo || s.sampleFrom; }
      }
      headings[s.heading] = true;
      out.sections.push(sec);
    });
    // Rentang contoh tidak boleh tumpang tindih atau memuat judul bagian lain.
    out.sections = out.sections.filter(function (s) {
      if (!s.sampleFrom) return true;
      var a = blockById(model, s.sampleFrom), z = blockById(model, s.sampleTo);
      return !out.sections.some(function (o) {
        if (o === s) return false;
        var h = blockById(model, o.heading);
        if (h >= a && h <= z) return true;
        if (!o.sampleFrom) return false;
        var oa = blockById(model, o.sampleFrom), oz = blockById(model, o.sampleTo);
        return oa <= z && oz >= a && blockById(model, o.heading) < blockById(model, s.heading);
      });
    });
    return out;
  }

  function isEmptyPlan(p) {
    return !p || !(p.values.length || p.sections.length || p.tables.length || p.participantGrids.length);
  }

  /** Gabungan: kategori dari AI dipakai bila ada; selebihnya dari pola. Nilai label digabung. */
  function merge(model, ai, heur) {
    if (isEmptyPlan(ai)) return heur;
    var merged = {
      values: ai.values.slice(),
      sections: ai.sections.length ? ai.sections : heur.sections,
      tables: ai.tables.length ? ai.tables : heur.tables,
      participantGrids: ai.participantGrids.length ? ai.participantGrids : heur.participantGrids,
      notes: ai.notes
    };
    var targets = {};
    merged.values.forEach(function (v) { targets[v.target] = true; });
    var haveField = {};
    merged.values.forEach(function (v) { haveField[v.field] = true; });
    heur.values.forEach(function (v) { if (!targets[v.target] && !haveField[v.field]) merged.values.push(v); });
    return validate(model, merged);
  }

  // ---------- Isi ----------

  var CONTENT_FIELDS = ['summary', 'activities', 'decisions', 'actionItems', 'followUps', 'pendingIssues', 'appendix'];

  function firstSentence(t) {
    var m = /^(.+?[.!?])(\s|$)/.exec(String(t || '').trim());
    return m ? m[1] : String(t || '').trim();
  }

  function paragraphs(t) { return String(t || '').split(/\n\s*\n/).map(function (s) { return s.trim(); }).filter(Boolean); }

  /** Siapa menampung apa, dengan memperhitungkan bagian yang tidak ada di template. */
  function routing(plan) {
    var placed = {};
    plan.sections.forEach(function (s) { placed[s.field] = true; });
    plan.tables.forEach(function (t) { placed[t.source] = true; });
    var r = { placed: placed };
    r.summaryFirstOnly = !!placed.notes && !!placed.summary;
    r.actionsIntoFollowUps = !placed.actionItems && !!placed.followUps;
    r.pendingInto = placed.pendingIssues ? null : placed.appendix ? 'appendix' : placed.followUps ? 'followUps' : null;
    r.activitiesCovered = !!(placed.activities || placed.keyPoints || placed.notes);
    return r;
  }

  /** Item untuk satu bagian: [{title, body, segs}] */
  function sectionItems(field, v, route) {
    var h = H();
    var paras = paragraphs(v.ringkasan);
    switch (field) {
      case 'summary': return (route.summaryFirstOnly ? paras.slice(0, 1) : paras).map(function (p) { return { body: p }; });
      case 'notes': return (route.placed.summary ? paras.slice(1) : paras).map(function (p) { return { body: p }; })
        .concat(route.placed.activities || route.placed.keyPoints ? [] : v.activities.map(activityItem));
      case 'keyPoints': return v.activities.map(function (a) { return { title: a.judul, body: firstSentence(a.uraian) }; });
      case 'activities': return v.activities.map(activityItem);
      case 'decisions': return v.keputusan.map(function (k) { return { title: k.judul, body: k.uraian }; });
      case 'actionItems': return v.actionItems.map(function (a) { return { segs: h.actionSegs(a) }; });
      case 'followUps': {
        var items = (route.actionsIntoFollowUps ? v.actionItems.map(function (a) { return { segs: h.actionSegs(a) }; }) : [])
          .concat(v.followUps.map(function (f) { return { body: f }; }));
        if (route.pendingInto === 'followUps') items = items.concat(v.perluKonfirmasi.map(function (f) { return { body: h.TO_CONFIRM + ': ' + f }; }));
        return items;
      }
      case 'pendingIssues': return v.perluKonfirmasi.map(function (f) { return { body: f }; });
      case 'appendix': {
        var ap = v.appendix.map(function (x) { return { title: x.judul, body: x.uraian }; });
        if (route.pendingInto === 'appendix' && v.perluKonfirmasi.length) ap.push({ title: h.TO_CONFIRM, body: v.perluKonfirmasi.join('\n') });
        return ap;
      }
      case 'participants': return v.peserta.map(function (p) { return { body: p.nama + (p.jabatan ? ' (' + p.jabatan + ')' : '') }; });
    }
    return [];
  }

  function activityItem(a) {
    var h = H();
    var meta = [];
    if (a.pic) meta.push('PIC: ' + a.pic);
    if (a.status) meta.push('Status: ' + a.status);
    if (a.remarks) meta.push(a.remarks);
    return { title: a.judul, body: a.uraian + (meta.length ? ' (' + meta.join('; ') + ')' : '') };
  }

  var EMPTY = {
    summary: 'Tidak ada ringkasan.', keyPoints: 'Tidak ada pembahasan yang tercatat.', notes: 'Tidak ada catatan.',
    activities: 'Tidak ada pembahasan yang tercatat.', decisions: 'Tidak ada keputusan yang tercatat.',
    actionItems: 'Tidak ada action item yang tercatat.', followUps: 'Tidak ada tindak lanjut yang tercatat.',
    pendingIssues: 'Tidak ada.', appendix: 'Tidak ada.', participants: 'Tidak disebutkan di rekaman.'
  };

  function valueOf(field, v) {
    var h = H();
    switch (field) {
      case 'title': return v.title || '';
      case 'documentTitle': return v.documentTitle || 'Minutes of Meeting';
      case 'date': return v.dateLong || v.dateText || '';
      case 'time': return v.waktu || h.TO_CONFIRM;
      case 'venue': return v.tempat || h.TO_CONFIRM;
      case 'participantsInline': return v.peserta.length ? v.peserta.map(function (p) { return p.nama; }).join(', ') : EMPTY.participants;
      case 'uploader': return v.uploader || '';
      case 'meetingId': return v.meetingId || '';
    }
    return '';
  }

  function rowItems(source, v, route) {
    var h = H();
    switch (source) {
      case 'activities': return v.activities.map(function (a) { return { title: a.judul, description: a.uraian, pic: a.pic, status: a.status, remarks: a.remarks, deadline: '' }; });
      case 'actionItems': return v.actionItems.map(function (a) { return { text: a.tugas, description: a.tugas, title: '', pic: a.pic, deadline: a.deadline, status: a.status, expectedResult: a.hasil, dependency: a.ketergantungan, remarks: [a.hasil, a.ketergantungan].filter(Boolean).join('; ') }; });
      case 'decisions': return v.keputusan.map(function (k) { return { title: k.judul, description: k.uraian, text: k.judul ? k.judul + ': ' + k.uraian : k.uraian }; });
      case 'followUps': return (route.actionsIntoFollowUps ? v.actionItems.map(function (a) { return { text: h.actionText(a), pic: a.pic, deadline: a.deadline }; }) : [])
        .concat(v.followUps.map(function (f) { return { text: f, description: f }; }));
      case 'pendingIssues': return v.perluKonfirmasi.map(function (f) { return { text: f, description: f }; });
      case 'appendix': return v.appendix.map(function (x) { return { title: x.judul, description: x.uraian, text: x.judul ? x.judul + ': ' + x.uraian : x.uraian }; });
      case 'participants': return v.peserta.map(function (p) { return { name: p.nama, role: p.jabatan, text: p.nama }; });
    }
    return [];
  }

  function cellSegs(field, item, n, sampleBold) {
    var h = H();
    if (!item) return [{ text: '' }];
    switch (field) {
      case 'no': return [{ text: String(n + 1) }];
      case 'titleDescription': return item.title ? [{ text: item.title + ': ', bold: true }, { text: item.description || '' }] : [{ text: item.description || item.text || '' }];
      case 'title': return [{ text: item.title || item.text || '', bold: sampleBold }];
      case 'description': return [{ text: item.description || item.text || '' }];
      case 'text': return [{ text: item.text || item.description || '' }];
      case 'pic': return [{ text: item.pic || h.NONE }];
      case 'deadline': return [{ text: item.deadline || h.TO_CONFIRM }];
      case 'status': return [{ text: item.status || h.TO_CONFIRM, bold: sampleBold }];
      case 'remarks': return [{ text: item.remarks || '-' }];
      case 'expectedResult': return [{ text: item.expectedResult || '-' }];
      case 'dependency': return [{ text: item.dependency || '-' }];
      case 'name': return [{ text: item.name || '' }];
      case 'role': return [{ text: item.role || '' }];
    }
    return [{ text: '' }];
  }

  // ---------- Menjalankan rencana ----------

  function apply(xml, plan, v) {
    var h = H();
    var model = parse(xml);
    var route = routing(plan);
    var report = { values: 0, tables: [], sections: [], participants: 0, appended: [] };

    // 1. Isian nilai.
    plan.values.forEach(function (val) {
      var loc = resolvePara(model, val.target);
      if (!loc) return;
      var value = valueOf(val.field, v);
      var setter = function (p) {
        var t = text(p).trim();
        var idx = t.indexOf(':');
        if (val.keepLabel && idx !== -1) {
          return h.para(p, [{ text: t.slice(0, idx).replace(/\s+$/, ''), bold: firstRunBold(p) }, { text: ' : ' + value }]);
        }
        return h.para(p, [{ text: value, bold: firstRunBold(p) }]);
      };
      var b = model.blocks[loc.bi];
      if (loc.r === undefined) { b.xml = setter(b.xml); }
      else {
        var cell = rowCells(tableOf(b).items[loc.r])[loc.c];
        var p = cellParas(cell)[loc.p];
        p.xml = setter(p.xml);
        b.dirty = true;
      }
      report.values++;
    });

    // 2. Grid peserta dan tabel data (baris diganti dari bawah ke atas agar indeks tetap benar).
    var tableOps = [];
    plan.participantGrids.forEach(function (g) { tableOps.push({ kind: 'grid', table: g.table, start: g.rows[0], op: g }); });
    plan.tables.forEach(function (t) { tableOps.push({ kind: 'rows', table: t.table, start: t.firstDataRow, op: t }); });
    tableOps.sort(function (a, b) { return a.table === b.table ? b.start - a.start : 0; });
    tableOps.forEach(function (o) {
      var bi = blockById(model, o.table);
      var block = model.blocks[bi];
      var t = tableOf(block);
      if (o.kind === 'grid') {
        report.participants = fillGrid(t, o.op, v.peserta);
      } else {
        var items = rowItems(o.op.source, v, route);
        fillRows(t, o.op, items, o.op.source);
        report.tables.push({ source: o.op.source, rows: items.length });
      }
      block.dirty = true;
    });
    model.blocks.forEach(function (b) { if (b.dirty) { rebuildTable(b); delete b.dirty; } });

    // 3. Bagian berjudul (dari bawah ke atas).
    var secs = plan.sections.slice().sort(function (a, b) { return blockById(model, b.heading) - blockById(model, a.heading); });
    secs.forEach(function (s) {
      var hi = blockById(model, s.heading);
      var from = s.sampleFrom ? blockById(model, s.sampleFrom) : -1;
      var to = s.sampleTo ? blockById(model, s.sampleTo) : -1;
      var samples = from === -1 ? [] : model.blocks.slice(from, to + 1).filter(function (b) { return b.kind === 'p' && text(b.xml).trim(); }).map(function (b) { return b.xml; });
      var top = samples.filter(function (p) { return ilvl(p) <= 0; })[0] || samples[0] || plainFrom(model.blocks[hi].xml);
      var sub = samples.filter(function (p) { return ilvl(p) > ilvl(top); })[0] || null;
      var items = sectionItems(s.field, v, route);
      var xmlOut = items.length ? renderItems(items, top, sub) : h.para(top, [{ text: EMPTY[s.field] || '-' }]);
      var block = { kind: 'gen', xml: xmlOut };
      if (from === -1) model.blocks.splice(hi + 1, 0, block);
      else model.blocks.splice(from, to - from + 1, block);
      report.sections.push({ field: s.field, items: items.length });
    });

    // 4. Isi penting yang tidak punya tempat: tambahkan di akhir agar tidak hilang.
    var extra = [];
    var headingSample = plan.sections.length ? findHeadingXml(model, plan) : null;
    var need = [
      // Ringkasan hanya ditambahkan bila template juga tidak punya tempat pembahasan: tabel/daftar
      // pembahasan sudah memuat semua topik secara rinci, jadi ringkasan terpisah akan berulang.
      ['summary', !route.placed.summary && !route.placed.notes && !route.activitiesCovered && v.ringkasan, 'Ringkasan'],
      ['activities', !route.activitiesCovered && v.activities.length, 'Pembahasan'],
      ['decisions', !route.placed.decisions && v.keputusan.length, 'Key Decisions'],
      ['actionItems', !route.placed.actionItems && !route.actionsIntoFollowUps && v.actionItems.length, 'Action Items'],
      ['followUps', !route.placed.followUps && v.followUps.length, 'Follow-ups'],
      ['pendingIssues', !route.placed.pendingIssues && !route.pendingInto && v.perluKonfirmasi.length, 'Perlu dikonfirmasi']
    ];
    need.forEach(function (n) {
      if (!n[1]) return;
      var items = sectionItems(n[0], v, route);
      if (!items.length) return;
      var head = headingSample ? h.para(headingSample, [{ text: n[2], bold: firstRunBold(headingSample) }]) : '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">' + h.esc(n[2]) + '</w:t></w:r></w:p>';
      extra.push(head + renderItems(items, '<w:p></w:p>', null));
      report.appended.push(n[0]);
    });
    if (extra.length) model.blocks.push({ kind: 'gen', xml: extra.join('') });
    return { xml: serialize(model), report: report };
  }

  function findHeadingXml(model, plan) {
    var i = blockById(model, plan.sections[0].heading);
    return i === -1 ? null : model.blocks[i].xml;
  }

  /** Paragraf polos berbasis format judul (tanpa tebal) untuk bagian tanpa contoh. */
  function plainFrom(headingXml) {
    var pPr = (headingXml.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || [''])[0].replace(/<w:outlineLvl [^>]*\/>/, '').replace(/<w:pStyle w:val="(Heading|Judul|Title)[^"]*"\/>/, '');
    return '<w:p>' + pPr + '<w:r><w:rPr></w:rPr><w:t></w:t></w:r></w:p>';
  }

  function renderItems(items, top, sub) {
    var h = H();
    return items.map(function (x) {
      if (x.segs) return h.para(top, x.segs);
      var lines = String(x.body || '').split('\n').map(function (l) { return l.trim(); }).filter(Boolean);
      if (x.title && sub) return h.para(top, [{ text: x.title + ':', bold: true }]) + lines.map(function (l) { return h.para(sub, [{ text: l }]); }).join('');
      if (x.title) return h.para(top, [{ text: x.title + ': ', bold: true }, { text: lines.join(' ') }]);
      return h.para(top, [{ text: lines.join(' ') }]);
    }).join('');
  }

  function fillRows(t, op, items, source) {
    var h = H();
    var proto = t.items[op.firstDataRow];
    var protoCells = rowCells(proto);
    var list = items.length ? items : [null];
    var built = list.map(function (item, n) {
      var cells = protoCells.map(function (c, ci) {
        var col = op.columns.filter(function (x) { return x.col === ci; })[0];
        var sample = (cellParas(c)[0] || { xml: '<w:p></w:p>' }).xml;
        var segs;
        if (!item) {
          var firstText = op.columns.filter(function (x) { return x.field !== 'no' && x.field !== 'ignore'; })[0];
          segs = firstText && firstText.col === ci ? [{ text: EMPTY[source] || '-' }] : [{ text: '' }];
        } else {
          segs = cellSegs(col ? col.field : 'ignore', item, n, /<w:b\/>/.test(c.xml));
        }
        return setCell(c, h.para(sample, segs));
      });
      return h.cantSplit(replaceRowCells(proto, cells));
    });
    var newRows = built.map(function (xml) { return { name: 'tr', xml: xml }; });
    var count = op.lastDataRow - op.firstDataRow + 1;
    t.items.splice.apply(t.items, [op.firstDataRow, count].concat(newRows));
    t.gaps.splice.apply(t.gaps, [op.firstDataRow, count].concat(newRows.map(function () { return ''; })));
  }

  function setCell(cell, parasXml) {
    var c = cell.cell;
    var tcPr = (c.pre.match(/<w:tcPr>[\s\S]*?<\/w:tcPr>/) || [''])[0];
    return c.open + tcPr + parasXml + c.close;
  }

  function replaceRowCells(row, cellXmls) {
    var r = row.row;
    var copy = { open: r.open, pre: r.pre, items: cellXmls.map(function (x) { return { name: 'tc', xml: x }; }), gaps: r.gaps.slice(), post: r.post, close: r.close };
    return join(copy);
  }

  /** Grid peserta: isi berurutan; tambah baris dari baris terakhir grid bila peserta lebih banyak. */
  function fillGrid(t, g, people) {
    var h = H();
    var perRow = g.cols.length;
    var nRows = Math.max(1, Math.ceil(people.length / perRow));
    var firstRow = t.items[g.rows[0]];
    var contRow = g.rows.length > 1 ? t.items[g.rows[1]] : null;
    var built = [];
    for (var r = 0; r < Math.max(nRows, 1); r++) {
      var base = r === 0 ? firstRow : (contRow || firstRow);
      var cells = rowCells(base).map(function (c, ci) {
        var slot = g.cols.indexOf(ci);
        if (slot === -1) {
          if (r > 0 && !contRow && /<w:vMerge w:val="restart"\/>/.test(c.xml)) {
            var pPr = ((cellParas(c)[0] || { xml: '' }).xml.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || [''])[0];
            return c.cell.open + (c.cell.pre.match(/<w:tcPr>[\s\S]*?<\/w:tcPr>/) || [''])[0].replace('<w:vMerge w:val="restart"/>', '<w:vMerge/>') + '<w:p>' + pPr + '</w:p>' + c.cell.close;
          }
          return c.xml;
        }
        var src = rowCells(firstRow)[ci] || c;
        var ps = cellParas(src);
        var person = people[r * perRow + slot];
        var name = person ? person.nama : '';
        var role = person ? person.jabatan : '';
        var xml = h.para((ps[0] || { xml: '<w:p></w:p>' }).xml, [{ text: name }]);
        if (ps.length > 1) xml += h.para(ps[1].xml, [{ text: role ? '[' + role + ']' : '' }]);
        else if (role) xml = h.para((ps[0] || { xml: '<w:p></w:p>' }).xml, [{ text: name + '\n[' + role + ']' }]);
        return setCell(c, xml);
      });
      built.push({ name: 'tr', xml: h.cantSplit(replaceRowCells(base, cells)) });
    }
    // Ganti baris grid (berurutan) dengan baris baru.
    var first = g.rows[0], last = g.rows[g.rows.length - 1];
    t.items.splice.apply(t.items, [first, last - first + 1].concat(built));
    t.gaps.splice.apply(t.gaps, [first, last - first + 1].concat(built.map(function () { return ''; })));
    return people.length;
  }

  // ---------- Ringkasan untuk ditampilkan ----------

  function headingText(model, id) {
    var i = model ? blockById(model, id) : -1;
    var t = i === -1 ? '' : text(model.blocks[i].xml).trim();
    return t ? '"' + t.slice(0, 60) + '"' : id;
  }

  function tableHeader(model, t) {
    var i = model ? blockById(model, t.table) : -1;
    if (i === -1 || t.headerRow < 0) return '';
    var row = tableOf(model.blocks[i]).items[t.headerRow];
    return row ? rowCells(row).map(function (c) { return text(c.xml).trim(); }).filter(Boolean).join(' | ') : '';
  }

  function describe(plan, source, model) {
    if (source === 'placeholder') return ['Template memakai placeholder {{...}}; isi diganti tepat di placeholder.'];
    if (!plan || isEmptyPlan(plan)) return ['Struktur tidak dikenali. Isi MoM ditambahkan di akhir dokumen.'];
    var lines = [];
    plan.tables.forEach(function (t) {
      var head = tableHeader(model, t);
      lines.push('Tabel' + (head ? ' "' + head + '"' : ' ' + t.table) + ' diisi ' + LABEL[t.source] + ', satu baris per data (' + (t.lastDataRow - t.firstDataRow + 1) + ' baris contoh diganti). Kolom: ' +
        t.columns.map(function (c) { return LABEL[c.field] || c.field; }).join(', ') + '.');
    });
    plan.sections.forEach(function (s) { lines.push('Bagian ' + headingText(model, s.heading) + ' diisi ' + LABEL[s.field] + '.'); });
    if (plan.participantGrids.length) lines.push('Peserta diisi ke ' + plan.participantGrids[0].rows.length * plan.participantGrids[0].cols.length + ' slot; baris ditambah otomatis bila kurang.');
    if (plan.values.length) {
      var f = {};
      plan.values.forEach(function (v) { f[LABEL[v.field]] = true; });
      lines.push('Isian: ' + Object.keys(f).join(', ') + '.');
    }
    var route = routing(plan);
    var missing = [];
    if (!route.placed.summary && !route.placed.notes && !route.activitiesCovered) missing.push('Ringkasan');
    if (!route.activitiesCovered) missing.push('Pembahasan');
    if (!route.placed.decisions) missing.push('Key Decisions');
    if (!route.placed.actionItems && !route.actionsIntoFollowUps) missing.push('Action items');
    if (missing.length) lines.push('Tidak ada tempat di template untuk: ' + missing.join(', ') + '. Bagian ini ditambahkan di akhir dokumen agar tidak hilang.');
    if (route.actionsIntoFollowUps) lines.push('Action items (dengan PIC dan target) masuk ke bagian Follow-ups.');
    if (plan.notes) lines.push('Catatan analisis: ' + plan.notes);
    return lines;
  }

  return {
    parse: parse, outline: outline, heuristicPlan: heuristicPlan, aiPlan: aiPlan, validate: validate, merge: merge,
    isEmptyPlan: isEmptyPlan, apply: apply, describe: describe, PLAN_SCHEMA: PLAN_SCHEMA,
    FIELDS: { VALUE_FIELDS: VALUE_FIELDS, SECTION_FIELDS: SECTION_FIELDS, TABLE_SOURCES: TABLE_SOURCES, COLUMN_FIELDS: COLUMN_FIELDS }
  };
})();
