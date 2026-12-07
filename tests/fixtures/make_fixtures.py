"""Membuat template DOCX uji seperti buatan Word. Jalankan: python3 tests/fixtures/make_fixtures.py"""
import base64, io, os
from docx import Document
from docx.shared import Pt, Cm

HERE = os.path.dirname(os.path.abspath(__file__))
# Logo PNG 1x1 biru
LOGO = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==')

def run(p, text, bold=False, size=12):
    r = p.add_run(text)
    r.font.name = 'Calibri'
    r.font.size = Pt(size)
    r.bold = bold
    return r

doc = Document()
header = doc.sections[0].header
hp = header.paragraphs[0]
hp.add_run().add_picture(io.BytesIO(LOGO), width=Cm(1.5))
run(hp, '  {{JUDUL_DOKUMEN}}', bold=True, size=14)

p = doc.add_paragraph()
run(p, 'Rapat: ', bold=True)
run(p, '{{JUDUL')          # placeholder sengaja terpecah ke beberapa run
run(p, '_MEETING')
run(p, '}}')
p = doc.add_paragraph(); run(p, 'Tanggal: {{TANGGAL}}   Notulis: {{PENGUNGGAH}}')
doc.add_heading('Peserta', level=2)
run(doc.add_paragraph(style='List Bullet'), '{{PESERTA}}')
doc.add_heading('Ringkasan', level=2)
run(doc.add_paragraph(), '{{RINGKASAN}}')
doc.add_heading('Poin Penting', level=2)
run(doc.add_paragraph(style='List Bullet'), '{{POIN_PENTING}}')
doc.add_heading('Keputusan', level=2)
run(doc.add_paragraph(style='List Number'), '{{KEPUTUSAN}}')
doc.add_heading('Action Items', level=2)
t = doc.add_table(rows=2, cols=4)
t.style = 'Table Grid'
for i, h in enumerate(['No', 'Tugas', 'PIC', 'Deadline']):
    run(t.rows[0].cells[i].paragraphs[0], h, bold=True)
for i, h in enumerate(['{{AI_NO}}', '{{AI_TUGAS}}', '{{AI_PIC}}', '{{AI_DEADLINE}}']):
    c = t.rows[1].cells[i].paragraphs[0]
    run(c, h[:5]); run(c, h[5:])  # terpecah juga
doc.add_heading('Perlu Dikonfirmasi', level=2)
run(doc.add_paragraph(style='List Bullet'), '{{PERLU_KONFIRMASI}}')
doc.save(os.path.join(HERE, 'template-word.docx'))

doc = Document()
run(doc.add_paragraph(), 'KOP SURAT PT GASPI', bold=True, size=16)
run(doc.add_paragraph(), 'Jl. Contoh No. 1, Jakarta')
doc.save(os.path.join(HERE, 'template-polos.docx'))
print('ok')
