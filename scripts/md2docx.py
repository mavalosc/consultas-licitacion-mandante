"""Convierte la circular en Markdown a Word (.docx).

Uso: python md2docx.py "Circular Aclaratoria N1.md" "adjuntos/Circular Aclaratoria N1.docx" ["Texto del pie de página"]
Soporta: # título, ## secciones, - viñetas, 1. listas, | tablas |, **negritas**. Resalta [COMPLETAR] en amarillo.
Hoja carta, Calibri 10,5, encabezados de tabla azules que se repiten, pie con número de página.
Antes de regenerar, compara con el .docx existente: si el usuario lo editó en Word, se perderían sus cambios.
"""
import re, sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

src, dst = sys.argv[1], sys.argv[2]
PIE = sys.argv[3] if len(sys.argv) > 3 else None
lines = open(src, encoding='utf-8').read().splitlines()

doc = Document()
sec = doc.sections[0]
sec.page_height, sec.page_width = Cm(27.94), Cm(21.59)  # carta
for m in ('left_margin', 'right_margin'): setattr(sec, m, Cm(2.2))
sec.top_margin = sec.bottom_margin = Cm(2)

st = doc.styles['Normal']; st.font.name = 'Calibri'; st.font.size = Pt(10.5)
st.element.rPr.rFonts.set(qn('w:eastAsia'), 'Calibri')
st.paragraph_format.space_after = Pt(4)
AZUL = RGBColor(0x1F, 0x4E, 0x78)
for name, size in (('Title', 18), ('Heading 1', 13)):
    s = doc.styles[name]; s.font.name = 'Calibri'; s.font.size = Pt(size); s.font.color.rgb = AZUL; s.font.bold = True
doc.styles['Heading 1'].paragraph_format.space_before = Pt(10)

def add_runs(p, text):
    for part in re.split(r'(\*\*[^*]+\*\*)', text):
        if not part: continue
        if part.startswith('**') and part.endswith('**'):
            r = p.add_run(part[2:-2]); r.bold = True
        else:
            r = p.add_run(part)
        if '[COMPLETAR' in part:
            r.font.highlight_color = 7  # amarillo

def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), hexcolor); tcPr.append(shd)

def table(rows):
    hdr = rows[0]; body = rows[1:]
    t = doc.add_table(rows=1, cols=len(hdr)); t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(hdr):
        c = t.rows[0].cells[j]; c.text = ''; p = c.paragraphs[0]
        r = p.add_run(h.replace('**', '')); r.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF); r.font.size = Pt(9.5)
        shade(c, '1F4E78')
    for row in body:
        cells = t.add_row().cells
        for j, v in enumerate(row):
            p = cells[j].paragraphs[0]; add_runs(p, v)
            for r in p.runs: r.font.size = Pt(9.5)
    # repetir encabezado
    trPr = t.rows[0]._tr.get_or_add_trPr(); e = OxmlElement('w:tblHeader'); e.set(qn('w:val'), 'true'); trPr.append(e)
    doc.add_paragraph()

i = 0
while i < len(lines):
    ln = lines[i].rstrip()
    if ln.startswith('|'):
        rows = []
        while i < len(lines) and lines[i].startswith('|'):
            cells = [c.strip() for c in lines[i].strip().strip('|').split('|')]
            if not all(re.fullmatch(r':?-{3,}:?', c) for c in cells): rows.append(cells)
            i += 1
        table(rows); continue
    if ln.startswith('# '):
        p = doc.add_paragraph(ln[2:], style='Title'); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif ln.startswith('## '):
        doc.add_paragraph(ln[3:], style='Heading 1')
    elif ln.startswith('- '):
        add_runs(doc.add_paragraph(style='List Bullet'), ln[2:])
    elif re.match(r'\d+\. ', ln):
        add_runs(doc.add_paragraph(style='List Number'), re.sub(r'^\d+\. ', '', ln))
    elif ln.strip():
        p = doc.add_paragraph(); add_runs(p, ln)
        if ln.startswith('**') and ':**' in ln: p.paragraph_format.space_after = Pt(0)
    i += 1

# pie de página con número
fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = fp.add_run((PIE + ' · ' if PIE else '') + 'Página '); r.font.size = Pt(8)
for kind, txt in (('begin', None), (None, 'PAGE'), ('end', None)):
    run = fp.add_run(); run.font.size = Pt(8)
    if kind:
        e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), kind); run._r.append(e)
    else:
        e = OxmlElement('w:instrText'); e.set(qn('xml:space'), 'preserve'); e.text = txt; run._r.append(e)
doc.save(dst)
print('ok', dst)
