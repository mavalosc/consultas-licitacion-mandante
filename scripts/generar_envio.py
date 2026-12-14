"""Genera la copia limpia para enviar a los oferentes desde el Excel de trabajo.

Uso: python generar_envio.py trabajo.xlsx "<prefijo>"   ->  "AAAAMMDD <prefijo> - respuestas para enviar.xlsx"
Columnas: Id, Consulta, Tipo, Respuesta (= "Respuesta para enviar"), Estado. Sin columnas internas.
Avisa si alguna respuesta contiene [COMPLETAR] o notas internas.
"""
import sys, datetime, openpyxl, re
from collections import Counter
from openpyxl.styles import Font, Alignment, PatternFill
from _comun import abrir, columnas, col

path, prefijo = sys.argv[1], (sys.argv[2] if len(sys.argv) > 2 else 'Consultas')
wb, ws = abrir(path); cols = columnas(ws)
cid, cq = col(cols, 'Id', 'N°', 'ID'), col(cols, 'Consulta', 'Pregunta')
ct = cols.get('Tipo de Consulta') or cols.get('Tipo')
cr, ce = col(cols, 'Respuesta para enviar'), col(cols, 'Estado')
out = f'{datetime.date.today():%Y%m%d} {prefijo} - respuestas para enviar.xlsx'
nb = openpyxl.Workbook(); s = nb.active; s.title = 'Consultas y Respuestas'
s.append(['Id', 'Consulta', 'Tipo de Consulta', 'Respuesta', 'Estado'])
alertas = []
for r in range(2, ws.max_row + 1):
    i = ws.cell(r, cid).value
    if i is None:
        continue
    resp = ws.cell(r, cr).value
    if resp and re.search(r'\[COMPLETAR|PENDIENTE [A-ZÁÉÍÓÚ]{3,}|TODO|\?\?', str(resp)):
        alertas.append(i)
    s.append([i, ws.cell(r, cq).value, ws.cell(r, ct).value if ct else None, resp, ws.cell(r, ce).value])
for c in s[1]:
    c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E78')
    c.alignment = Alignment(vertical='center', wrap_text=True)
for k, w in zip('ABCDE', [6, 70, 14, 90, 16]):
    s.column_dimensions[k].width = w
for row in s.iter_rows(min_row=2):
    for c in row:
        c.alignment = Alignment(wrap_text=True, vertical='top')
s.freeze_panes = 'A2'; s.auto_filter.ref = f'A1:E{s.max_row}'
nb.save(out)
print(out, dict(Counter(ws.cell(r, ce).value for r in range(2, ws.max_row + 1) if ws.cell(r, cid).value is not None)))
if alertas:
    print('ATENCIÓN: respuestas con marcas internas o [COMPLETAR]:', alertas)
