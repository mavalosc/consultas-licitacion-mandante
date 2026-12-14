"""Crea el Excel de trabajo a partir del Excel original de consultas.

Uso: python init_trabajo.py "<original.xlsx>" trabajo.xlsx [--respuesta-col "Respuesta"]

- Copia la hoja de consultas tal cual (no modifica el original).
- Agrega columnas de control: Tema, Grupo, Id madre, Estado, Respuesta para enviar, Cambio, Nota interna.
- "Respuesta para enviar" es la ÚNICA columna de respuesta válida. Si el original trae una columna de
  respuesta tentativa, se copia ahí como punto de partida solo si se pasa --respuesta-col; el Estado
  queda en "Pendiente" para que cada respuesta se revise.
- Agrega hojas "Pendientes" (Id, Tema, Qué falta) y "Grupos" (Grupo, Tema, Id madre, Ids, Resumen).
"""
import sys, argparse, shutil
from openpyxl.styles import Font, PatternFill, Alignment
from _comun import abrir, columnas, col, CONTROL, HOJA

ap = argparse.ArgumentParser()
ap.add_argument('original'); ap.add_argument('destino')
ap.add_argument('--respuesta-col', default=None, help='encabezado de la columna con respuestas tentativas')
a = ap.parse_args()
if a.original == a.destino:
    sys.exit('El destino debe ser distinto del original (el original no se modifica).')
shutil.copyfile(a.original, a.destino)
wb, ws = abrir(a.destino)
ws.title = HOJA
cols = columnas(ws)
cid = col(cols, 'Id', 'N°', 'Nº', 'ID')
start = ws.max_column + 1
AZUL = PatternFill('solid', fgColor='1F4E78')
for i, name in enumerate(CONTROL):
    if name in cols:
        continue
    c = ws.cell(1, start + i, name)
    c.font = Font(bold=True, color='FFFFFF'); c.fill = AZUL
    c.alignment = Alignment(wrap_text=True, vertical='center')
cols = columnas(ws)
c_est, c_resp = cols['Estado'], cols['Respuesta para enviar']
c_tent = col(cols, a.respuesta_col) if a.respuesta_col else None
n = 0
for r in range(2, ws.max_row + 1):
    if ws.cell(r, cid).value is None:
        continue
    n += 1
    ws.cell(r, c_est).value = 'Pendiente'
    if c_tent:
        ws.cell(r, c_resp).value = ws.cell(r, c_tent).value
    for k in (c_resp,):
        ws.cell(r, k).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions[ws.cell(1, c_resp).column_letter].width = 90
ws.freeze_panes = 'B2'
for name, hdr in (('Pendientes', ['Id', 'Tema', 'Qué falta', 'A quién se pregunta', 'Actualizado']),
                  ('Grupos', ['Grupo', 'Tema', 'Id madre', 'Ids', 'Resumen'])):
    if name in wb.sheetnames:
        del wb[name]
    s = wb.create_sheet(name); s.append(hdr)
    for c in s[1]:
        c.font = Font(bold=True, color='FFFFFF'); c.fill = AZUL
wb.save(a.destino)
print(f'ok {a.destino}: {n} consultas; columnas de control agregadas; Estado inicial = Pendiente')
