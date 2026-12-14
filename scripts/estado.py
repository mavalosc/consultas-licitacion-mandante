"""Conteo por estado y lista de pendientes agrupada por tema.

Uso: python estado.py trabajo.xlsx [--texto]
  --texto  muestra además la respuesta actual de cada pendiente (útil para redactar el correo a colegas).
"""
import sys
from collections import Counter, defaultdict
from _comun import abrir, columnas, col

path = sys.argv[1]; texto = '--texto' in sys.argv
wb, ws = abrir(path); cols = columnas(ws)
cid, cest = col(cols, 'Id', 'N°', 'ID'), col(cols, 'Estado')
ctema = cols.get('Tema'); cresp = cols.get('Respuesta para enviar')
falta = {}
if 'Pendientes' in wb.sheetnames:
    for row in wb['Pendientes'].iter_rows(min_row=2, values_only=True):
        if row and row[0] is not None:
            falta[row[0]] = row[2]
cnt = Counter(); por_tema = defaultdict(list)
for r in range(2, ws.max_row + 1):
    i = ws.cell(r, cid).value
    if i is None:
        continue
    e = ws.cell(r, cest).value or '(vacío)'; cnt[e] += 1
    if e != 'Respondida':
        por_tema[(ws.cell(r, ctema).value if ctema else None) or 'Sin tema'].append((i, r))
print('Conteo:', dict(cnt), '| total', sum(cnt.values()))
for tema, items in sorted(por_tema.items(), key=lambda x: str(x[0])):
    print(f'\n## {tema}')
    for i, r in items:
        print(f'- {i}: {falta.get(i) or ""}')
        if texto and cresp:
            print('   ', str(ws.cell(r, cresp).value or '').replace('\n', ' ')[:400])
