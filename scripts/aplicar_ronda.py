"""Aplica una ronda de decisiones al Excel de trabajo, con verificación.

Uso: python aplicar_ronda.py trabajo.xlsx ronda_AAAAMMDD.json [--simular]

Formato del JSON:
{
  "nota": "ronda 09-12: respuestas del ingeniero de proyecto (decisiones 44-55)",   # se escribe en la columna Cambio
  "respuestas": {                                                 # reemplaza la respuesta completa
    "86": {"texto": "El equipo ...", "estado": "Respondida"},
    "164": {"texto": "... Pendiente – respuesta futura.", "estado": "Pendiente", "nota": "actualizada"}
  },
  "reemplazos": [                                                 # cambia un trozo en respuestas existentes
    {"ids": [8, 34, 131], "viejo": "entrada 380 VAC", "nuevo": "220 VAC", "nota": "decisión 50"},
    {"ids": "todas", "viejo": "500 MCM", "nuevo": "350 MCM"}      # "todas" = cualquier respuesta que lo contenga
  ],
  "pendientes": {"164": "Reutilización de cables; desconexión desde el equipo existente"}  # Qué falta; las respondidas se quitan solas
}

Reglas: si "viejo" no aparece en una consulta listada explícitamente, el script se detiene sin guardar
(el usuario pudo editar a mano). Con --simular muestra qué cambiaría y no guarda.
"""
import sys, json, datetime
from collections import Counter
from _comun import abrir, columnas, col, filas_por_id

path, rpath = sys.argv[1], sys.argv[2]; simular = '--simular' in sys.argv
R = json.load(open(rpath, encoding='utf-8'))
wb, ws = abrir(path); cols = columnas(ws); fila = filas_por_id(ws, cols)
cr, ce, cc = col(cols, 'Respuesta para enviar'), col(cols, 'Estado'), col(cols, 'Cambio')
hoy = f'{datetime.date.today():%d-%m}'
nota_ronda = R.get('nota', f'ronda {hoy}')
log = []


def key(i):
    return int(i) if str(i).isdigit() else i


def anota(r, nota):
    prev = ws.cell(r, cc).value
    ws.cell(r, cc).value = (prev + ' | ' if prev else '') + f'{hoy}: {nota}'


for i, d in R.get('respuestas', {}).items():
    i = key(i)
    if i not in fila:
        sys.exit(f'Id {i} no existe')
    r = fila[i]
    ws.cell(r, cr).value = d['texto']
    if 'estado' in d:
        ws.cell(r, ce).value = d['estado']
    anota(r, d.get('nota', nota_ronda)); log.append(f'{i}: respuesta -> {d.get("estado", "(estado igual)")}')

for rep in R.get('reemplazos', []):
    ids = rep['ids']
    if ids == 'todas':
        objetivo = [i for i, r in fila.items() if rep['viejo'] in str(ws.cell(r, cr).value or '')]
        estricto = False
    else:
        objetivo = [key(i) for i in ids]; estricto = True
    for i in objetivo:
        r = fila[i]; v = str(ws.cell(r, cr).value or '')
        if rep['viejo'] not in v:
            if estricto:
                sys.exit(f'ALTO: en la consulta {i} no está el texto "{rep["viejo"]}". No se guardó nada; revisa si el usuario la editó.')
            continue
        ws.cell(r, cr).value = v.replace(rep['viejo'], rep['nuevo'])
        anota(r, rep.get('nota', nota_ronda)); log.append(f'{i}: reemplazo "{rep["viejo"][:40]}"')

if 'Pendientes' in wb.sheetnames:
    pf = wb['Pendientes']
    respondidas = {i for i, r in fila.items() if ws.cell(r, ce).value == 'Respondida'}
    for rr in range(pf.max_row, 1, -1):
        if pf.cell(rr, 1).value in respondidas:
            pf.delete_rows(rr)
    existentes = {pf.cell(rr, 1).value: rr for rr in range(2, pf.max_row + 1)}
    for i, q in R.get('pendientes', {}).items():
        i = key(i)
        if i in existentes:
            pf.cell(existentes[i], 3).value = q; pf.cell(existentes[i], 5).value = hoy
        else:
            pf.append([i, ws.cell(fila[i], cols['Tema']).value if 'Tema' in cols else None, q, None, hoy])

print('\n'.join(log))
print('Conteo:', dict(Counter(ws.cell(r, ce).value for r in fila.values())))
if simular:
    print('(simulación: no se guardó)')
else:
    wb.save(path); print('guardado', path)
