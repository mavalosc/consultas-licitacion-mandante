"""Inserta una fila en una hoja de un Excel (típicamente el ECO / formulario de precios) sin romper fórmulas.

openpyxl.insert_rows NO desplaza fórmulas, referencias desde otras hojas, celdas combinadas ni altos de fila.
Esta función sí lo hace.

Uso como módulo (recomendado, para insertar varias filas y escribir su contenido):
    from eco_insertar_fila import insertar_fila
    wb = openpyxl.load_workbook('ECO modificado.xlsx')
    insertar_fila(wb, 'D-01', at=25, estilo_desde=24)      # nueva fila 25 con el formato de la 24
    ws = wb['D-01']
    ws['B25'], ws['C25'], ws['D25'], ws['E25'], ws['F25'] = '5.2.5', 'Descripción…', 'gl', 1, 0
    ws['G25'] = '=+E25*F25'
    ws['G20'] = '=SUM(G21:G25)'      # reescribe el subtotal de la sección: la inserción al final de un rango no lo amplía
    wb.save(...)

Uso por línea de comandos (una fila vacía):
    python eco_insertar_fila.py "ECO.xlsx" D-01 25 24

Después de insertar: revisa los subtotales de la sección y registra el cambio en la hoja "Cambios".
Verifica también que los subtotales originales incluyan todos los ítems (en un caso real omitían algunos).
"""
import re, copy, sys
import openpyxl
from openpyxl.worksheet.cell_range import CellRange

REF = re.compile(r"(?<![A-Za-z_])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(])")
TOKEN = re.compile(r"(?:'[^']*'|[A-Za-z0-9_\-\.]+)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?")


def _desplazar(texto, at):
    return REF.sub(lambda m: f"{m.group(1)}{m.group(2)}{m.group(3)}{int(m.group(4)) + 1 if int(m.group(4)) >= at else m.group(4)}", texto)


def _ajustar_formula(f, at, hoja_objetivo, es_misma_hoja):
    out, last = [], 0
    for t in TOKEN.finditer(f):
        libre = f[last:t.start()]
        out.append(_desplazar(libre, at) if es_misma_hoja else libre)
        hoja = t.group(0).split('!')[0].strip("'")
        out.append(_desplazar(t.group(0), at) if hoja == hoja_objetivo else t.group(0))
        last = t.end()
    resto = f[last:]
    out.append(_desplazar(resto, at) if es_misma_hoja else resto)
    return ''.join(out)


def insertar_fila(wb, hoja, at, estilo_desde=None):
    ws = wb[hoja]
    for s in wb:
        for row in s.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith('='):
                    c.value = _ajustar_formula(c.value, at, hoja, s.title == hoja)
    combinadas = [CellRange(str(m)) for m in ws.merged_cells.ranges]
    for m in combinadas:
        ws.unmerge_cells(str(m))
    altos = {r: ws.row_dimensions[r].height for r in range(at, ws.max_row + 1)}
    ws.insert_rows(at)
    for r, h in sorted(altos.items(), reverse=True):
        ws.row_dimensions[r + 1].height = h
    for m in combinadas:
        if m.min_row >= at:
            m.shift(row_shift=1)
        ws.merge_cells(m.coord)
    if estilo_desde:
        src_row = estilo_desde if estilo_desde < at else estilo_desde + 1
        for k in range(1, ws.max_column + 1):
            src = ws.cell(src_row, k)
            if src.has_style:
                ws.cell(at, k)._style = copy.copy(src._style)
        ws.row_dimensions[at].height = ws.row_dimensions[src_row].height
    return ws


if __name__ == '__main__':
    path, hoja, at = sys.argv[1], sys.argv[2], int(sys.argv[3])
    estilo = int(sys.argv[4]) if len(sys.argv) > 4 else None
    wb = openpyxl.load_workbook(path)
    insertar_fila(wb, hoja, at, estilo)
    wb.save(path)
    print(f'ok: fila {at} insertada en {hoja}; revisa los subtotales de la sección')
