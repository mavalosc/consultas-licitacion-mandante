"""Utilidades compartidas: columnas del Excel de trabajo buscadas por nombre de encabezado."""
import openpyxl

HOJA = 'Consultas y Respuestas'
CONTROL = ['Tema', 'Grupo', 'Id madre', 'Estado', 'Respuesta para enviar', 'Cambio', 'Nota interna']
ESTADOS = ('Respondida', 'Pendiente')


def abrir(path):
    wb = openpyxl.load_workbook(path)
    ws = wb[HOJA] if HOJA in wb.sheetnames else wb.worksheets[0]
    return wb, ws


def columnas(ws):
    """{nombre de encabezado: número de columna}"""
    return {str(c.value).strip(): c.column for c in ws[1] if c.value is not None}


def col(cols, *nombres):
    for n in nombres:
        if n in cols:
            return cols[n]
    # búsqueda flexible (sin mayúsculas, por prefijo)
    low = {k.lower(): v for k, v in cols.items()}
    for n in nombres:
        for k, v in low.items():
            if k.startswith(n.lower()):
                return v
    raise KeyError(f'No encuentro la columna {nombres}; encabezados: {list(cols)}')


def filas_por_id(ws, cols):
    cid = col(cols, 'Id', 'N°', 'Nº', 'ID')
    return {ws.cell(r, cid).value: r for r in range(2, ws.max_row + 1) if ws.cell(r, cid).value is not None}
