"""Audita una carpeta de documentos antes de adjuntarlos a la circular.

Uso: python auditar_documentos.py <carpeta> [<carpeta2> ...]

Por cada PDF muestra: páginas, título probable, y alertas:
- ANULADO: el plano tiene timbre de anulado (y a qué plano remite, si lo dice) -> no adjuntar; pedir el reemplazo.
- INTERNO: estimación de inversión, presupuesto, acta, curva de avance, taller de riesgos/constructibilidad -> no adjuntar.
- SIN TEXTO: plano escaneado o vectorial sin texto; revisar a ojo.
También detecta duplicados por nombre entre carpetas y lista archivos no PDF (DWG, ZIP, DOCX).
Requiere pymupdf.
"""
import sys, os, re
from collections import defaultdict
try:
    import pymupdf as fitz
except ImportError:
    import fitz

INTERNO = re.compile(r'ESTIMACI[ÓO]N DE INVERSI[ÓO]N|PRESUPUESTO|ACTA DE REUNI|MINUTA|% Planned|Curva S|TALLER DE (RIESGOS|CONSTRUCTIBILIDAD)|CONFIDENCIAL', re.I)
TITULO = re.compile(r'(ESPECIFICACI[ÓO]N[^\n]{0,80}|LISTADO[^\n]{0,80}|MEMORIA DE C[ÁA]LCULO[^\n]{0,60}|FILOSOF[ÍI]A[^\n]{0,60}|BASES T[ÉE]CNICAS[^\n]{0,60}|PLANTA[^\n]{0,60}|DIAGRAMA[^\n]{0,60}|UNILINEAL[^\n]{0,40}|DISPOSICI[ÓO]N[^\n]{0,60})', re.I)
vistos = defaultdict(list)
for carpeta in sys.argv[1:]:
    for raiz, _, files in os.walk(carpeta):
        for f in sorted(files):
            p = os.path.join(raiz, f); vistos[f].append(raiz)
            if not f.lower().endswith('.pdf'):
                print(f'[otro]   {p}'); continue
            try:
                d = fitz.open(p); t = '\n'.join(pg.get_text() for pg in d); n = len(d)
            except Exception as e:
                print(f'[error]  {p}: {e}'); continue
            plano = re.sub(r'\s+', ' ', t)
            alert = []
            if 'ANULADO' in t.upper():
                m = re.search(r'REEMPLAZAD?O? POR(?: EL PLANO)?:?\s+(\S+)', plano, re.I)
                alert.append('ANULADO' + (f' -> {m.group(1)}' if m else ''))
            if INTERNO.search(t):
                alert.append('INTERNO')
            if len(plano.strip()) < 80:
                alert.append('SIN TEXTO')
            m = TITULO.search(t)
            tit = (m.group(1).strip() if m else plano[:90]).replace('\n', ' ')
            print(f'[{",".join(alert) or "ok"}] {f} ({n} pág) | {tit}')
dup = {k: v for k, v in vistos.items() if len(v) > 1}
if dup:
    print('\nDuplicados por nombre:')
    for k, v in dup.items():
        print(f'- {k}: {v}')
