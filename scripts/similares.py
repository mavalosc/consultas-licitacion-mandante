"""Encuentra consultas parecidas aunque usen otras palabras (sinónimos, plurales, tildes, errores de tipeo).

Método: normaliza el texto (minúsculas, sin tildes, sin plurales), reemplaza cada sinónimo por su término
canónico según sinonimos.json, y compara por palabras clave ponderadas (TF-IDF: pesan más las palabras raras
como "mufa" que las comunes como "favor"), con un pequeño aporte de similitud por letras (trigramas) que
tolera errores de tipeo. Sin dependencias externas.

El resultado son CANDIDATOS: el modelo debe leerlos y confirmar. En una prueba real (196 consultas), la
pareja correcta quedó entre las 3 primeras sugerencias en ~9 de cada 10 casos.

Uso:
  python similares.py grupos    trabajo.xlsx [--sinonimos sinonimos.json] [--top 3] [--min 0.25]
        Para cada consulta, las más parecidas. Sirve para armar los grupos de repetidas.
  python similares.py responder trabajo.xlsx [--decisiones decisiones.md] [--sinonimos ...] [--top 3]
        Para cada consulta pendiente, las respondidas y las decisiones más parecidas (reutilizar respuestas
        y no contradecir lo ya decidido).
  python similares.py buscar    trabajo.xlsx "texto libre" [--decisiones decisiones.md] [--top 8]
        Busca un tema en consultas, respuestas y decisiones.
  python similares.py sinonimo  sinonimos.json "<término canónico>" "<variante>" ["<variante>" ...]
        Agrega variantes al glosario (úsalo cada vez que el usuario aclare que dos términos son lo mismo).

Opciones: --estado-col / --consulta-col / --respuesta-col si los encabezados del Excel no son los estándar.
"""
import sys, re, json, math, argparse, unicodedata, os
from collections import Counter

STOP = set("""de la el los las en y a que se por para con del al un una unos unas es su sus o u como lo le les favor indicar
indica indique si son no sera seria debe deben esta este estos estas ese esa ser mas cual cuales quien quienes donde cuando
segun sobre entre tambien ya hay tiene tienen solicita solicitamos consulta consultamos aclarar confirmar entiende entendemos
mismo misma dicho dicha ello cada todo toda todos todas parte caso respecto ref bbtt punto item""".split())


def norm(t):
    t = unicodedata.normalize('NFD', str(t or '').lower())
    t = ''.join(c for c in t if unicodedata.category(c) != 'Mn')
    t = re.sub(r'[^a-z0-9/ ]', ' ', t)
    out = []
    for w in t.split():
        if len(w) > 4 and not w.isdigit():
            w = re.sub(r'(es|s)$', '', w)
        out.append(w)
    return ' '.join(out)


def cargar_sinonimos(path):
    if not path or not os.path.exists(path):
        return {}
    data = json.load(open(path, encoding='utf-8'))
    terminos = data.get('terminos', data)
    canon = {}
    for k, vs in terminos.items():
        nk = norm(k).replace(' ', '_')
        for v in [k] + list(vs):
            canon[norm(v)] = nk
    return canon


def aplicar(t, canon):
    t = ' ' + norm(t) + ' '
    for v in sorted(canon, key=len, reverse=True):
        if v:
            t = t.replace(' ' + v + ' ', ' ' + canon[v] + ' ')
    return t.strip()


class Indice:
    def __init__(self, docs, canon):
        self.canon = canon
        self.tok = {k: [w for w in aplicar(d, canon).split() if w not in STOP and len(w) > 1] for k, d in docs.items()}
        self.df = Counter(w for ws in self.tok.values() for w in set(ws)); self.N = len(docs)
        self.vec = {k: self._tfidf(ws) for k, ws in self.tok.items()}
        self.tri = {k: self._tri(' '.join(ws)) for k, ws in self.tok.items()}

    def _tfidf(self, ws):
        tf = Counter(ws)
        v = {w: c * math.log((self.N + 1) / (self.df.get(w, 0) + 1)) for w, c in tf.items()}
        n = math.sqrt(sum(x * x for x in v.values())) or 1
        return {w: x / n for w, x in v.items()}

    @staticmethod
    def _tri(s):
        s = f'  {s} '; c = Counter(s[i:i + 3] for i in range(len(s) - 2))
        n = math.sqrt(sum(x * x for x in c.values())) or 1
        return {g: x / n for g, x in c.items()}

    @staticmethod
    def _cos(a, b):
        if len(a) > len(b):
            a, b = b, a
        return sum(x * b.get(w, 0) for w, x in a.items())

    def sim_vec(self, va, ta, k):
        return 0.85 * self._cos(va, self.vec[k]) + 0.15 * self._cos(ta, self.tri[k])

    def consulta(self, texto):
        ws = [w for w in aplicar(texto, self.canon).split() if w not in STOP and len(w) > 1]
        return self._tfidf(ws), self._tri(' '.join(ws))

    def parecidos(self, k_or_text, candidatos, top):
        if k_or_text in self.vec:
            va, ta = self.vec[k_or_text], self.tri[k_or_text]
        else:
            va, ta = self.consulta(k_or_text)
        res = [(self.sim_vec(va, ta, c), c) for c in candidatos if c != k_or_text]
        return sorted(res, reverse=True)[:top]


def leer_decisiones(path):
    if not path or not os.path.exists(path):
        return {}
    dec = {}
    for ln in open(path, encoding='utf-8'):
        m = re.match(r'\s*(\d+)\.\s+(.*)', ln)
        if m:
            dec[f'D{m.group(1)}'] = m.group(2).strip()
    return dec


def leer_excel(path, a):
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from _comun import abrir, columnas, col
    wb, ws = abrir(path); cols = columnas(ws)
    cid = col(cols, 'Id', 'N°', 'ID')
    cq = col(cols, *([a.consulta_col] if a.consulta_col else []), 'Consulta', 'Pregunta')
    cr = col(cols, *([a.respuesta_col] if a.respuesta_col else []), 'Respuesta para enviar')
    ce = col(cols, *([a.estado_col] if a.estado_col else []), 'Estado')
    filas = []
    for r in range(2, ws.max_row + 1):
        i = ws.cell(r, cid).value
        if i is not None:
            filas.append((i, str(ws.cell(r, cq).value or ''), str(ws.cell(r, cr).value or ''), ws.cell(r, ce).value))
    return filas


def corto(t, n=110):
    t = re.sub(r'\s+', ' ', str(t)); return t if len(t) <= n else t[:n] + '…'


def main():
    ap = argparse.ArgumentParser(); ap.add_argument('modo', choices=['grupos', 'responder', 'buscar', 'sinonimo'])
    ap.add_argument('archivo'); ap.add_argument('resto', nargs='*')
    ap.add_argument('--sinonimos', default='sinonimos.json'); ap.add_argument('--decisiones', default='decisiones.md')
    ap.add_argument('--top', type=int, default=3); ap.add_argument('--min', type=float, default=0.25)
    ap.add_argument('--estado-col'); ap.add_argument('--consulta-col'); ap.add_argument('--respuesta-col')
    a = ap.parse_args()

    if a.modo == 'sinonimo':
        if len(a.resto) < 2:
            sys.exit('Uso: similares.py sinonimo sinonimos.json "<canónico>" "<variante>" ...')
        data = json.load(open(a.archivo, encoding='utf-8')) if os.path.exists(a.archivo) else {'terminos': {}}
        t = data.setdefault('terminos', {}); k = a.resto[0]
        actuales = t.setdefault(k, [])
        for v in a.resto[1:]:
            if v not in actuales and v != k:
                actuales.append(v)
        json.dump(data, open(a.archivo, 'w', encoding='utf-8'), ensure_ascii=False, indent=2)
        print(f'ok: {k} = {actuales}'); return

    canon = cargar_sinonimos(a.sinonimos)
    print(f'(glosario: {len(set(canon.values()))} términos, {len(canon)} variantes)' if canon else '(sin glosario de sinónimos: solo normalización)')
    filas = leer_excel(a.archivo, a)
    Q = {i: q for i, q, _, _ in filas}; R = {i: r for i, _, r, _ in filas}; E = {i: e for i, _, _, e in filas}

    if a.modo == 'grupos':
        idx = Indice(Q, canon)
        for i in Q:
            res = [(s, j) for s, j in idx.parecidos(i, Q, a.top) if s >= a.min]
            if res:
                print(f'{i}: ' + '  '.join(f'{j}({s:.2f})' for s, j in res) + f'   | {corto(Q[i], 70)}')
        return

    dec = leer_decisiones(a.decisiones)
    ID = {f'C{i}': i for i in Q}
    docs = {f'C{i}': Q[i] + ' ' + R[i] for i in Q if E[i] == 'Respondida'}
    docs.update(dec)
    if a.modo == 'buscar':
        docs.update({f'C{i}': Q[i] + ' ' + R[i] for i in Q})
        idx = Indice(docs, canon); texto = ' '.join(a.resto); n = a.top if a.top > 3 else 8
        print('Consultas:')
        for s, k in idx.parecidos(texto, [k for k in docs if k in ID], n):
            print(f'  {ID[k]} [{E[ID[k]]}] ({s:.2f}): {corto(docs[k], 160)}')
        if dec:
            print('Decisiones:')
            for s, k in idx.parecidos(texto, list(dec), min(n, 5)):
                print(f'  {k[1:]} ({s:.2f}): {corto(dec[k], 160)}')
        return

    pend = {i: Q[i] for i in Q if E[i] != 'Respondida'}
    idx = Indice({**docs, **{f'P{i}': q for i, q in pend.items()}}, canon)
    resp_keys = [k for k in docs if k.startswith('C')]; dec_keys = list(dec)
    for i, q in pend.items():
        print(f'\n## {i} ({E[i]}): {corto(q, 150)}')
        for s, k in idx.parecidos(f'P{i}', resp_keys, a.top):
            if s >= a.min:
                print(f'   respondida {ID[k]} ({s:.2f}): {corto(R[ID[k]], 150)}')
        for s, k in idx.parecidos(f'P{i}', dec_keys, a.top):
            if s >= a.min:
                print(f'   decisión {k[1:]} ({s:.2f}): {corto(dec[k], 150)}')


if __name__ == '__main__':
    main()
