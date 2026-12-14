---
name: consultas-licitacion-mandante
description: "Responder, como mandante (dueño del proyecto), la ronda de consultas que hacen los contratistas u oferentes en una licitación: ordenar y agrupar preguntas repetidas, proponer respuestas basadas en las bases técnicas (BBTT), registrar las decisiones del mandante, pedir datos faltantes a colegas, y producir el Excel de respuestas para enviar, la circular aclaratoria en Word y el formulario económico (ECO) modificado. Úsala siempre que el usuario reciba un Excel o listado de consultas, preguntas o aclaraciones de oferentes, empresas contratistas o EECC sobre una licitación, bases técnicas, ECO, Anexo D o Ariba, aunque no diga 'skill' ni 'mandante': por ejemplo 'llegaron las preguntas de los contratistas', 'ayúdame a responder las consultas de la licitación', 'hay que sacar la circular aclaratoria', 'quedan consultas pendientes del mandante'. No es para preparar la oferta del lado del contratista."
---

# Consultas de licitación: respuestas del mandante

El usuario trabaja del lado del **mandante**. Los oferentes mandaron decenas o cientos de consultas sobre las bases de la licitación, y hay que devolverles respuestas claras, coherentes entre sí y publicables, normalmente con un plazo corto (antes del cierre de ofertas). Las respuestas cambian lo que los oferentes van a cotizar, así que una contradicción o un dato inventado se paga después en el contrato.

La idea central: **el usuario decide, Claude propone y ejecuta**. Claude lee todo, agrupa, propone respuestas y detecta contradicciones; el usuario aprueba o corrige; cada decisión queda escrita y se aplica en cascada a todos los entregables.

## Entregables

1. **Excel de respuestas para enviar**: copia limpia (Id, Consulta, Tipo, Respuesta, Estado), con fecha en el nombre.
2. **Circular aclaratoria** (Word, generada desde Markdown): resume lo que cambia en las bases. Plantilla en `references/plantilla-circular.md`.
3. **ECO / formulario económico modificado** (Excel), si las respuestas agregan, separan o redefinen partidas; con una hoja "Cambios" que registra cada ajuste y la decisión que lo origina.
4. **Adjuntos**: planos, fichas, fotos y anexos que las respuestas prometen entregar.

## Estructura de la carpeta del proyecto

Proponla al empezar (y crea los archivos de control si no existen):

```
<Proyecto>/
├── CLAUDE.md                 # contexto para retomar: estado, archivos vigentes, metodología, pendientes
├── decisiones.md             # fuente de verdad: decisiones del usuario numeradas, por ronda y fecha
├── sinonimos.json            # glosario de sinónimos del proyecto (parte de references/sinonimos-base.json)
├── <original de consultas>.xlsx   # NO modificar
├── BBTT/                     # bases originales, NO modificar
├── trabajo.xlsx              # Excel de trabajo (lo crea scripts/init_trabajo.py)
├── Circular Aclaratoria N1.md
├── adjuntos/                 # todo lo que se publica: circular .docx, ECO modificado, planos, fotos
├── scripts/                  # scripts de cada ronda (ronda_AAAAMMDD.json)
└── AAAAMMDD ... respuestas para enviar.xlsx
```

Si la carpeta no es un repositorio git, inicialízalo y haz commit tras cada ronda aplicada (los Excel son binarios, pero el historial de `decisiones.md` y de la circular .md vale oro).

## Flujo de trabajo

### 1. Ingesta (una vez)

- Crea el Excel de trabajo: `python scripts/init_trabajo.py <original.xlsx> trabajo.xlsx`. Agrega las columnas de control (Tema, Grupo, Id madre, Estado, Respuesta para enviar, Cambio, Nota interna). **"Respuesta para enviar" es la única columna de respuesta que vale**; si el original ya trae respuestas tentativas, quedan como referencia en sus columnas originales. Esto evita la confusión de tener varias columnas de respuesta (el usuario se perdió con eso).
- Extrae el texto de las BBTT y anexos (PyMuPDF / python-docx). Si son muchos documentos, delega la lectura a un agente barato (Sonnet/Haiku) y pídele: glosario de términos, alcance por partida, quién suministra qué, y **ambigüedades y contradicciones** entre documentos. Guarda el resultado en `glosario-bbtt.md`.
- **Glosario de sinónimos:** copia `references/sinonimos-base.json` a `<Proyecto>/sinonimos.json` y agrégale los términos propios de estas bases: siglas, nombres comerciales de equipos, tags y la forma en que cada documento nombra lo mismo (ej.: "EPC" = escalerilla; un nombre comercial de celda = celda MT; "periferia de la sala" = losa exterior). El modelo entiende sinónimos generales, pero en 200 consultas leídas por tandas se le escapan los del dominio. El glosario lo vuelve sistemático.
- Clasifica las consultas por tema y agrupa las repetidas (Grupo + Id madre). Suelen ser muchas: tres oferentes preguntan lo mismo con otras palabras. Una respuesta homologada por grupo garantiza coherencia. **Parte de los candidatos de `python scripts/similares.py grupos trabajo.xlsx`**: normaliza, aplica el glosario y entrega para cada consulta las 3 más parecidas. Son candidatos, no grupos: confírmalos leyendo (en la prueba con 196 consultas, la pareja correcta quedó entre las 3 primeras en ~9 de cada 10 casos, así que también revisa las que no tienen candidatos).

### 2. Propuesta de respuestas

Para cada grupo, propone una respuesta si las BBTT, otra respuesta o una decisión ya la contestan. Antes de redactar, corre `python scripts/similares.py responder trabajo.xlsx --decisiones decisiones.md`: para cada pendiente muestra las respuestas y decisiones más parecidas, para reutilizar la respuesta homologada y no contradecir lo ya decidido. Para un tema puntual: `similares.py buscar trabajo.xlsx "texto"`. Cita la fuente (§ de las BBTT, consulta relacionada). Lee `references/redaccion-respuestas.md` antes de redactar: tiene el tono, las frases estándar y la regla de qué se puede cerrar con "se informará en la KOM" y qué debe quedar pendiente.

Presenta al usuario lo que necesita decisión **agrupado y numerado**, con los Id entre paréntesis y, cuando puedas, una propuesta concreta para que responda "ok" o corrija. El usuario suele contestar en bloque ("1 ok, 2 no, la apertura es una ventana…", "P30: …", "61 pásala a respondida"): los números que da pueden ser tu numeración o el **Id de la consulta** (no la fila de Excel; fila = Id + 1). Si una respuesta del usuario es ambigua (por ejemplo, la numeración no calza con tus preguntas), aplica lo inequívoco y pregunta solo lo dudoso.

### 3. Registrar y aplicar en cascada

Cada respuesta del usuario se escribe **primero** en `decisiones.md` (nueva ronda con fecha, numeración correlativa, la fuente si viene de un colega) y recién después se aplica. Si el usuario aclara que dos términos son lo mismo ("la apertura es una ventana", "ese tablero es el de la correa"), agrégalo al glosario: `python scripts/similares.py sinonimo sinonimos.json "apertura" "ventana"`. Las decisiones mandan sobre las BBTT y sobre respuestas anteriores; si una decisión nueva contradice otra, anótalo ("corrige la decisión 48") y busca en todas las respuestas el texto afectado.

Aplica cada ronda con un archivo JSON y `scripts/aplicar_ronda.py` (ver formato en el script). El script verifica con `assert` que el texto viejo exista antes de reemplazar: el usuario edita a mano los archivos y un reemplazo ciego rompería su trabajo. Luego, en orden:

1. Excel de trabajo (respuesta, estado, columna Cambio citando la decisión).
2. ECO modificado (descripción de partidas + fila en hoja "Cambios"). Para insertar filas usa `scripts/eco_insertar_fila.py`: openpyxl no desplaza fórmulas, combinadas ni referencias de otras hojas.
3. Circular `.md` → Word con `scripts/md2docx.py`.
4. Copia para enviar con `scripts/generar_envio.py`.
5. Informa el conteo (respondidas / pendientes) y lo que sigue abierto.

Antes de escribir un Excel o Word: respaldo en el scratchpad, y verifica que no esté abierto (existe `~$archivo`); si está abierto, pide al usuario que lo cierre en vez de reintentar.

### 4. Pendientes y ayuda de colegas

Lo que el usuario no sabe se lo pregunta a colegas (ingenieros del proyecto, comercial, HSE). Genera:
- La lista de pendientes agrupada por tema, con Id y qué falta exactamente (`python scripts/estado.py trabajo.xlsx`).
- Un correo listo para pegar (plantilla en `references/plantilla-correo.md`), con preguntas que se puedan contestar directo e incluyendo tus propuestas para que solo confirmen. No lo envíes: es un borrador.

Cuando lleguen las respuestas (documento, correo `.msg`, carpeta con planos):
- Lee el `.msg` con `extract_msg` y el `.docx` con python-docx; extrae las imágenes del docx (suelen ser fotos útiles como adjuntos).
- **Cruza cada dato con `decisiones.md`** y muestra los conflictos al usuario antes de aplicar (ej.: el colega dice que el material lo pone el mandante y el usuario había decidido lo contrario). El usuario elige.
- Los colegas a veces miran el formulario original y no el modificado ("ese ítem no existe"): detecta ese malentendido.
- Audita los documentos recibidos con `python scripts/auditar_documentos.py <carpeta>`: marca planos **ANULADOS** (no se adjuntan; se piden los de reemplazo), duplicados y documentos que **no deben salir** (estimaciones de inversión, presupuestos internos, actas, curvas de avance, bases antiguas, documentos de otro proyecto). Propón la lista de adjuntos y la lista de lo que falta pedir.

### 5. Cierre

Checklist antes de que el usuario publique:
- Sin "[COMPLETAR]" en circular, ECO (incluida la hoja Cambios) ni respuestas; sin "Pendiente" salvo lo acordado.
- Cada adjunto que una respuesta promete está en `adjuntos/` y en la lista de la circular; ningún plano anulado ni documento confidencial.
- La circular lista el ECO modificado como reemplazo del formulario original.
- Promesas a futuro ("se entregará en una circular posterior") anotadas como pendientes en CLAUDE.md.
- Di qué validaste solo por programa y qué conviene abrir y mirar (Word, Excel).

Actualiza `CLAUDE.md` del proyecto (estado, conteo, pendientes, archivos vigentes vs. históricos) al final de cada sesión, para retomar sin diferencias.

## Lecciones que vale la pena recordar

Lee `references/lecciones.md` al empezar: son errores reales de una licitación anterior (cantidades mal en las BBTT, ECO con subtotales que omitían ítems, documentos anulados en la carpeta de planos, etc.) y cómo se detectaron.

## Scripts

Todos usan Python con `openpyxl`, `python-docx` y `pymupdf`; ejecútalos con `PYTHONIOENCODING=utf-8` en Windows. Copia los que uses a `<Proyecto>/scripts/` para que el proyecto quede autocontenido.

| Script | Para qué |
|---|---|
| `init_trabajo.py` | Crea el Excel de trabajo con columnas de control y hojas Pendientes y Grupos. |
| `estado.py` | Conteo por estado y lista de pendientes por tema. |
| `aplicar_ronda.py` | Aplica una ronda (JSON) al Excel de trabajo, con verificación de texto viejo. |
| `generar_envio.py` | Genera la copia limpia "AAAAMMDD … respuestas para enviar.xlsx". |
| `md2docx.py` | Circular Markdown → Word (tablas, viñetas, negritas, [COMPLETAR] en amarillo, pie con número de página). |
| `eco_insertar_fila.py` | Inserta una fila en una hoja del ECO desplazando fórmulas, referencias externas, combinadas y altos. |
| `similares.py` | Consultas parecidas aunque usen otras palabras: `grupos` (repetidas), `responder` (respuestas y decisiones parecidas a cada pendiente), `buscar` (un tema), `sinonimo` (ampliar el glosario). |
| `auditar_documentos.py` | Lista PDFs con título, páginas, timbre ANULADO y señales de documento interno o confidencial. |
