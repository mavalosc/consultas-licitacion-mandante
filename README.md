# consultas-licitacion-mandante

Skill de Claude Code para responder, **como mandante**, las consultas que hacen los oferentes en una licitación (obras, montaje, servicios), y producir los entregables:

- Excel de respuestas para enviar a los oferentes.
- Circular aclaratoria en Word (desde Markdown).
- Formulario económico (ECO) modificado, con registro de cambios.
- Lista de adjuntos auditada (sin planos anulados ni documentos internos).

## Método

El usuario decide; Claude propone y ejecuta. Claude agrupa las consultas repetidas (con ayuda de un glosario de sinónimos y búsqueda por similitud), propone respuestas citando las bases, registra cada decisión en `decisiones.md` y la aplica en cascada a todos los entregables.

## Instalación

Copiar la carpeta a `~/.claude/skills/consultas-licitacion-mandante/`. Requiere Python 3 con `openpyxl`, `python-docx` y `pymupdf`.

## Contenido

- `SKILL.md`: flujo de trabajo.
- `references/`: redacción de respuestas, plantillas de circular y correo, glosario base de sinónimos, lecciones aprendidas.
- `scripts/`: `init_trabajo.py`, `estado.py`, `aplicar_ronda.py`, `generar_envio.py`, `md2docx.py`, `eco_insertar_fila.py`, `auditar_documentos.py`, `similares.py`.

Nació de una licitación real de obras previas y puesta en marcha de equipos eléctricos en minería (2026).

## Licencia

[MIT](LICENSE). Se entrega «tal cual», sin garantía: las respuestas que se publiquen a los oferentes son responsabilidad de quien las revisa y aprueba.
