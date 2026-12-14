# Lecciones de una licitación real (montaje eléctrico en minería, 2026)

## Método
- ✅ Agrupar duplicados redujo de 69 a 29 los pendientes antes de pedir un solo dato: muchas "pendientes" ya estaban respondidas en otra consulta (ej.: la fecha de la PEM estaba en la respuesta sobre mantenciones de planta).
- ✅ Cerrar con "se informará en la KOM" todo lo que no afecta el precio liberó muchas preguntas.
- ✅ Presentar propuestas concretas (no preguntas abiertas) acelera: el usuario responde "ok" o corrige en una línea.
- ✅ Registrar cada decisión antes de aplicarla permitió rehacer la cascada sin perder nada cuando el usuario cambió de opinión.
- 🔁 Tener varias columnas de respuesta en el Excel confundió al usuario ("¿cuál de todas?"). Desde el inicio: una sola columna "Respuesta para enviar".
- 🔁 La numeración del usuario a veces no calza con la tuya (respondió 5 puntos a 5 preguntas, pero dos de sus puntos hablaban del mismo tema y uno quedó sin responder). Aplica lo claro y pregunta lo dudoso.

- 🔁 El modelo no reconoció algunas preguntas iguales escritas con otras palabras (sinónimos del dominio), ni al agrupar ni al responder. Prueba con las 196 consultas: comparar solo por parecido de letras (fuzzy) encontró la pareja correcta en el top-3 en 69 %; con normalización y palabras clave ponderadas (TF-IDF), 91 %; con el glosario, 92 %. Por eso existen `similares.py` y `sinonimos.json`: sugieren candidatos y el modelo confirma.

## Contenido
- 🔁 Las BBTT traían datos técnicos errados (sección de cable 500 MCM / 5 kV cuando era 350 MCM / 8 kV; cantidades cuya suma de desglose no cuadraba con el total). Pregunta al usuario por los datos críticos y pide la ficha técnica.
- 🔁 El ECO original tenía subtotales que omitían ítems y dos partidas con el mismo número. Revisa las fórmulas del ECO al empezar.
- 🔁 Un anexo (requerimientos de PEM) definía las etapas distinto a lo que el usuario quería: la circular debe declarar qué manda.
- 🔁 "Apoyo técnico" en las BBTT era ambiguo: se aclaró como "responsabilidad del contratista".
- ⚠️ La carpeta de planos que mandó un colega traía 11 planos ANULADOS, una estimación de inversión (confidencial), actas, curva de avance, bases antiguas y un plano de otro proyecto. Audita siempre antes de adjuntar.
- ⚠️ El timbre ANULADO puede estar solo en el cuadro de revisiones de un documento de 22 páginas (no en la portada): una revisión a ojo lo dejó pasar y se adjuntó como vigente. Por eso `auditar_documentos.py` busca en el texto completo; córrelo también sobre `adjuntos/` justo antes de publicar.
- ⚠️ Un colega respondió mirando el ECO original ("ese ítem no existe") porque no tenía el modificado: manda siempre el ECO modificado con todas las modificaciones.
- ⚠️ Un colega contradijo una decisión del usuario (quién suministra el cable del HVAC): se mostró el conflicto y el usuario eligió. Nunca resuelvas solo un conflicto con una decisión ya registrada.
- ⚠️ Respuestas que prometen adjuntos: llevar la lista en la circular y recordar al usuario al publicar.

## Herramientas
- PermissionError al guardar = archivo abierto en Excel/Word. Pedir que lo cierre.
- Consola Windows cp1252 rompe con ², ≥, →: `PYTHONIOENCODING=utf-8`.
- openpyxl no desplaza fórmulas al insertar filas: usar `eco_insertar_fila.py`.
- Para ver el Word como lo verá el usuario: convertirlo a PDF con Word por COM (`SaveAs(..., 17)`) y leerlo.
- Modelos: lectura y extracción de PDFs con Sonnet/Haiku; síntesis, propuestas y decisiones con Opus.
