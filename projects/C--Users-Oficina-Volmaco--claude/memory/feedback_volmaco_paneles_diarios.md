---
name: feedback-volmaco-paneles-diarios
description: Cada día de programación se publica como un Artifact NUEVO y separado (no se sobreescribe el del día anterior) para que el usuario los vaya guardando/archivando
metadata: 
  node_type: memory
  type: feedback
  originSessionId: e97d5adf-0142-4b48-8128-173309b5dcc2
  modified: 2026-09-22T22:44:34.597Z
---

El usuario pidió (2026-09-22) una forma de ir guardando el panel visual de cada día, en vez de perder el histórico al actualizar.

**Cómo aplicarlo:**
- Cuando se construye el panel de un día que YA fue publicado antes en esta conversación, se republica sobre la misma URL (comportamiento normal de artifacts, para reflejar correcciones del mismo día).
- Cuando se pasa a un día NUEVO (ej. de hoy a mañana), se publica como artifact NUEVO con su propio archivo/ruta (ej. `panel_23sep.html`) y su propio título con la fecha (ej. "Despacho Volmaco 23 Sep") — nunca reutilizar la URL del día anterior.
- Esto deja cada día accesible por separado en la galería de artifacts del usuario (claude.ai/code/artifacts), formando un archivo histórico día a día.
- Mismo sistema de diseño/CSS que el panel original (dos vistas: por obra y por placa) para mantener consistencia visual entre días.

Ver [[project_volmaco_despacho_diario]] para el resto del flujo de registro.
