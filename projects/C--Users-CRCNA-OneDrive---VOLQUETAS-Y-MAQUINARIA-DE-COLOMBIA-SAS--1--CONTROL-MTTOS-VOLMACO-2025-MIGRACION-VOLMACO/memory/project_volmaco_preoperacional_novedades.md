---
name: project-volmaco-preoperacional-novedades
description: "Análisis diario de novedades del preoperacional — fuente (Google Sheet pública), columnas, formato y panel diario"
metadata:
  node_type: memory
  type: project
  originSessionId: 0c3ec59e-e93f-460d-849c-6cb3ff48416c
  modified: 2026-11-26T12:53:47.040Z
---

El usuario pide a diario "lo de hoy": novedades escritas del preoperacional por placa.

- Fuente: Google Sheet pública del formulario PREOPERACIONAL, id `1x2Glj7TV8qS90OXdJefHEEJjjoshFG61uY1DzL9Gp4c`, descargar con `.../export?format=csv` (Invoke-WebRequest + Import-Csv UTF8; no hay Python ni Node en este PC).
- Columnas clave: `Fecha del preoperacional` (dd/MM/yyyy), `Fecha y hora de envío`, `Placa`, `Nombre del conductor`, `Kilometraje`, `Horómetro`, `Novedades / fallas encontradas`.
- Excluir como "sin novedad": NA, N.A, N A, No, Ninguna, Sin novedad, Bueno.
- Formato texto: `PLACA - NOVEDAD EN MAYÚSCULAS (km · h)`, más lista de placas sin novedad y pendientes.
- Panel visual: un artifact NUEVO por día (`novedades_preoperacional_AAAA-MM-DD.html` en la carpeta del proyecto, copiado del día anterior cambiando DATA/OK/KM y contadores). Incluye km y horas; marcar "revisar horómetro" cuando el valor es absurdo (ej. WOM605 128.592, THX959 horómetro = km). "Actualiza" = releer la hoja y republicar el mismo enlace del día.

**Why:** el usuario lo pide todos los días y prefiere visual. **How to apply:** seguir este flujo sin volver a buscar la fuente. Ver [[feedback-volmaco-paneles-diarios]].
