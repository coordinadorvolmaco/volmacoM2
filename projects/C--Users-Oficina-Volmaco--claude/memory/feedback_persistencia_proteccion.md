---
name: feedback-persistencia-proteccion
description: Confirmación de que ediciones manuales no son sobreescritas por imports ni recargas — arquitectura js_id verificada
metadata: 
  node_type: memory
  type: feedback
  originSessionId: 1e9a7607-8bfb-402a-93d8-701fc17ca269
  modified: 2026-10-03T14:37:58.933Z
---

El usuario preguntó explícitamente si los datos que edita manualmente pueden ser sobreescritos por importaciones Excel o recargas de página. La respuesta es NO — el sistema está protegido:

**NOTA (v248, 2026-10-03):** el mecanismo de abajo fue ampliado: ahora los borrados son permanentes por *tombstones* en el servidor y los pendientes viajan en una cola persistente — ver [[project-volmaco-fleet-sync-v248]]. Lo que sigue describe la protección original por js_id.

**Por qué:**
- Cada registro (facturación, gastos, disponibilidad) tiene un `js_id` único generado con `Date.now() + random` en el momento de creación
- MySQL usa `ON DUPLICATE KEY UPDATE` sobre `js_id` — solo el mismo registro se actualiza, nunca uno ajeno
- `syncTodo` NO envía registros de facturación ni gastos (solo metadatos de batches)
- Los imports crean nuevos `js_id` → INSERT, no UPDATE sobre existentes
- Al recargar, `init.php` lee de MySQL — devuelve el dato modificado, no el original

**Why:** El usuario preguntó esto con énfasis — quiere la garantía de que sus ediciones manuales sobreviven. Verificado en sync.php y api.js.

**How to apply:** Si el usuario vuelve a preguntar sobre persistencia o sobreescritura de datos, confirmar directamente que el sistema está protegido por js_id únicos. No re-analizar el código — ya está verificado.
