---
name: feedback-placa-tierra-una-obra
description: "Una placa asignada a \"tierra\" (botada/movimiento de tierra) en una obra debe quedarse en ESA obra todo el día — no se reparte entre obras el mismo día"
metadata: 
  node_type: memory
  type: feedback
  originSessionId: e97d5adf-0142-4b48-8128-173309b5dcc2
  modified: 2026-09-22T00:50:45.275Z
---

Cuando el usuario asigna una volqueta a mover TIERRA en una obra (Acento, Villa Vento, Río Recreo, etc.), esa placa se queda dedicada a esa obra todo el día — puede hacer 2, 3 o 4 viajes de tierra ahí, pero no se reparte tierra entre dos obras distintas el mismo día.

**Por qué:** El usuario lo corrigió explícitamente (sesión 2026-09-21) después de que yo había asignado la misma placa (TGA102, STA530) a tierra en Acento Y en Villa Vento el mismo día — eso rompe el flujo real de despacho, porque la volqueta física no puede estar picando tierra en dos sitios distintos.

**Cómo aplicarlo:**
- Si el usuario pide N volquetas para "botada de tierra" en una obra, cada placa asignada queda reservada solo para esa obra en tierra ese día — no reutilizar esa placa para tierra en otra obra el mismo día.
- Esto NO aplica igual a viajes de material específico (arena, triturado, base granular) — esos sí pueden ser entregas puntuales de una placa en distintas obras el mismo día (es una entrega, no una faena de excavación continua).
- Si detecto que ya asigné una placa a tierra en dos obras el mismo día, debo avisar y corregir antes de que el usuario lo note.
- Ver [[project_volmaco_flujo_multiplaca]] para el flujo general de registro.
