---
name: feedback-volmaco-reconciliacion-diaria
description: "El usuario envía al final (o durante) el día lo que los operadores realmente hicieron — hay que reconciliar contra lo programado, no solo registrar de cero"
metadata: 
  node_type: memory
  type: feedback
  originSessionId: e97d5adf-0142-4b48-8128-173309b5dcc2
  modified: 2026-09-22T01:06:55.509Z
---

A partir del 2026-09-21, además de registrar las solicitudes de viajes que llegan de los clientes/obras (ver [[project_volmaco_despacho_diario]]), el usuario también va a enviar — durante el día o al finalizar — los reportes reales de los operadores/conductores: qué viajes de tierra (u otro material) hicieron de más, o cuáles de los programados NO alcanzaron a hacer.

**Por qué:** lo que se programa en la mañana es un plan, no lo que termina pasando. Un carro programado puede no completar sus viajes, o un operador puede reportar viajes adicionales no planeados.

**Cómo aplicarlo:**
- Cuando el usuario mande un "listado" o "detalle" de lo que hizo cada placa en el día, compararlo contra lo que ya está registrado en Tabla6 para esa fecha/placa/obra.
- Si el operador hizo MÁS viajes de los programados: agregar filas nuevas (mismo patrón de siempre: buscar convención histórica de la obra, escribir vía PowerShell/COM).
- Si el operador hizo MENOS (no completó lo programado): preguntar o ajustar/eliminar la fila sobrante según lo que el usuario indique — no asumir que "no reportado" significa "no se hizo" sin confirmar, salvo que el usuario lo diga explícitamente.
- Este proceso es continuo y repetido cada día — no es una tarea de una sola vez.
