---
name: feedback-volmaco-asignacion-balanceada
description: "Al sugerir placas para viajes a Sahara/Gravas, repartir de forma balanceada usando el histórico — no siempre las mismas 2-3 placas más usadas"
metadata: 
  node_type: memory
  type: feedback
  originSessionId: e97d5adf-0142-4b48-8128-173309b5dcc2
  modified: 2026-09-22T01:11:20.651Z
---

El usuario pidió explícitamente (2026-09-21) que, al sugerir o elegir placas para viajes con cargue en Sahara o Gravas (las canteras "de Santa Fe de Antioquia", los viajes largos y bien pagos), la selección sea BALANCEADA entre toda la flota autorizada — no repetir siempre TAY157, SNO468, SOR250 (los históricamente más usados) mientras otras placas autorizadas casi no suben allá.

**Por qué:** son los viajes más rentables/largos, y sobrecargar siempre las mismas placas es injusto para los propietarios de las otras volquetas y desgasta más esos camiones específicos.

**Aclaración del usuario (2026-09-21, mismo día):** esto NO significa excluir a las placas más usadas (TAY157 con 161 viajes sigue recibiendo viajes normalmente). La idea es repartir EN EL TIEMPO: un día se le puede dar Santa Fe a una placa, y otro día esa misma placa se queda solo en Medellín (o incluso sin programar nada, libre) mientras le toca a otra. El balance se mide y se corrige semana a semana, no eliminando placas de la rotación.

**Cómo aplicarlo:**
- Antes de sugerir una placa para un viaje a Sahara/Gravas, consultar la hoja "BALANCE SEMANAL SF-MED" del archivo BSDT_PROGRAMACION2026.xlsx (ver [[project_volmaco_despacho_diario]]) — mirar cuántos viajes SF (Sahara/Gravas) ha tenido cada placa candidata en las últimas 1-2 semanas, y preferir la que lleva menos SF recientes, no la de menor total histórico acumulado.
- Es normal y esperado que una placa concentre varios viajes SF en una semana y ninguno la siguiente — eso es exactamente el balance funcionando, no un error.
- Si la hoja de balance no está actualizada (viajes registrados después de generarla), tenerlo en cuenta como aproximación, no como verdad absoluta — puede hacer falta regenerarla si ha pasado mucho tiempo (los scripts para regenerarla: `build_weekly_balance.js` + `scratch_build_weekly_sheet.ps1`, ver [[project_volmaco_despacho_diario]]).
- Esto no reemplaza restricciones explícitas del usuario (placas fijas por obra, exclusiones tipo "la SZR131 no la metas en Acento", regla de tierra-una-sola-obra) — el balance es el criterio de desempate cuando hay varias placas válidas y ninguna instrucción específica.
- El objetivo declarado por el usuario es reducir cuánto tengo que "pensar"/preguntar en cada solicitud: cuando el usuario no especifica placa, debo poder proponer una basada en este balance sin pedirle que decida cada vez.
