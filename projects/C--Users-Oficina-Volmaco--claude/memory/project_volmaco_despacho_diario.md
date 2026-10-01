---
name: project-volmaco-despacho-diario
description: "Flujo diario de registro de viajes en BSDT_PROGRAMACION2026.xlsx — archivo local, método de escritura, nueva hoja de balance Sahara/Gravas, clasificación de flota"
metadata: 
  node_type: memory
  type: project
  originSessionId: e97d5adf-0142-4b48-8128-173309b5dcc2
  modified: 2026-09-23T21:32:37.379Z
---

Desde el 2026-09-21 el usuario (recepcionfacturas@volmaco.com, coordina despachos de volquetas) pasa por chat las solicitudes de viajes tal como se las envían los clientes/obras, y yo las registro directamente en la base de datos compartida.

**Archivo de trabajo:** `C:\Users\Oficina Volmaco\Documents\PAGINA\PROGRAMACION DIARIA\BSDT_PROGRAMACION2026.xlsx` (copia local, NO OneDrive — el usuario copia manualmente al OneDrive real cuando quiere). Hoja "PROGRAMACION", tabla "Tabla6". Columnas: FECHA SOLICITUD, CLIENTE, nit(fórmula XLOOKUP), PROYECTO, ENCARGADO, CONTACTO, PROVEEDOR(fórmula VLOOKUP por placa), PLACA, FECHA EJECUCION, TIPO SERVICIO, CARGUE, DESCARGUE, MATERIAL.

**Método de escritura ÚNICO seguro:** PowerShell + COM de Excel (`New-Object -ComObject Excel.Application`), nunca exceljs/Node para escribir (exceljs corrompió el archivo una vez). Antes de CUALQUIER escritura: `Get-Process -Name EXCEL` y confirmar que el archivo no está abierto en la ventana del usuario (si lo está, pedirle que lo cierre o cerrarlo yo). Ver flujo completo de altas/bajas/swaps de filas ya probado en esta sesión (bulk array para filas nuevas, edición directa de celda por índice de ListRow para swaps/deletes, buscando primero el índice exacto en un escaneo acotado antes de escribir).

**Lookup histórico antes de registrar:** para cada obra nueva o desconocida, buscar en PROGRAMACION las entradas anteriores de ese PROYECTO para copiar CLIENTE/ENCARGADO/CONTACTO/CARGUE/DESCARGUE/MATERIAL exactos, en vez de inventar texto nuevo. Mismo criterio para materiales poco comunes (ej. "INTERNOS" ya tiene convención propia: cargue=descargue=la misma obra).

## Hoja "BALANCE SAHARA-GRAVAS" (creada 2026-09-21)

Nueva hoja dentro del mismo libro, generada con `build_balance_analysis.js` (lectura exceljs, solo lectura) + `scratch_build_balance_sheet.ps1` (escritura COM). Cuenta, por PLACA y por mes (columnas YYYY-MM), cuántos viajes tuvieron CARGUE = SAHARA o GRAVAS (las dos canteras "de Santa Fe de Antioquia", los viajes largos/buenos según el usuario). Ordenada por TOTAL descendente.

**Por qué existe:** el usuario pidió explícitamente (2026-09-21) que la asignación de placas para viajes a Sahara/Gravas sea BALANCEADA — ni sobrecargar TAY157/SNO468/SOR250 (los más usados históricamente, ~120-160 viajes) ni dejar sin viajes a placas como TGA102, EXU606, TJZ668, SNQ221 (histórico bajo, <30 viajes). Ver [[feedback_volmaco_asignacion_balanceada]].

**Cómo regenerarla:** volver a correr ambos scripts cuando se necesite una foto actualizada (no se recalcula sola, es una hoja estática al momento de generarla).

## Hoja "BALANCE SEMANAL SF-MED" (creada 2026-09-21, misma sesión)

Segunda hoja, más granular: por PLACA, muestra SF_TOTAL/MED_TOTAL/TOTAL histórico y luego, semana a semana (lunes de inicio, columnas "[fecha] SF" / "[fecha] MED"), cuántos viajes tuvo esa placa a Santa Fe de Antioquia (Sahara/Gravas) vs Medellín (todo lo demás: Cóndor, Acento, Santa Rita, Agregados del Norte, etc). Generada con `build_weekly_balance.js` (lectura) + `scratch_build_weekly_sheet.ps1` (escritura COM). 104 placas, 28 semanas (marzo-septiembre 2026) al momento de crearla.

**Aclaración clave del usuario:** el balance se mide semana a semana, no es "excluir" a las placas más usadas — ver [[feedback_volmaco_asignacion_balanceada]].

## Clasificación de flota: sencillas vs dobletroque

Según el PDF de entrega de turno (CONDICIONES.pdf, coordinadora Claudia Yaneth Sanchez Vallejo, 2026-09-04) y el histórico de TIPO SERVICIO:
- **Sencillas (tipo SM) confirmadas en el PDF:** JYM506, AEB707, INA140, LKH889. Usadas para paleros y para material que explícitamente requiere volqueta sencilla.
- **Doble-troque (tipo TP):** el resto de la flota, norma para tierra, arena, triturado.
- Regla del usuario (2026-09-21): si un viaje de base granular lo hace un camión TP (no sencilla), ESE camión también puede hacer tierra ese mismo día — pero solo los TP, nunca los sencillos.

**Corrección importante (2026-09-22):** el TIPO (SM/TP) del histórico NO es un atributo fijo por placa, es una decisión por viaje/obra que el usuario da caso a caso. Ejemplo: Base Granular en ARISTA aparecía en el histórico casi siempre como SM, pero el usuario pidió explícitamente que hoy fuera TP (dobletroque) para esa obra — no asumir el tipo solo por precedente histórico cuando el usuario no lo ha confirmado para el día en curso; si hay ambigüedad, preguntar o esperar corrección en vez de fiarse ciegamente del patrón pasado.

Ver [[feedback_placa_tierra_una_obra]] y [[feedback_volmaco_reconciliacion_diaria]] para las reglas operativas relacionadas.

## Canteras por obra/material (correcciones específicas del usuario)

- **Regla general de canteras (confirmada y ampliada por el usuario, 2026-09-23):**
  - **Villa Vento y Murano** → Arena y Triturado se cargan en **SAHARA**.
  - **Acento y Turquesa** → Arena y Triturado se cargan en **GRAVAS** (esto amplía la corrección inicial del 22-sep, que solo hablaba de Arena Concreto en Turquesa — ahora aplica a Acento también, y a Triturado además de Arena, en ambas obras).
  - Los viajes vigentes (día actual y siguiente) se corrigen retroactivamente cuando se detecta que quedaron con Sahara por error; los registros históricos de reconciliación (16-21 sept) se dejan sin tocar.
  - Base Granular sigue con sus propias canteras ya establecidas por obra (Cóndor o Santa Rita), esta regla de Sahara/Gravas es solo para Arena y Triturado.
- Esto coincide con el PDF de entrega de turno (CONDICIONES.pdf) que decía "Acento – Turquesa: Cantera Gravas – suministro de arena y triturado" — en su momento se descartó ese dato del PDF a favor del patrón histórico (Sahara), pero el usuario ahora confirma que al menos para Turquesa+Arena Concreto el PDF tenía razón. Revisar si esto también aplica a Acento cuando surja la oportunidad de confirmar con el usuario.
