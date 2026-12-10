---
name: project-volmaco-terceros-v3-panorama
description: "App Apps Script de prueba (terceros v3 + informe + Panorama nacional por zona), URL, clave, cómo se despliega y qué falta"
metadata:
  node_type: memory
  type: project
  originSessionId: e97d5adf-0142-4b48-8128-173309b5dcc2
  modified: 2026-10-24T16:28:21.492Z
---

Proyecto Apps Script "Registro de viajes terceros v2 (PRUEBA)" en la cuenta operacionesvolmaco@gmail.com, id `17NstpYRNRA0kD26dvPa7xku1DncyMMim9VX4KfwdVRDt5NiuS9aHf3ny`. Web app URL base `https://script.google.com/macros/s/AKfycbyPjp5R7YjUm1MEfVFTvfMw1unehtLPb8gJy9pyDsp8V2Y4Y0KDrP4hjb2jpJWpIaZO/exec`.
Rutas: `?placa=XXX123` (conductor, sin cédula, viaje extra = estado Adicional), `?informe=<CLAVE>` (ayer/hoy/mañana por obra y placa), `?panorama=<CLAVE>` (nacional por zona: viajes propios+Marmato+terceros, tanqueo, horómetro), `?exportar=<CLAVE>&fecha=` (JSON para llevar al Excel). Clave del informe: ver `verClave()` en el editor (valor actual 6ec9be3146924cef).
Código fuente local en `Documents\PAGINA\script_terceros_v2\` (Codigo.gs, Datos.gs, Panorama.gs, *.src.html con `__LOGO__`).

**Why:** el usuario (coordinador de operaciones y programación) quiere un panorama nacional y que todo viaje quede registrado y vinculado a la programación del Excel BSDT.
**How to apply:** pegar cambios en el editor con `monaco.editor.getModels()[i].setValue()` desde la pestaña del navegador; crear archivos nuevos con "+" (el nombre se escribe en el 2.º intento); desplegar = Implementar > Administrar > lápiz > Nueva versión (misma URL). Zona de obra sale de `ZONAS` en Panorama.gs; "Ebegico" (typo de Ébéjico) aún cae en Sin zona. La programación del día se carga a la hoja con `scratch_export_programacion_dia.ps1`; es manual por ahora. Ver [[project-volmaco-despacho-diario]].

**Actualización 28/10/2026 (automatización + modificar viajes):**
- Scripts en `script_terceros_v2\`: `sincronizar_programacion.ps1` (Excel→hoja Google vía doPost, solo terceros, hoy+mañana; excluye proveedor "VOLMACO"), `cerrar_dia.ps1` (hoja→Excel: solo agrega viajes Adicional, sin duplicar), `aplicar_modificaciones.ps1` (lleva al Excel los cambios hechos en el informe; si el Excel está abierto deja pendientes y la sync NO envía), `registrar_tareas.ps1`, `config_sync.json` (URL+clave, fuera de git). Se ejecutan con `powershell -NoProfile -ExecutionPolicy Bypass -File ...`.
- Tareas de Windows creadas (empiezan 28/10): "Volmaco - Programacion a hoja de Google" (6,13,18,21 h), "Cierre del dia al Excel" (19:30, 23:00), "Cierre de ayer al Excel" (6:30). La tarea extra cada 20 min "Aplicar modificaciones" NO se creó (el clasificador la bloqueó); opcional, el usuario puede correr registrar_tareas.ps1.
- Informe (?informe=CLAVE) ahora tiene Modificar / Anular (doble toque, confirm() no funciona en el iframe de Apps Script) / + Agregar viaje para hoy y mañana; cambios van a hoja MODIFICACIONES (Pendiente→Aplicada). Despliegue actual: versión 7.
- Trampas: ConvertTo-Json de PS 5.1 envuelve arrays anidados ({value,Count}) → armar JSON a mano; en el editor Apps Script `Codigo.gs` es el modelo 0 pero también contiene 'Informe de operacion': buscar el modelo .html antes de setValue.

## Actualización 29/10/2026 (v8)
- Formulario del conductor: obra/material/descargue son campos con búsqueda (combo propio, sin tildes; exige un valor de la lista). El `<datalist>` y los `<select>` ya no se usan.
- Conductor puede ELIMINAR viajes registrados HOY (doble toque). `eliminarViaje` mueve la fila a la hoja VIAJES_ELIMINADOS (no se pierde; la foto de Drive queda). Si era programado vuelve a Pendiente.
- **Why/cuidado:** si el viaje era "Adicional" y `cerrar_dia.ps1` ya lo pasó al Excel (19:30/23:00), borrarlo en la app NO lo quita del Excel: borrar la fila a mano.
- Fuente local: `index.src.html` → `gen_index.js` genera `index.html` (logo). Editor: parchear con Monaco como antes (modelo 1 = index.html, 0 = Codigo.gs).
- v9 (29/10): placa NUEVA (no está en CATALOGO) ya no se bloquea: el conductor la registra una vez (empresa, conductor, celular) → hoja PLACAS_NUEVAS (estado 'Por revisar'); sus viajes quedan "Adicional" con Observaciones "PLACA NUEVA (por revisar)". `cerrar_dia.ps1` avisa que hay que agregarla a la tabla Vehiculos del Excel (PROVEEDOR sale AHH hasta entonces). Cualquier volquetero puede registrar viajes.
- v10 (29/10): formulario del conductor SIMPLIFICADO — ya no ve la programación; un solo formulario (obra, material, cargue opcional, descargue, recibo, foto, cubo) + "Mis viajes de hoy" (con Eliminar) + "Días anteriores" (7 días). El servidor empareja el viaje con la programación del día (obra+material, prefiere mismo descargue) → "Confirmado"; si no, "Adicional". Diseño azul (marca del logo), todo centrado.
- v10: GUARDA SIEMPRE (pedido del usuario): obra/material pueden escribirse libres; recibo, foto, cargue y descargue son opcionales. Lo raro queda en Observaciones: SIN FOTO, SIN NUMERO DE RECIBO, FUERA DE LISTA, CUBO NO VALIDO, FOTO NO SUBIDA, PLACA NUEVA. Único rechazo que se mantiene: recibo repetido (evita doble toque).
