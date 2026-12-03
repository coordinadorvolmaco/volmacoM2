---
name: project-compras-edicion-masiva-oc
description: "v349: en Órdenes de compra se marcan varias OC y se cambia rubro y/o placa de todas a la vez; cómo lo aplica"
metadata:
  node_type: memory
  type: project
  originSessionId: afd3a0b6-51ff-40e1-b55d-feb2e6438fe2
  modified: 2026-12-03T16:56:49.742Z
---

v349 (compras_mejoras.js ?v=2): la lista de Órdenes de Compra tiene casilla por fila (y «marcar todas las que se ven»); al marcar aparece una barra con «✎ Cambiar rubro / placa». La ventana ofrece rubro (RUBROS_COMPRA + los que ya existan) y placa (`_allPlacas`) con «No cambiar» / «Quitar»; se aplica a TODOS los ítems de cada OC, recalcula `oc.placas` y `oc.rubro`, sincroniza con `_syncOCInmediato` y, si la OC ya tenía gasto cargado, lo regenera con `_ocCargarGasto` (igual que al editarla una por una). Las OC de destino Inventario se omiten (no llevan placa ni rubro). Solo cuentan las marcadas que están visibles tras filtrar.

**Why:** el usuario necesitaba corregir rubro/placa de muchas OC sin abrirlas una por una.
**How to apply:** es la lista de Órdenes de Compra (no la de Solicitudes de compra). Si se pide lo mismo para solicitudes (SC) hay que hacerlo aparte. Sin cambios en PHP.

v350 (app.js ?v=322, compras_mejoras.js ?v=3): el RUBRO ahora es obligatorio en OC operativas (OC directa, OC desde solicitud y editar OC; Inventario exento). Causa: antes 'Sin rubro' pasaba y el gasto asumía Mantenimiento/Operación. En la lista de OC: filtro '(Sin rubro)' y tarjeta 'Sin rubro' para hallar las viejas y corregirlas con la edición masiva. La placa NO se volvió obligatoria (el usuario pidió solo el rubro).
