---
name: project-volmaco-fleet-sync-v248
description: "Arquitectura de guardado/borrado de Volmaco Fleet desde v248: tombstones en servidor, outbox + delta sync en cliente, migración automática, lib.php/lib_schema.php; reglas que no se deben romper"
metadata:
  node_type: memory
  type: project
  originSessionId: 1e9a7607-8bfb-402a-93d8-701fc17ca269
  modified: 2026-10-05T19:12:41.606Z
---

Auditoría total del 2026-10-01/03 (pedido del usuario: nada se repite, lo borrado nunca reaparece, lo último modificado manda, guardado inmediato, todos los botones funcionan). Entregado como `public_html_v248_hostinger.zip`. **Esto reemplaza** la tabla de sync y el "js_id / syncTodo no envía facturación" de [[project-volmaco-fleet-v58]] y [[feedback-persistencia-proteccion]].

**Servidor (PHP 7.2-safe):**
- `api/lib.php` + `api/lib_schema.php` (nuevos): `vf_ensure_schema` (VF_SCHEMA_VER=100, idempotente, GET_LOCK, crea tablas/columnas faltantes, dedupe combustible/gastos/facturación/km, repara blobs JSON, `config.valor` LONGTEXT; bitácora en config `migracion_log`) corre sola en el primer login. `vf_fit/vf_upsert`: solo columnas existentes, valores convertidos al tipo, update-primero-luego-insert, transacción por registro.
- **Tombstones** `sync_tombstones(tabla,item_id,deleted_at,deleted_by)`: todo borrado es permanente; un upsert de un id borrado se rechaza y vuelve en `gone`; solo un alta explícita (`_create:true`) lo revive. Borrados se procesan ANTES que upserts.
- `sync.php` reescrito: respuesta `{saved,errors,gone,failed,ts}`; `allocConsecutivo('oc'|'sc')` atómico (sin números repetidos entre usuarios); sesiones+usuario activo; login con anti fuerza bruta (8 fallos/10 min → 429); `usuariosPass` en texto plano NO se soporta (a propósito); `test_auth.php/test_pass.php` son stubs 404.

**Cliente (`src/api.js` v2):** delta sync por hash (`VF_COLLS`, `VF_BLOBS`), **outbox persistente** en localStorage `volmaco_outbox_v2` (borrados y operaciones pendientes sobreviven recarga/offline), `_vfLoaded` (no se sincroniza nada hasta cargar bien del servidor), banner visible si hay guardados pendientes, reintento cada 15 s, envío con keepalive al cerrar pestaña, mensajes honestos (nunca "✅ Guardado" falso).

**Reglas que se mantienen:** `_syncGastosInmediato` y `_syncFacturacionInmediato` NUNCA en syncTodo; ids nuevos con `_uniqueSeqId`/`_vfUid` (no `length+1`); `db.php` de Hostinger jamás se toca (ver [[feedback-volmaco-zip-hostinger]]); sin arrow functions/`??=` en PHP.

**v249 (2026-10-03, pedido "renumera las OT repetidas" + nuevas peticiones):**
- Migración v101 `vf_renumerar_ot` (lib.php): OT con N° repetido / 0 / >9999 se renumeran (conserva el N° la orden cuyo id es ese N°, si no la más antigua); ajusta `consecutivo_oc`; deja la lista en config `ot_renumeradas` y el administrador la ve una vez en un modal al entrar (`_avisoOTRenumeradas`). En la copia local: 17 OT (12 históricas OCHIST* sin N°, OC41531 que traía el N° de factura 41531 y envenenaba el contador a 41532, y OC001/2/3/OC1544 repetidas con 1541-44). Producción puede dar otra lista.
- sync.php: OT nueva con N° ocupado recibe otro (`renumbered`); cambiar N° a mano (solo admin) ahora SÍ persiste (`_cambioConsecutivo`, antes el servidor lo ignoraba); N° absurdo (>9999) no sube el contador (`VF_OT_MAX_VALIDO`).
- **Guarda de estado** (`vf_estado_retrocede`): un cliente con datos viejos no puede devolver una OT cerrada/completada, una OC recibida o una SC recibida/aprobada a un estado anterior; solo con `_cambioEstado` (botón Reabrir). Respuesta `kept` → el cliente se actualiza y avisa. (La causa del "se cierra y reaparece abierta".)
- Foto de vehículo: `foto` solo se escribe al CREAR el vehículo; luego solo upload.php (un cliente viejo con foto:null ya no la borra). Los demás usuarios la ven por init, o en ≤2 min por `_vfRefrescarFotos` (`vehiculos.php?solo=fotos`). Las fotos se reducen en el navegador (`_vfReducirImagen`, ej. 5.9 MB→0.4 MB).
- OC directa: cotización PDF **o foto**, se sube ANTES de guardar, queda en `oc.adjuntos` + `cotizacion_pdf`; se ve en la lista (enlace 📎 y botón) y en el documento impreso. Al crear OC el proveedor ya no sale "—" hasta recargar.
- Se añadió `showToast` (aviso no bloqueante) en api.js.
- Código muerto: `editarOrden()` (incluye selector de estado sin 'abierta'/'cerrada'; parchado igual pero nunca se llama).
- Pruebas: 127 de servidor (tests 55 + tests2 35 + tests3 37) y E2E navegador en copia de datos reales (cerrar OT por pantalla y recargar, foto, OC con cotización, aviso OT, 33 páginas).

**v250 (2026-10-05) — entregado como `public_html_v250_hostinger.zip` (reemplaza v248/v249); migración v105:**
- **Disponibilidad**: motor único `_dispMotor` (módulo, Dashboard e informe usan el mismo cálculo); la causa de "faltan placas" era el filtro por defecto Volqueta+Excavadora (ocultaba camionetas y otros tipos) → ahora todas las placas reales (sin centros de costo), con botón "Solo Volqueta + Excavadora"; vigencia por vehículo (fecha_baja); novedades traslapadas no se cuentan dos veces; avisa las novedades que el filtro deja fuera; detalle con origen (OT/manual/gasto) y ✏️🗑 por evento manual (`editarDispEvento`, `borrarDispEventoId`); tras guardar un evento se conserva período/filtros (antes se reseteaba al mes actual y "no contaba"); hora de salida/retorno ahora se guarda (columnas hora_inicio/hora_fin).
- **Borrado individual con huella** de km / gasto / tanqueo (`deletedKmUno`, `deletedGastoUno`, `deletedCombUno`; tombstones por clave de negocio `km_key/gasto_key/comb_key`): no vuelve ni reimportando el mismo Excel; alta manual explícita (`_create`) limpia la huella; borrar un lote NO deja huella. Tanqueos viven en 3 sitios (COMB_D, combustibleManual, combRegistros): ahora se quitan de los tres (antes los de lotes importados "no se iban").
- **Adjuntos/apuntes visibles para todos**: upload.php registra el adjunto en la fila (OT/OC/conductor) al subirlo; sync UNE adjuntos (`vf_merge_adjuntos`; quitar = `_adjQuitados` + lápida `adjunto`); observaciones solo se agregan (no se borran); adjuntos base64 de "nueva orden" nunca se veían → ahora se suben (`_subirAdjuntosBase64`) y la migración convierte los antiguos a archivos; nombres de archivo únicos (antes dos subidas en el mismo segundo se pisaban).
- **Versión por orden** (`ordenes.version`, `_baseV`, respuesta `um`/`stale`): si otro guardó antes, no se pisan trabajos/repuestos y se recarga la orden; envíos de órdenes en cola única (`_enColaOrdenes`) para no tener conflictos consigo mismo.
- **Preventivo**: `_prevConfirmarOT`/`_prevConfirmarProgramacion` sin duplicados (doble clic, misma placa+fecha), N° reservado en servidor, guardado confirmado.
- **Actualización automática** (`vfRefrescarDatos`: cada 2 min y al volver a la pestaña, solo si no hay modal/escritura/cambios sin guardar; botón 🔄) y `_vfRerender`/`_vfPagina` (antes `_currentPage` no existía y los avisos no redibujaban).
- **Historial de cambios** (tabla `auditoria`, `api/auditoria.php`, página admin): crear/cambio de estado/eliminar/adjuntar/quitar/conflictos. `vf_audit_ensure` se llama ANTES de transacciones (un CREATE TABLE dentro de una transacción la cierra).
- Pruebas: 169 de servidor (tests 55 + tests2 35 + tests3 79) + E2E navegador sobre copia de datos reales.

**Pendientes conocidos:** stock de los 39 ítems semilla de inventario = semilla vieja (conteo físico por verificar, solo ~8 movimientos reales); "viajes" borrados en Programación son soft (quedan "cancelado" en histórico); `editarOrden()` en app.js es código muerto.

Pruebas hechas: 90 pruebas de servidor (tests.js 55 + tests2.js 35, modo SQL estricto), E2E en navegador sobre copia de los datos reales (33 páginas sin errores JS, 50 modales abren, crear/editar/borrar de conductor, pasaje con motivo, OC/SC/inventario/proveedor/vehículo/km sin resurrección, cierre de orden y masivo, cola offline).
