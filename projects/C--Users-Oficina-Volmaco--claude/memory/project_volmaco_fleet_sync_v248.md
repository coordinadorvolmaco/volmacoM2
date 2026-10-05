---
name: project-volmaco-fleet-sync-v248
description: "Arquitectura de guardado/borrado de Volmaco Fleet desde v248: tombstones en servidor, outbox + delta sync en cliente, migración automática, lib.php/lib_schema.php; reglas que no se deben romper"
metadata:
  node_type: memory
  type: project
  originSessionId: 1e9a7607-8bfb-402a-93d8-701fc17ca269
  modified: 2026-10-03T15:30:44.348Z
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

**Pendientes conocidos:** stock de los 39 ítems semilla de inventario = semilla vieja (conteo físico por verificar, solo ~8 movimientos reales); "viajes" borrados en Programación son soft (quedan "cancelado" en histórico); `editarOrden()` en app.js es código muerto.

Pruebas hechas: 90 pruebas de servidor (tests.js 55 + tests2.js 35, modo SQL estricto), E2E en navegador sobre copia de los datos reales (33 páginas sin errores JS, 50 modales abren, crear/editar/borrar de conductor, pasaje con motivo, OC/SC/inventario/proveedor/vehículo/km sin resurrección, cierre de orden y masivo, cola offline).
