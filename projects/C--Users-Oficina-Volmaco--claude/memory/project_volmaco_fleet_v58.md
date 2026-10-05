---
name: project-volmaco-fleet-v58
description: "Estado del proyecto v291: Foto vehículo servidor, adjuntos OC/OT cross-user, km por fecha OT, consecutivo reset."
metadata: 
  node_type: memory
  type: project
  originSessionId: 1e9a7607-8bfb-402a-93d8-701fc17ca269
  modified: 2026-10-03T14:37:57.143Z
---

# Volmaco Fleet Manager — Estado actual (v291)

**Build folder:** `C:\Users\Oficina Volmaco\Documents\PAGINA\Nueva carpeta\v228_build\`
**Mirror Hostinger:** `C:\Users\Oficina Volmaco\Downloads\public_html_extracted\`
**ZIPs:** `C:\Users\Oficina Volmaco\Documents\PAGINA\Nueva carpeta\`
**BD Hostinger:** `u439433423_reportesv01` — NUNCA sobreescribir db.php
**Entrega:** ZIP va a `C:\Users\Oficina Volmaco\Documents\PAGINA\Nueva carpeta\` (NO Downloads)

---

## Historial reciente (ago-2026 sesiones)

### v289 — 4 features
- Inline edit N° Factura/Cotización en tabla OC (doble clic)
- PDF filename incluye proveedor/razón social en OC, OT, SC
- Disponibilidad novedades: fallback `||24` para hpd (era `||10`)
- Lucro cesante: reuso de `_dispAoData`

### v289b — Módulo reportes proveedor/factura
- `getOrdenesComoTrans`: popula `proveedor` y `factura` por ítem
- Tab Mantenimiento: columnas Proveedor + N° Factura + ⬇ Exportar
- Tab Operación: columna N° Factura + ⬇ Exportar
- `exportarGastosDetalle`: columnas N° OC, Proveedor, N° Factura

### v290 — Lucro cesante unificado + km por fecha
- `getLucro` reescrito: hpd=24, solo volqueta+excavadora, facturación histórica, cache por mes
- `calcDisp` escribe al cache `_lcCache` para que dashboard lea el mismo valor
- Disponibilidad auto-sincroniza al mes del dashboard (`_dashMes`) al abrir
- Nueva columna "Prom. fact. diaria" en tabla placas de disponibilidad
- `getKmParaFecha(placa, fecha)`: km exacto, interpolado o proyectado para una fecha
- `_kmDiarioPromedio(placa, fuentes)`: promedio diario entre primer y último registro
- OT: campo km/horómetro auto-rellena con dato proyectado para la fecha seleccionada
- `window.reiniciarConsecutivo()`: Admin puede reiniciar consecutivo desde N dado
- `DB._consecutivoBase` persiste vía `_meta.consecutivoBase → sync.php → tabla config`
- `init.php` retorna `consecutivoBase` en config → `api.js` lo aplica al cargar
- Botón "🔢 Reiniciar consecutivo" solo visible para Administrador

### v291 — Foto vehículo + Adjuntos OC/OT cross-user
- **Foto vehículo**: `previewFoto()` sube a servidor via `upload.php` → `/uploads/fotos/`
  - Almacena URL en `vehiculo.foto` (no base64) → persiste entre recargas y usuarios
  - Para vehículo nuevo: sube después de crear
  - `upload.php`: caso `vehiculo_id` → `UPDATE vehiculos SET foto=URL`; garantiza columna MEDIUMTEXT
- **Adjuntos OT cross-user**:
  - `_subirAdjuntosOT`: llama `_syncOrdenInmediato` inmediato tras upload
  - `_eliminarAdjuntoOT`: también sync inmediato
  - Adjuntos del form de edición (base64): se convierten a server-upload al guardar
  - Fix label: "OC #" → "OT #" en pestaña adjuntos
- **Adjuntos OC — nuevo sistema completo**:
  - `_subirAdjuntosOC(ocId, files)`: sube a `/uploads/oc/`, sync inmediato
  - `_eliminarAdjuntoOC(ocId, idx)`: elimina y sync inmediato
  - `_renderAdjuntosOC(oc)`: renderiza lista con Ver/Eliminar
  - Sección "📎 Adjuntos" añadida al modal "Editar OC" con botón ⬆ Subir

---

## Arquitectura de sync (OBSOLETA desde v248 — ver [[project-volmaco-fleet-sync-v248]]; tombstones + outbox + delta sync)

| Módulo | Patrón | Tiempo |
|--------|--------|--------|
| Órdenes | `_syncOrdenInmediato` + bulk 200 | Inmediato + respaldo |
| Documentos | `_syncDocumentoInmediato` + syncTodo | Inmediato + respaldo |
| Vehículos | `_syncVehiculoInmediato` | Inmediato |
| Conductores | syncTodo (todos) | ~1s debounce |
| Proveedores | syncTodo (todos) | ~1s debounce |
| OrdenesCompra/SC | `_syncOCInmediato`/`_syncSCInmediato` + syncTodo | Inmediato + respaldo |
| Facturación | `_syncFacturacionInmediato` (await) | Inmediato — NUNCA en syncTodo |
| Gastos | `_syncGastosInmediato` (await) | Inmediato — NUNCA en syncTodo |
| Llantas | `_syncLlantasInmediato` | Inmediato (JSON completo) |
| InvStock/Entradas | `_syncInvStockInmediato`/`_syncInvEntradaInmediato` | Inmediato |
| Usuarios | `_syncUsuarioInmediato` + `_syncUsuariosPassInmediato` | Inmediato |
| DispEventos | syncTodo (DELETE all + re-INSERT) | ~30s |
| Deletes | `_deleteBatchEnDB` | Inmediato |
| Adjuntos OT/OC | `upload.php` → URL en adjuntos JSON + `_syncOrdenInmediato`/`_syncOCInmediato` | Inmediato |
| Foto vehículo | `upload.php` → URL en vehiculos.foto + `_syncVehiculoInmediato` | Inmediato |

---

## Reglas críticas

- `db.php` Hostinger: **NUNCA sobreescribir**
- BD Hostinger: `u439433423_reportesv01` — nunca exponer ni sobreescribir
- `_syncGastosInmediato` y `_syncFacturacionInmediato`: **NUNCA en syncTodo**
- Siempre actualizar mirror: `C:\Users\Oficina Volmaco\Downloads\public_html_extracted\`
- PHP 7.2.34 en Hostinger — **prohibido arrow functions** `fn() =>`
- MariaDB 11.8.8 — soporta `ADD COLUMN IF NOT EXISTS`

---

## Cómo entregar cambios (ACTUALIZADO v248)

Fuente de verdad: `C:\xampp\htdocs\volmaco-fleet\` y `C:\xampp\htdocs\api\` (ya no `v228_build` ni el mirror `Downloads\public_html_extracted`, obsoletos). Armar el ZIP según [[feedback-volmaco-zip-hostinger]] (sin db.php) en `C:\Users\Oficina Volmaco\Documents\PAGINA\Nueva carpeta\`; Rony lo sube a Hostinger (`public_html` raíz).
