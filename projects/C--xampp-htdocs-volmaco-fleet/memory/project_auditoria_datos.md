---
name: project-auditoria-datos
description: Módulo «Depuración de datos» (v358): detecta y elimina gastos/tanqueos repetidos con bitácora y deshacer; solo Administrador
metadata:
  type: project
---

Módulo `src/auditoria_datos.js` (página `auditoria_datos`, menú Administración → «Depuración de datos»; la página `auditoria` ya existía y es el «Historial de cambios» del servidor). Pedido por el usuario el 9-dic-2026 tras ver gastos duplicados por placa en el panel (OT #1404 también cargada como gasto adicional; tanqueos dobles).

Fase 1 (v358): (1) gastos adicionales repetidos (placa+fecha+valor+descripción; «casi seguro» si están en lotes distintos, «revisar» si en el mismo archivo), (2) gasto adicional que ya existe como OT/OC/combustible/llantas (usa `PV.cargarBase().dups`), (3) tanqueos repetidos (tabla principal vs lote importado).
- Nada se borra solo: se marcan sugeridos, la persona confirma. Gastos: `_deleteBatchEnDB(ids,'gastoUno')` y se reenvía el que se conserva con `_crear` (el servidor guarda huella de lo borrado y descartaría el idéntico). Tanqueos del lote: se quitan de `DB.combRegistros` y `_syncCombInmediato()`; copias idénticas en la tabla: se borran todas (`combUno`) y se recrea una.
- Config del servidor: `aud_ignorados` («No es repetido») y `aud_bitacora` (últimas 10 operaciones, máx. ~150 KB, con Deshacer).

**Why:** los repetidos entran por varios caminos (importación de gastos + OT; lotes de combustible + tabla) y distorsionan los totales por placa.
**How to apply:** fase 2 pendiente (OC/OT con mismo proveedor+valor+fecha, facturas con el mismo número, gastos sin placa/rubro/valor 0). Ver [[project-gastos-rendimiento]] para v356–v357 (PV omite repetidos al sumar).
