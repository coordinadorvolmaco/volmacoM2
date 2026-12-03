---
name: project-produccion-vs-gastos
description: "Módulo \"Producción vs Gastos\" de Volmaco Fleet (v301): unificado dentro de Reportes; fuente Excel consolidado, solo VOLMACO SAS, gastos con la misma lógica del antiguo Resumen general"
metadata:
  node_type: memory
  type: project
  originSessionId: afd3a0b6-51ff-40e1-b55d-feb2e6438fe2
  modified: 2026-11-24T19:33:56.826Z
---

Módulo en volmaco-fleet (página `produccion`, primer ítem del grupo Reportes; solo admin salvo que se asigne en Usuarios). Desde v301 **reemplaza** las pestañas Resumen general, Por placa y Facturación de Reportes (las funciones viejas siguen en app.js pero no se llegan por menú: un `navigate` envuelto en `produccion_vista.js` redirige `rep_resumen/rep_placa/rep_fact` y `reportes` con `_repTab` dash/placa/fact).

- **Fuente de producción:** `500listadoPendientePorFacturarConsolGeneral.xlsx` (~14 MB, 56 mil filas, una por viaje). Columnas: I = Obra, J = PLACA, K = Propietario, N = Fecha (serial Excel), AF = ValorTotaCliente. Nada más.
- **Flota = solo Propietario "VOLMACO SAS"** (23.645 viajes, 32 placas, ene–nov 2026; incluye SANY 4/5 y TLK704–710 que no están en Vehículos local). VOLTRUST y terceros se excluyen. Placas normalizadas contra Vehículos (SANY 5 → SANY#5).
- **Guardado:** `src/produccion_datos.js` lee el xlsx en el navegador (descomprime y recorre el XML por partes, ~2 s) y guarda filas de `DB.facturacion` (una por fecha+placa+operación, rubro 'Producción', descripcion "N viajes · M con valor", lote propio). Reimportar reemplaza el lote anterior. Sin cambios de PHP/BD.
- **Gastos (v301):** exactamente la lógica del antiguo Resumen general — OT (sistema LLANTAS no cuenta), gastosAdicionales con `_canonRub`, gastos de OC (`DB.gastos`, rubros reconocidos), llantas del control (LLANTAS_D no causadas) y combustible; 10 rubros + Movilidad opcional (pasajes, apagado por defecto porque el Resumen no los sumaba). Verificado: el total coincide al peso con `tabDashboard`. Gastos sin placa o de placas ajenas a la flota quedan fuera y se informan en la pestaña Datos.
- También: CPK (gasto/km con odómetro), detalle por rubro al tocar la tarjeta, y `tablaFacturacionVsGasto` (en Mant/Operación/Combustible de Reportes) se cambió por un botón que abre Comparativas.

- **Dashboard (v302):** con producción cargada, `renderDashboard` toma facturación, gastos y reparto por rubro del mismo cálculo (`PV.calc`, flota VOLMACO, sin movilidad); sin producción cargada se comporta como antes. Agrega aviso de producción vieja (>7 días), fila de viajes/valor por viaje/gasto por viaje/placas en pérdida, bloque "Placas del mes" + alertas financieras, y las tarjetas abren el módulo en ese mes (`pvIr`). El gasto del Dashboard cambió de definición (antes sumaba todas las OC y líneas LLANTAS de TRANS, sin filtrar por placa).

- **Disponibilidad (v303):** `_dispFacturaDiaria` se sustituye (en `produccion_datos.js`) por la producción diaria real por placa = producción total ÷ días entre su primer y último viaje (mín. 30), usando solo el lote consolidado; así el lucro cesante (Disponibilidad, Dashboard) usa producción real. Pestaña nueva "🟢 Disponibilidad" en el módulo (usa `_dispMotor`: disponibilidad %, producción perdida, producción por hora disponible, mantenimiento por hora fuera) y columnas Disponibilidad / Producción perdida en la tabla por placa. Al importar o borrar producción se limpian `_dmCache/_lcCache`.

**Why:** el usuario administra la flota; pidió unificar Reportes con Producción vs Gastos para no repetir información (y evitar que dos módulos den totales distintos).
**How to apply:** probado con gastos sintéticos en memoria; falta validar con la sesión real. Las pestañas Mantenimiento, Operación, Combustible, Llantas, Inventario, Movilidad y Desempeño de Reportes quedan como reportes de detalle. Ver [[project_volmaco_fleet_sync_v248]] para el sync.
