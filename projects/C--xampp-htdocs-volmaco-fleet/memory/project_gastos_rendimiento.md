---
name: gastos-adicionales-rendimiento
description: "v355 — Gastos adicionales (gastos.js) con ~14.000 registros: lista por tandas de 150 y filtros sobre los datos; plan de cargar histórico de gastos/facturación"
metadata:
  node_type: memory
  type: project
  originSessionId: afd3a0b6-51ff-40e1-b55d-feb2e6438fe2
  modified: 2026-12-09T20:10:43.544Z
---

**v355 (9-dic-2026, gastos.js ?v=5):** el módulo Gastos adicionales tardaba ~3–6 s al abrir (INP 5,8 s) porque dibujaba TODAS las filas (14.282 registros = ~200.000 elementos). Ahora `_gS.vis` guarda la lista filtrada/ordenada y solo se dibujan 150 filas (`_G_PAG`) con «Mostrar 150 más» (`_gMostrarMas`); los filtros (`filtrarGastosTodo`) y el orden trabajan sobre los datos, no sobre el DOM; el texto de búsqueda se cachea por pantalla (`_gQ`). El Excel (`exportarExcelGastos`) exporta TODO lo filtrado, no solo lo dibujado. Medido con datos simulados: ~2,9 s → ~0,1 s. Sin PHP.

**Why:** el usuario planea cargar los históricos de gastos (combustible, mantenimiento, otros) y de facturación que no se registraron en la app, así que la lista seguirá creciendo.

**How to apply:** nunca volver a pintar la tabla completa de gastos; si otra pantalla con miles de filas se siente lenta, aplicar lo mismo (tandas + filtro sobre datos). Plan de carga histórica acordado: carpeta en OneDrive (`Documentos\PAGINA\ENTRADA\...`), yo reviso y limpio los Excel al formato de los importadores de la app (Importaciones: facturación, combustible, mantenimiento, llantas, km; gastos adicionales tiene plantilla propia), prueba piloto con un mes, y falta que el usuario diga desde qué fecha ya hay datos en la app para marcar el corte y no duplicar. Las carpetas aún NO se han creado. Ver [[project_bandeja_facturas_bot]] para el resto de versiones recientes.

## v356 (9-dic-2026): detalle por rubro del panel principal y de Reportes
- Problema: el panel principal mostraba p. ej. $8M de Mantenimiento, pero Reportes → Mantenimiento/Operación solo sumaba órdenes de trabajo (sin gastos adicionales ni OC) y el clic en un rubro abría el detalle de «Resumen general», pestaña que ya no existe (se unificó en Producción vs Gastos).
- Arreglo (solo front): `gastos.js` ?v=6 agrega `repRubroItems/repRubroCard/repVerRubro/repRubroExportar` usando `PV.cargarBase('consol')` (misma base del panel con producción cargada; se restaura `PV.base`). `app.js` ?v=324: `_dashRubroClick` y la tarjeta «Mantenimiento del mes» abren un modal con el detalle del mes; `renderReportesTab` agrega la tarjeta «Detalle completo del rubro» en las pestañas mant, op, comb y llantas.
- Límite: sin producción cargada el panel suma con su propia lógica y puede diferir un poco del detalle.

## v357 (9-dic-2026): gastos repetidos en Producción vs Gastos / panel principal
- Síntoma (placa LKM420, abril): la misma OT (#1404, $3.880.680) aparecía como orden de trabajo y otra vez como gasto adicional importado («1404 | ITAG… | NIT…»); tanqueos idénticos dos veces.
- Arreglo: `PV.cargarBase` (produccion_datos.js ?v=4) omite el duplicado de menor prioridad (OT > OC > Combustible > Llantas > Gastos adicionales) cuando coinciden placa+fecha+valor+rubro, y tanqueos idénticos (placa, fecha, valor, estación). Quedan en `PV.base.dups`, listados en Producción vs Gastos → Datos («Gastos repetidos que no se cuentan») y con aviso en el detalle de rubro. No borra nada de la base.
- Límite: solo corrige lo que pasa por PV.cargarBase (panel con producción cargada, PV, detalle de rubro); los datos repetidos siguen en Gastos adicionales/Combustible. Usuario preguntó por un módulo de auditoría para revisar y eliminar repetidos: recomendado, pendiente de su visto bueno.
