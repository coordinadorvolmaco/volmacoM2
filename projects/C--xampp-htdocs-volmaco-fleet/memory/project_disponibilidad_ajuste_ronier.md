---
name: project-disponibilidad-ajuste-ronier
description: "v348: Ronier Génez (admin) puede fijar a mano el % general de disponibilidad de cada mes; dónde se aplica y límites"
metadata:
  node_type: memory
  type: project
  originSessionId: afd3a0b6-51ff-40e1-b55d-feb2e6438fe2
  modified: 2026-12-03T16:51:52.372Z
---

v348: botón «✎ Ajustar % por mes» en el módulo Disponibilidad, visible SOLO si el usuario logueado tiene "ronier" en nombre/usuario (`esRonier` en `src/disponibilidad_ajuste.js`, archivo nuevo, index.html lo carga después de disponibilidad_mejoras.js ?v=6). Tabla por año (12 meses): % calculado, valor manual (0–100, admite decimales), nota. Se guarda en la clave de config `disp_ajustes` ({'AAAA-MM':{pct,nota,por,fecha}}) con `syncConfigKey`: sin cambios en PHP.

El % ajustado reemplaza al calculado en: Dashboard (envuelve `window._calcDispMes`, que además devuelve `dispCalculada`), Disponibilidad con mes completo y sin filtros (gauge, KPI, exportar) y la tendencia de 6 meses (marca ✎). NO toca horas/novedades/lucro cesante por placa, ni la pestaña Disponibilidad de Producción, ni el reporte de confiabilidad (Ao).

**Why:** Ronier quería ver el % de cada mes y poder fijarlo a su criterio.
**How to apply:** lo ven todos los usuarios (el valor manual es global), solo Ronier lo edita; la restricción es de pantalla, el servidor no la impone. Si pide extenderlo (por placa, Producción, reportes) hay que tocar esos cálculos aparte. Ojo en pruebas: `_currentUser` es `let` en app.js, no se cambia con `window._currentUser`.
