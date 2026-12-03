---
name: project_tanqueo_combustible_appsscript
description: "App Apps Script \"Tanqueo Combustible VOLMACO\" (reporte de tanqueo de volquetas propias): IDs, enlace público, estado de versiones y pendientes detectados"
metadata:
  node_type: memory
  type: project
  originSessionId: 1688faac-5e5b-4272-845b-24336a8f6282
  modified: 2026-11-13T13:57:52.367Z
---

App web de conductores para reportar tanqueos (placa, estación, tipo, km, galones, valor, 2 fotos). NO es volmaco-fleet. Cuenta operacionesvolmaco@gmail.com. Mismo patrón que [[project_registro_mantenimiento_conductores]].

- Proyecto Apps Script ID `1cwWJqavnsXuFUyMVYM0sTLf70CmsNY9ypgazbiP_hZcBTiJIzF5kRJE2` (archivos Código.gs, CPK.gs, index.html, appsscript.json). Hoja de respuestas `1Q9QamPymILhYFG8UotwMp4vup2QunTIxjtMEps2CW5w` (pestaña Respuestas + CPK + CPK detalle); carpeta raíz de fotos `1eDXG58kKI7uSvJTD6On9Ov-VQrmVnL5T`.
- Enlace público (NO cambiar; es el que usa el Portal Apps VOLMACO, entrada `tanqueo`): https://script.google.com/macros/s/AKfycbyqkcGE5VaJ8ZZkfHV3soQMBkIYShkBLwYTlr_xTz7d0O_6NoP6BOYUD9SQVYi3sOTtjA/exec
- 2026-11-13: versión 3 publicada (misma implementación): la pantalla de éxito muestra km recorridos desde el tanqueo anterior y rendimiento km/galón (`rendimiento_` en Código.gs, mismo método que CPK: tanque lleno, solo ACPM/Gasolina, banda 1,5–15 km/gal y ≤2000 km). Si falla el cálculo, el registro se guarda igual. Cambios solo en Apps Script; no hay copia local.

**Why:** el usuario pidió ver el consumo por galón entre tanqueos al final de cada reporte.

**How to apply:** publicar siempre con Implementar → Administrar → lápiz → Nueva versión (nunca Nueva implementación). Dentro del editor web se puede leer/editar con `monaco.editor.getModels()` por JavaScript y los clics en el diálogo funcionan mejor con `find` + ref o `.click()` por script. Datos de la hoja se leen con `gviz/tq?tqx=out:json&sheet=Respuestas` desde la pestaña de docs.google.com.

- 2026-11-13: versión 4 publicada: `precioImposible_` en validar_ BLOQUEA (no se puede confirmar) ACPM/Gasolina con precio por galón fuera de $5.000–$25.000 (PRECIO_BLOQ_MIN/MAX); entre eso y la banda normal 8.000–16.000 sigue solo pidiendo confirmar. Medido con datos reales: bloquea 30 de 390 casos, todos bajo $3.900/gal (errores como $19, $100). No probado con un envío real, solo la regla contra la hoja.

- 2026-11-13: versión 5 publicada: lista de conductores. Vive en la pestaña "Conductores" de la hoja de respuestas (col A nombre oficial, col B otras formas separadas por `;`; 30 conductores sembrados desde la hoja con `configurarConductores`, que no pisa una pestaña con datos). El formulario ofrece la lista (datalist) y el servidor guarda el nombre oficial (comparación sin mayúsculas/tildes/signos, también con las "otras formas"). Un nombre fuera de la lista se guarda igual con nota `REVISAR: conductor fuera de la lista` (no se bloquea al conductor). Cambios de la pestaña llegan en ≤10 min (caché `conductores_v1`). Aliases sembrados por suposición: Alexander Cruz→Alexander Cruz Acero; Andrés Pomar/Carlos Andrés Pomar→Carlos Andrés Pomar Artunduaga; Harold Martinez→Harold Andres Martinez Cardona; Sadier Ariza→Sadier Yesid Ariza Castro. NO se reescribieron los nombres viejos de Respuestas. Quedaron fuera (solo histórico Power Apps): Carlos Rojas, Fernando Herrera, Fernando Velasquez, Yeferson Bermudez.

- 2026-11-13: versión 6 publicada: logo VOLMACO (WebP 360 px con transparencia, incrustado en index.html dentro de `<div class="cab">`, centrado arriba del título; el original lo dio el usuario como imagen). CPK.gs ahora es DINÁMICO: `ajustarLayoutCPK_()` calcula las filas de la tabla/matriz con `PLACAS.length` y el tamaño de CPK detalle según las filas de Respuestas (mín. 6.000; aviso rojo en B3 de la hoja CPK cuando se acerca al límite). Con 32 placas el diseño es idéntico al anterior (filas 14–45, total 46, matriz 50–83, notas 85+). Para agregar una volqueta: sumar la placa en PLACAS, publicar y ejecutar `configurarCPK()` una vez (conserva parámetros; tarda ~30 s y toma el mismo candado que la app).
- Hallazgo: la hoja CPK en vivo se había armado con 31 placas (sin WOM559) y quedó desfasada una posición respecto a PLACAS; `verificarCPK` lo detectó (251 diferencias). Se reconstruyó con `configurarCPK()` el 2026-11-13 ~8:40 a.m.; la tabla coincide con un cálculo independiente (173 tanqueos, 9.314,636 gal, 0 diferencias por placa). No se pudo volver a correr `verificarCPK` porque el selector de funciones del editor es muy lento en el navegador integrado (ojo: ahí un clic mal puesto puede dejar seleccionado `borrarCPK`; verificar el nombre antes de pulsar Ejecutar, y el selector solo lista las funciones del archivo abierto).

- 2026-11-13: versión 7 publicada: candado corto en `registrarTanqueo`. Antes se tomaba al inicio y se soltaba al final (validación + subida de 2 fotos a Drive + escritura, ~segundos por envío; con ~10 envíos simultáneos el último esperaba más de 30 s y recibía "sistema ocupado"). Ahora: validación y fotos SIN candado; candado solo 2 veces (1: leer hoja + avisos + rendimiento; 2: `escribirFila_`), y un tercero solo la primera vez del mes para crear la carpeta de fotos (`carpetaFotosRapida_` guarda el ID 6 h en caché). El formato de la fila se aplica fuera del candado y, si falla, el registro queda guardado (antes mandaba las fotos a la papelera con la fila ya escrita). Un reintento del mismo idEnvio mientras el primero sigue en curso se detecta con la caché dentro del 2.º candado (se descartan las fotos duplicadas). Probado con un simulador de 11 escenarios (éxito, inválido, reintento, confirmar, ocupado en cada fase, falla al escribir, falla de formato, carpeta en papelera); NO probado con un envío real ni con envíos simultáneos reales.

Pendiente: limpiar los nombres viejos de Respuestas con la lista de conductores (el usuario dijo "por ahora no"). Lo demás de la revisión inicial ya está corregido.
