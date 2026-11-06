---
name: project-volmaco-control-taller
description: "App Apps Script \"Control de taller\" v2 (OT con folio; conductores registran ingreso, mantenimiento cierra salida), URL, clave, hoja y qué falta"
metadata:
  node_type: memory
  type: project
  originSessionId: a87ece7b-df4b-4852-bb11-9eb16d515287
  modified: 2026-11-05T16:12:59.691Z
---

Creada el 03/11/2026 y reescrita el 04/11/2026 (v2 = versión 2 del despliegue) en la cuenta operacionesvolmaco@gmail.com. Fuente local: `apps_script_taller/` (Codigo.gs, index.html con Bootstrap 5, LEEME_TALLER.md).
- Hoja de Google "Volmaco - Control de taller" (id `1XbpekS5B3fKBDuToJUw1jporPn5QJsIuMsicQMX6AzQ`) en Mi unidad, NO compartida; hojas `Registro_Taller` (13 columnas, Folio OT-YYYYMM-0001), PLACAS, CONDUCTORES.
- Proyecto Apps Script independiente "Control de taller" (id `19dDqv-WJjs4BxvylrsCUsEhzZCgkokaBWIETXQjmxQiEttJUK-UhVqsO`); abre la hoja por `SS_ID`. El archivo panel.html de la v1 quedó sin uso en el proyecto (se puede borrar).
- Web app (acceso "Cualquiera"): `https://script.google.com/macros/s/AKfycbwtdvcOH873WMBulEJavoY66xZKGLnLhdLoJy3su4g_MVK3l4aWcxXnZVwjqWMRliJCfg/exec`. Rutas: `?placa=` (QR), `?exportar=CLAVE&desde=`. Desde la versión 3 (05/11/2026) la pestaña "Salida de taller" NO pide clave (el usuario lo pidió); la CLAVE (`44a6eeec3c2e4285`, también `verClave()`) solo protege `?exportar`. Versión 4 (05/11/2026): foto de factura opcional en ingreso y salida (columna 14 de la hoja; carpeta de Drive "Facturas taller Volmaco", sin compartir; permiso de Drive concedido por el usuario). El usuario decidió que NO habrá sincronización con Volmaco Fleet: todo se registra y consulta en el script/hoja.
- Aviso por correo cada 6 h si una OT lleva >48 h abierta. Carpeta de Drive REGISTRO DE MANTENIMIENTOS creada dentro de COORDINACIÓN DE OBRAS (vacía; la hoja no está ahí porque la carpeta es compartida).

**Why:** la hora real de ingreso/salida del taller solo la sabe el conductor; sin darles usuario en Volmaco Fleet. Sin costos en la hoja: el oficial sale de la OT/OC de la app.
**How to apply:** faltan llenar PLACAS/CONDUCTORES y, en segunda etapa, el botón "Sincronizar taller" en la app Fleet (lee `?exportar`, upsert por `folio`). Para desplegar cambios: pegar con Monaco, Implementar > Administrar > lápiz > Nueva versión (misma URL). Ver [[project-volmaco-terceros-v3-panorama]].
