---
name: project_registro_mantenimiento_conductores
description: "App web de registro de mantenimiento por conductores (Google Apps Script), distinta de volmaco-fleet; dónde está, cómo se publica y trampas de la implementación"
metadata:
  node_type: memory
  type: project
  originSessionId: b38b4b68-9693-45ec-b950-5b02d225c5e3
  modified: 2026-11-11T19:41:54.820Z
---

"Registro de mantenimiento VOLMACO": formulario móvil que llenan los conductores. NO es la app PHP `volmaco-fleet`; es un proyecto de Google Apps Script ("REGISTRO DE MANTENIMIENTOS") ligado a una hoja de cálculo, en la cuenta operacionesvolmaco@gmail.com.

- Proyecto: https://script.google.com/home/projects/18F9KRyAnOjkLFZu6Au8h6qBtxmGK3Q91S1DybnFHIbQhrNIxkUkGtzUi/edit
- Hoja de cálculo ligada (en Drive se llama "Hoja de cálculo sin título"): https://docs.google.com/spreadsheets/d/1hyyL7C4Yp9SvLVJ6CMSbAiZ_CE2eaCq_f6XATw4XtBA/edit — pestañas Registros, Conductores, Vehiculos, Catalogo, Config, más "Registros anterior 20261111_0920" (migración automática de esta mañana) y "Hoja 1" vacía.
- Enlace público de los conductores (implementación "MTTO V4", no cambiar): https://script.google.com/macros/s/AKfycbylYKHh8PqsES84zxmqPq0LO0iMbmHF-tmi3DFubRD_9qUH7JMKiVjSskByEkx-ivnj/exec
- Código en un solo archivo (`Código.gs`, el formulario va en `FORMULARIO_HTML`). Copia local sin logo en `C:\Users\CRCNA\Downloads\Codigo-para-pegar.gs`; la fuente vigente es Apps Script. El logo va incrustado en `LOGO_INCRUSTADO` (JPEG base64).
- Estado al 2026-11-11: versión 8 publicada. Hecho: título centrado y logo, conductor con autocompletado, KM y horómetro, fecha y hora de ingreso y de salida del taller (ingreso no puede ser mayor que salida), sección "Detalle del servicio" (un servicio puede ser solo engrase) con valor de repuestos, mano de obra, factura y observaciones obligatorios, cámara con "Tomar foto". La columna T de Registros se llama ahora "Detalle del servicio / repuestos" (se renombró en su sitio con `encabezadosRegistros_`).

- Ubicación en Drive (movido el 2026-11-11 por pedido del usuario, que aceptó el aviso de acceso): la hoja (ID 1hyyL7C4…) y la carpeta "VOLMACO - Fotos mantenimiento" (ID 1QiC23nei8…) están dentro de la carpeta compartida "DIRECCION OPERATIVA PROPIA" (ID 1n-eUbTOaRthwotcdFIJSsOi9OL5vNmTk). Ojo: la hoja trae cédulas y PIN de conductores y ahora la ven todos los miembros de esa carpeta. Renombrada el 2026-11-11 a "REGISTRO MANTENIMIENTO VOLMACO" (antes "Hoja de cálculo sin título"); queda otra "Hoja de cálculo sin título" (5 nov, ID 1XbpekS5…) que NO es esta.

- Portal de apps para conductores ("Portal Apps VOLMACO", proyecto Apps Script 1MtHrm1dTV5Qm1FH-TLm0YSEujqVCPR_A2ZBON_mtmkdiQNsda8Hfzt5F, enlace https://script.google.com/macros/s/AKfycbwM7KScNOIEwhGjLBSRb_put720DrqvGQCLibE2Wlh2SQYLFU1HUlpmwMWEI5uylDatmQ/exec): la lista `APPS` está en `Código.gs`. El 2026-11-11 se agregó "REGISTRO DE MANTENIMIENTO" (versión 4, mismo enlace) con `videoId: ''` → muestra "Video disponible muy pronto". Video subido el mismo día como "5 - REGISTRO DE MANTENIMIENTO.mp4" (ID 1j0ttVZhV7fR6-9mUgEI1b82-Q3uHNfNB) a la carpeta de Drive "APPS VOLMACO - Videos instructivos" (Mi unidad > DIRECCIÓN DE OBRAS, ID 1JNPEvhs5cZG3qVEUeEWNz0wTxLirzMZR); portal en versión 5 con el video. Cómo subir archivos desde el navegador integrado: servir el archivo por HttpListener en localhost, pasarlo a `window.name` como data URL, navegar a Drive, armar un `File` con DataTransfer, parchear `HTMLInputElement.prototype.click` para que los input file reciban ese File, y pulsar Nuevo > Subir archivo.

**Why:** el usuario quiere que cualquiera registre sin cuenta de Google ni correo.

**How to apply:**
- La implementación debe quedar en "Ejecutar como: Yo" y "Usuarios con acceso: Cualquiera". Con "Usuario que accede" pide inicio de sesión y la opción "Cualquiera" ni aparece.
- Esos ajustes se cambian en Implementar → Administrar → lápiz, no en `appsscript.json`: el diálogo sobrescribe el manifiesto al publicar.
- Para publicar un cambio: guardar, luego editar la MISMA implementación y elegir "Nueva versión". Nunca "Nueva implementación": cambia el enlace.
- Si se cambia el texto de una columna en `COLS`, la hoja Registros se renombra y se crea otra (migración automática). Para renombrar una columna sin partir la hoja, hacer como `encabezadosRegistros_`: renombrar el encabezado en su sitio antes de comparar.
- Probar el acceso público con `curl -sL <url>/exec`: si redirige a accounts.google.com, aún pide cuenta.
- En el navegador integrado, los clics por coordenadas fallan en los diálogos de Apps Script; usar referencias (`find` + clic) o clics por script sobre `[role=option]`. Para pasar texto grande al editor, `window.name` sobrevive entre navegaciones (el portapapeles no se puede leer).
