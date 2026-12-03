---
name: project-control-pasajes-tiquetes
description: "Control de pasajes (Personal > conductores): motivos sin días de descanso y tiquetes adjuntos (foto/PDF) por pasaje, v346"
metadata:
  node_type: memory
  type: project
  originSessionId: afd3a0b6-51ff-40e1-b55d-feb2e6438fe2
  modified: 2026-12-03T16:42:57.284Z
---

v346 (app.js ?v=320): en Personal > Control Pasajes se pueden registrar pasajes que NO son descanso: TRASLADO DE OPERACIÓN, RECOGIDA DE VEHÍCULO, PASAJE GENERAL, OTRO (`_pasSinDias`): se guardan con dias=0 y sin fecha fin; el modal oculta días y fecha fin. Un pasaje con valor_regreso=0 ya no cuenta como "regreso pendiente" en filtros.

Tiquetes: botón 📎 por fila y campo de archivos en los modales nuevo/editar (varios JPG/PNG/PDF, máx. 10 MB). Archivos suben por `/api/upload.php` (carpeta uploads/documentos, con copia en BD). La lista por pasaje se guarda en la clave de configuración `pasajes_adjuntos` ({idPasaje:[{nombre,url,...}]}) vía `syncConfigKey`: SIN cambios en PHP ni en la tabla `registros_pasajes`.

**Why:** el usuario también registra pasajes por traslado de operación (sin días de descanso), recogida de vehículo y pasajes en general, y quería soporte con foto/PDF del tiquete.
**How to apply:** si se pide más campos al pasaje (p. ej. placa del vehículo recogido o personas que no son conductores), la tabla no tiene esas columnas (nombre_manual tampoco se guarda): habría que cambiar PHP o usar otra clave de config. Al eliminar un pasaje se borra su lista de tiquetes pero los archivos quedan en el servidor. Ver [[project-firma-juan-de-dios]] para el patrón de claves de config.

v347 (app.js ?v=321): campo 'Trayecto' en los modales: 'Ida y regreso' o 'Solo un pasaje (sin regreso)' (oculta el regreso, valor_regreso=0; sin columna nueva: al editar se deduce de valor_regreso>0). Motivos sin días lo sugieren por defecto.
