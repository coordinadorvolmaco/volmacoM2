---
name: feedback-volmaco-uploads-no-perder
description: "Fotos de hoja de vida y adjuntos (uploads/) se perdían al publicar un ZIP: ahora tienen copia en la BD (archivos_respaldo); cómo publicar sin perderlos y qué hacer si ya se perdieron"
metadata:
  node_type: memory
  type: feedback
  originSessionId: 1e9a7607-8bfb-402a-93d8-701fc17ca269
  modified: 2026-10-28T13:26:39.398Z
---

El dueño exige que NINGUNA foto de volqueta ni adjunto (OT/OC/conductor/documento) se pierda al publicar una versión; también dijo antes 'Borraste datos' y 'no se puede perder' (128 archivos de uploads).

**Why:** el 2026-10-28 se halló la causa real de 'las fotos desaparecen tras subir otro ZIP': los archivos viven solo en el disco de Hostinger (`public_html/uploads/`), la publicación reemplaza la carpeta (y una vez también `api/config/db.php`: login roto) y `vehiculos.foto` queda apuntando a un archivo inexistente. En el respaldo SQL del 18/09 hay 201 archivos referenciados y 86 no están en ningún ZIP (2 fotos: V032/V037; 84 adjuntos de OT). Esos NO existen en este PC.

**How to apply:**
- v268+ guarda copia de cada archivo subido en la tabla `archivos_respaldo` (LONGBLOB) y los sirve/repone solos (`api/archivo.php`, `uploads/.htaccess`, `api/respaldo.php`). Ver sección v268 de [[project-volmaco-fleet-sync-v248]].
- Al entregar un ZIP: decir SIEMPRE que se extrae SIN borrar `uploads/` ni `api/config/db.php`; el `uploads/` del ZIP es una foto vieja (128 archivos).
- Si se pierden archivos ya subidos: pedir a Juan restaurar `public_html/uploads` desde Backups de hPanel (Hostinger) y abrir la app (el primer login copia todo a la BD); no se pueden regenerar desde aquí.
- Toda función nueva que guarde archivos debe llamar `vf_archivo_respaldar($db, '<carpeta>/<nombre>', $rutaAbsoluta)` y usar solo las carpetas fotos|ot|oc|documentos|conductores (extensiones jpg/jpeg/png/gif/webp/pdf), o ampliar `vf_upload_ruta_valida` y el regex de `uploads/.htaccess`.
