---
name: feedback-volmaco-zip-hostinger
description: "Cómo armar el ZIP de entrega a Hostinger (public_html_vNNN_hostinger.zip): layout de raíz (index.html, src/, api/), SIN api/config/db.php ni uploads/, rutas con /, subir ?v= en index.html"
metadata:
  node_type: memory
  type: feedback
  originSessionId: 1e9a7607-8bfb-402a-93d8-701fc17ca269
  modified: 2026-10-17T15:12:34.034Z
---

**Producción = `https://reportes.volmaco.com` con la app en la RAÍZ de `public_html`** (no en `/volmaco-fleet/`): `index.html`, `.htaccess`, `src/*`, `api/*.php`, `uploads/` (la API se llama como `/api/index.php`, el logo como `/src/logo.png`). Los ZIP v235–v241 tenían ese layout; **v242–v245 NO** (son un espejo de `C:\xampp\htdocs`: `volmaco-fleet\…`, `dashboard\`, `xampp\`, `index.php`…) — no usarlos como base.

**Cómo armar el ZIP (método v248, 2026-10-03):** crear desde cero SOLO con los archivos de la app, en la carpeta de OneDrive del usuario: `C:\Users\Oficina Volmaco\OneDrive - VOLQUETAS Y MAQUINARIA DE COLOMBIA SAS\Documentos\PAGINA\Nueva carpeta\` (ruta de guardado que el usuario exige; el 2026-10-20 se enojó por haber usado la local Documents\PAGINA\Nueva carpeta). Nombre: `public_html_v<N>_hostinger.zip`:
- `.htaccess` e `index.html` (de `C:\xampp\htdocs\volmaco-fleet\`), `src/*` (sin `.bak`), `api/*.php` (de `C:\xampp\htdocs\api\`, incluye `lib.php` y `lib_schema.php`).
- **NUNCA** `api/config/db.php`, ni `uploads/`, ni `api/backup/node_modules`, ni `dashboard/`, `xampp/`, `img/`, `README.md`, `.claude/`.
- Usar `System.IO.Compression.ZipArchive` + `CreateEntry('src/app.js')` con **barras `/`** (Compress-Archive viejo de PS 5.1 mete `\`). Cuidado PowerShell: `@($a, 'src/' + $b)` se interpreta como `@($a,'src/') + $b` → calcular el nombre en una variable antes.
- Un ZIP "solo con lo cambiado" es seguro: extraer sobre `public_html` solo agrega/pisa esos archivos.

**Why:** el 2026-09-30 armé "v246/v247" mal (db.php local que habría pisado las credenciales de Hostinger, `node_modules`, layout equivocado) y los borré. Rony (quien sube el ZIP) depende de que db.php jamás viaje.

**How to apply:** antes de entregar, listar entradas y confirmar: 0 coincidencias con `db.php`/`config`, 0 barras invertidas. `index.html` carga scripts con `?v=` (v257: `app.js?v=257`, `api.js?v=257`, `robustez.js?v=257`, `lector_facturas.js?v=257` y `escaner.js?v=257` (van tras app.js; también va `src/lib/pdf.min.js` y `pdf.worker.min.js`), `programacion.js?v=10`; styles 232, llantas 83, inventario 83; v257 reemplaza a v256 y anteriores; el ZIP v257 también lleva `api/anthropic_config_ejemplo.txt` y NUNCA `api/config/anthropic.php`: la clave de Claude la crea el dueño en el servidor). Script de armado reutilizable: `build_zip_v257.ps1` (copia de `build_zip_v250.ps1` + el .txt de ejemplo + `src/lib`; su chequeo "db.php / config en el ZIP: 1" es falso positivo por el nombre `anthropic_config_ejemplo.txt`) en el scratchpad de la sesión (copiarlo y cambiar el nombre; ojo: en PowerShell `@($a,'x/'+$b)` se interpreta mal, calcular el nombre antes): subir el número cuando cambie ese JS/CSS. El `.htaccess` ya manda no-cache para html/php/js/css. Local = XAMPP MariaDB 10.4.32 + PHP 8.2; Hostinger = PHP 7.2.34 (sin `fn =>`, `??=`, `str_contains`, `array_key_first`…): verificar con un escáner de tokens antes de entregar. El mirror `Downloads\public_html_extracted` está OBSOLETO.

**v258 (2026-10-20):** mismo contenido que v257 salvo pi/lib.php: la migración ya NO borra duplicados sin copiarlos antes (f_archive_dups -> tablas dup_combustible/dup_gastos/dup_facturacion/dup_kilometrajes; blobs JSON -> config <clave>_respaldo_dup). El dueño pidió expresamente *no borrar información existente*. JS sigue en ?v=257. Script: uild_zip_v258.ps1. v258 es el vigente.

**2026-10-20 — ZIP ÚNICO:** el usuario quiere UN solo ZIP (sistema + uploads + db.php), solo subir y extraer, sin pasos extra ni dos archivos. El db.php de PRODUCCIÓN (DB y usuario u439433423_reportesv01, clave de 9 caracteres; no copiarla a notas) está en OneDrive: ...\Nueva carpeta\db_fix\api\config\db.php (y v228_build); el db.php de XAMPP (root, sin clave) NUNCA debe ir. El ZIP public_html_v258_LISTO_para_subir.zip incluye ese db.php de producción + 131 archivos de uploads (los 128 de v241 + 3 locales). Sin db.php en el servidor el login da 'Failed opening required api/config/db.php'. Respaldos SQL de producción: u439433423_reportesv01_*.sql en la misma carpeta OneDrive.

**Método vigente (v259–v268):** cada ZIP = el ZIP anterior de la carpeta OneDrive + los archivos cambiados/nuevos (se leen las entradas del anterior con System.IO.Compression y se reemplazan por la fuente; rutas con '/'), luego se compara por SHA-256 con el anterior (solo deben diferir los archivos tocados), 0 barras invertidas, db.php de producción idéntico al anterior, uploads=128 archivos + 3 .htaccess. v268 añade api/archivo.php y api/respaldo.php y cambia uploads/.htaccess. Al entregar, avisar: extraer SIN borrar `uploads/` ni `api/config/db.php` (ver [[feedback-volmaco-uploads-no-perder]]).
