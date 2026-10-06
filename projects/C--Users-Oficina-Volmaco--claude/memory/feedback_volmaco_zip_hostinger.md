---
name: feedback-volmaco-zip-hostinger
description: "Cómo armar el ZIP de entrega a Hostinger (public_html_vNNN_hostinger.zip): layout de raíz (index.html, src/, api/), SIN api/config/db.php ni uploads/, rutas con /, subir ?v= en index.html"
metadata:
  node_type: memory
  type: feedback
  originSessionId: 1e9a7607-8bfb-402a-93d8-701fc17ca269
  modified: 2026-10-05T19:12:44.148Z
---

**Producción = `https://reportes.volmaco.com` con la app en la RAÍZ de `public_html`** (no en `/volmaco-fleet/`): `index.html`, `.htaccess`, `src/*`, `api/*.php`, `uploads/` (la API se llama como `/api/index.php`, el logo como `/src/logo.png`). Los ZIP v235–v241 tenían ese layout; **v242–v245 NO** (son un espejo de `C:\xampp\htdocs`: `volmaco-fleet\…`, `dashboard\`, `xampp\`, `index.php`…) — no usarlos como base.

**Cómo armar el ZIP (método v248, 2026-10-03):** crear desde cero SOLO con los archivos de la app, en `C:\Users\Oficina Volmaco\Documents\PAGINA\Nueva carpeta\public_html_v<N>_hostinger.zip`:
- `.htaccess` e `index.html` (de `C:\xampp\htdocs\volmaco-fleet\`), `src/*` (sin `.bak`), `api/*.php` (de `C:\xampp\htdocs\api\`, incluye `lib.php` y `lib_schema.php`).
- **NUNCA** `api/config/db.php`, ni `uploads/`, ni `api/backup/node_modules`, ni `dashboard/`, `xampp/`, `img/`, `README.md`, `.claude/`.
- Usar `System.IO.Compression.ZipArchive` + `CreateEntry('src/app.js')` con **barras `/`** (Compress-Archive viejo de PS 5.1 mete `\`). Cuidado PowerShell: `@($a, 'src/' + $b)` se interpreta como `@($a,'src/') + $b` → calcular el nombre en una variable antes.
- Un ZIP "solo con lo cambiado" es seguro: extraer sobre `public_html` solo agrega/pisa esos archivos.

**Why:** el 2026-09-30 armé "v246/v247" mal (db.php local que habría pisado las credenciales de Hostinger, `node_modules`, layout equivocado) y los borré. Rony (quien sube el ZIP) depende de que db.php jamás viaje.

**How to apply:** antes de entregar, listar entradas y confirmar: 0 coincidencias con `db.php`/`config`, 0 barras invertidas. `index.html` carga scripts con `?v=` (v250: `app.js?v=250`, `api.js?v=250`; styles 232, llantas 83, inventario 83, programacion 9; v250 reemplaza a v248/v249). Script de armado reutilizable: `build_zip_v250.ps1` en el scratchpad de la sesión (copiarlo y cambiar el nombre; ojo: en PowerShell `@($a,'x/'+$b)` se interpreta mal, calcular el nombre antes): subir el número cuando cambie ese JS/CSS. El `.htaccess` ya manda no-cache para html/php/js/css. Local = XAMPP MariaDB 10.4.32 + PHP 8.2; Hostinger = PHP 7.2.34 (sin `fn =>`, `??=`, `str_contains`, `array_key_first`…): verificar con un escáner de tokens antes de entregar. El mirror `Downloads\public_html_extracted` está OBSOLETO.
