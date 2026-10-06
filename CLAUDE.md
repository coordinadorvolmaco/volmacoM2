# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Qué es este repositorio

No es una aplicación: es el directorio `~/.claude` (`C:\Users\Oficina Volmaco\.claude`) respaldado en Git
(remoto `operacionesvolmaco-art/volmaco-claude`). No hay build, lint ni suite de pruebas.
Contiene solo:

- `settings.json` y `launch.json` (config de Claude Code; `launch.json` abre `http://localhost/volmaco-fleet/`).
- `projects/*/memory/` — memoria persistente (un archivo por hecho + índice `MEMORY.md`).
- `scratch_*.ps1` — scripts de un solo uso del despacho diario de volquetas.
- `mantenimiento_v4.sql` — carga de órdenes de mantenimiento jun–jul 2026 (MariaDB; usa `ON DUPLICATE KEY UPDATE`).

`.gitignore` es una lista blanca (`/*` ignorado salvo `CLAUDE.md`, `settings.json`, `launch.json`, `*.sql`,
`scratch_*.ps1` y `projects/*/memory/`). Cualquier archivo nuevo que deba versionarse hay que añadirlo con `!` en
`.gitignore`. Los commits son "Respaldo de ..." manuales; no hay CI.

## Dos proyectos de Volmaco (fuera de este repo)

1. **Despacho diario** — el usuario envía por chat las solicitudes de viajes de volquetas y se registran en
   `BSDT_PROGRAMACION2026.xlsx` (hoja `PROGRAMACION`, tabla `Tabla6`; hojas de balance `BALANCE SAHARA-GRAVAS`
   y `BALANCE SEMANAL SF-MED`). Ruta local: `C:\Users\Oficina Volmaco\Documents\PAGINA\PROGRAMACION DIARIA\`.
   Esa carpeta a veces desaparece porque el usuario mueve el archivo a OneDrive; la versión vigente puede ser
   el `" - copia"`. Ver `project_volmaco_archivo_ubicacion.md` antes de elegir archivo.
2. **Volmaco Fleet** — app PHP/JS en `C:\xampp\htdocs\volmaco-fleet` (front) y `C:\xampp\htdocs\api` (PHP).
   Local: XAMPP, MariaDB 10.4 y PHP 8.2. Producción: `reportes.volmaco.com` en Hostinger con PHP 7.2
   (sin `fn =>`, `??=`, `str_contains`, `array_key_first`). La arquitectura de sincronización
   (tombstones, outbox, delta sync) y las reglas del ZIP de entrega están en la memoria
   (`project_volmaco_fleet_sync_v248.md`, `feedback_volmaco_zip_hostinger.md`).

## Cómo se escribe en el Excel (patrón de los `scratch_*.ps1`)

- **Solo PowerShell + COM de Excel** (`New-Object -ComObject Excel.Application`). Nunca exceljs/Node para escribir
  (corrompió el archivo una vez); Node solo para lectura.
- Antes de escribir: `Get-Process -Name EXCEL` y confirmar que el archivo no está abierto. Si `$wb.ReadOnly`, abortar.
- No abrir con COM directamente desde OneDrive (`RPC_E_CALL_REJECTED`): copiar a la ruta local. No copiar de vuelta
  a OneDrive; eso lo hace el usuario.
- Plantilla: `scratch_add_generic.ps1 -FilePath <xlsx> -RowsJson <json> -ExpectedCount <n>` — verifica que la tabla
  tenga exactamente `n` filas antes de añadir (evita escribir sobre un estado inesperado), carga filas con
  un arreglo `object[,]` en bloque y las columnas `nit` y `PROVEEDOR` son fórmulas XLOOKUP/VLOOKUP
  (`$nitFormula`, `$provFormula`). Las ediciones, bajas y swaps se hacen por índice de `ListRow`, buscándolo antes
  con `scratch_lookup_*.ps1` / `scratch_find_*.ps1`.
- Si un script falla tras modificar celdas, no guardó nada: reintentar en una sesión de Excel nueva.
- Los scripts son de usar y tirar (nombrados por día/placa/obra). Para un día nuevo, copiar el más cercano
  (`scratch_add_rows_<día>.ps1`, `scratch_lookup_<día>.ps1`) en vez de reescribir.

## Reglas de negocio del despacho (detalle en `memory/`)

- Antes de registrar una obra o material, buscar en `PROGRAMACION` las filas anteriores de ese PROYECTO y copiar
  CLIENTE/ENCARGADO/CONTACTO/CARGUE/DESCARGUE/MATERIAL exactos. CLIENTE = nombre exacto de la tabla `Empresa`.
- Una volqueta de tierra se queda todo el día en la misma obra.
- Asignar placas de forma balanceada semana a semana entre canteras Sahara/Gravas (usar la hoja de balance);
  no sobrecargar siempre TAY157/SNO468/SOR250.
- Arena y Triturado: Villa Vento/Murano → SAHARA; Acento/Turquesa → GRAVAS.
- Sencillas (SM): JYM506, AEB707, INA140, LKH889. El resto es dobletroque (TP) y solo ellos hacen tierra. El tipo
  SM/TP se decide por viaje con el usuario, no se infiere del histórico.
- El usuario manda lo que los operadores realmente hicieron: se concilia lo programado contra lo real.
- Cada día nuevo es un artifact nuevo (panel diario); no sobrescribir el anterior.

## Memoria

`projects/C--Users-Oficina-Volmaco--claude/memory/MEMORY.md` es el índice (un renglón por archivo). Los archivos
`feedback_*` tienen las correcciones del usuario y `project_*` el estado de cada proyecto; léelos antes de
tocar el despacho o la app.
