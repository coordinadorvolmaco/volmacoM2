# Memory Index

- [Volmaco Fleet v58](project_volmaco_fleet_v58.md) — Estado del proyecto v92: Dashboard con selector año, vista Anual 12 meses, comparativo períodos, costo/km
- [Persistencia y protección de ediciones](feedback_persistencia_proteccion.md) — Ediciones manuales NO son sobreescritas por imports ni recargas — protegidas por js_id únicos
- [Flujo multi-placa Volmaco](project_volmaco_flujo_multiplaca.md) — Ambas ramas (San Javier/Santa Rita) completas y guardadas vía Office Script; pendiente solo probar sin enviar correos reales
- [Placa de tierra = una sola obra por día](feedback_placa_tierra_una_obra.md) — una volqueta en tierra se queda todo el día en la misma obra, no se reparte entre obras
- [Despacho diario BSDT_PROGRAMACION2026](project_volmaco_despacho_diario.md) — archivo local, método PowerShell/COM, hoja de balance Sahara/Gravas, flota sencillas vs dobletroque
- [Asignación balanceada Sahara/Gravas](feedback_volmaco_asignacion_balanceada.md) — usar la hoja de balance para no sobrecargar siempre TAY157/SNO468/SOR250
- [Reconciliación diaria de viajes](feedback_volmaco_reconciliacion_diaria.md) — el usuario envía lo que los operadores realmente hicieron; hay que ajustar lo programado contra lo real
- [Placas fijas por obra](project_volmaco_placas_fijas_obras.md) — roster Río Recreo/ICATU y placas disponibles (LKL930) sin obra asignada; GDZ053/LKL930 no están en el archivo de propietarios
- [Paneles diarios como artifacts separados](feedback_volmaco_paneles_diarios.md) — cada día nuevo = artifact nuevo (no sobreescribir), para que el usuario los guarde/archive
- [Ubicación del archivo BSDT](project_volmaco_archivo_ubicacion.md) — la carpeta local desaparece; la versión vigente puede ser el " - copia" en OneDrive; cómo elegir y trabajar
- [ZIP de entrega a Hostinger](feedback_volmaco_zip_hostinger.md) — layout de raíz (index.html/src/api), sin api/config/db.php ni uploads, rutas con "/", subir ?v= (ZIP ÚNICO con db.php de producción y uploads; vigente v278 en OneDrive; migración archiva duplicados, no borra)
- [Arquitectura sync v248–v259](project_volmaco_fleet_sync_v248.md) — v266: consecutivo OC/OT continúa desde el mayor N° real (serie ~42.000, desde 24/08 saltó de 2049 a 41535); v264: Inventario por BODEGA (stock calculado por bodega + tabla inv_traslados + traslados; ZIP v266, migración 107); v263: Llantas (eliminar arreglado: LLANTAS_D es const; salida desde inventario con reversa); v262: Kilometraje con botón Sincronizar Google Sheets (hoja preoperacional): solo la ÚLTIMA lectura de km y horómetro por placa, no el historial; ZIP v266 en OneDrive; v257: lector de PDF afinado con facturas reales (NIT propio 900753930, OCR descartado); v256: escáner de facturas GRATIS (XML/ZIP/PDF digital, src/lector_facturas.js + src/escaner.js; Claude opcional para fotos con clave en api/config/anthropic.php fuera del ZIP); v254: avisos flotantes ya no tapan el botón Guardar, descansos/permisos/vacaciones editables y eliminables (js_id); v253: Personal verificado E2E, estado de conductor al editar, anti doble clic; v252: formularios de edición escapados (_vfA/_vfOpts), proveedores repetidos por NIT; tombstones + outbox + delta sync + migración + guarda de estado + versión por orden + adjuntos unidos + borrado individual con huella + disponibilidad (motor único) + historial de cambios + v251 guardado robusto/botones sin bloqueo (robustez.js, respaldo local); reglas y pendientes
- [Guardado sin bloqueos](feedback_volmaco_guardado_sin_bloqueos.md) — guardar "sí o sí" y ningún botón muerto tras un movimiento; #modal-confirm es compartido, nunca dejarlo disabled
- [CLIENTE exacto de Empresa](feedback_volmaco_cliente_empresa_exacto.md) — usar el nombre exacto de la tabla Empresa (GIN45 = CONSORCIO GIN 45; Cálculo y Construcciones = cliente de Corazón Tanques EPM)









- [Terceros v3 + Panorama nacional](project_volmaco_terceros_v3_panorama.md) — app Apps Script (rutas ?placa/?informe/?panorama/?exportar), sync automática Excel↔hoja con tareas de Windows, modificar viajes desde el informe (v7)
- [Control de taller (Apps Script)](project_volmaco_control_taller.md) — conductores registran ingreso/salida de taller; URL, clave, hoja; falta llenar PLACAS/CONDUCTORES y sync en la app
- [Fotos y adjuntos no se pierden](feedback_volmaco_uploads_no_perder.md) — uploads/ se reemplaza al publicar; v268 los copia a la BD (archivos_respaldo); publicar SIN borrar uploads/ ni db.php; qué hacer si ya se perdieron
- [Seguimiento valores Fasecolda](project_volmaco_seguimiento_fasecolda.md) — Excel mensual, consulta por código vía URL directa, y regla: variación negativa del total → pedir ajuste de póliza por correo
- [Novedades del preoperacional](project_volmaco_preoperacional_novedades.md) — fuente Google Sheet, filtro "sin novedad", formato por placa con km/h, un panel artifact por día
- [Bonificaciones de conductores](project_volmaco_bonificaciones_conductores.md) — registro de viajes (Google Sheet) vs corte del cliente, conductor por cédula, San Marcelo = m³×km×750 y 10 %
- [Informe mensual de comité](project_volmaco_informe_comite_mensual.md) — generador node que lee 3 Google Sheets + 2 Excel (producción, documentos) y arma el PPTX del mes
