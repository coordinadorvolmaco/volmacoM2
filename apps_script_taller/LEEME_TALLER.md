# Registro de ingreso y salida de taller (Google Apps Script)

Dos archivos en el proyecto: `Codigo.gs` y `index.html` (Bootstrap 5 desde CDN).

## Hoja `Registro_Taller` (la crea `setup()`)
Folio OT · Fecha y Hora de Ingreso · Placa / Centro de Costo · Conductor / Operador · Lectura actual (Km / Horómetro) · Tipo de Ingreso · Sistema Afectado · Inmoviliza Equipo · Síntoma / Novedad Reportada · Estado OT · Fecha y Hora de Salida · Horas Totales en Taller (Downtime) · Diagnóstico / Trabajo Realizado.
Folio: `OT-YYYYMM-0001`, consecutivo por mes. Horas en decimales (2 cifras). Hora de Colombia.
Columna 14 (v4): `Foto Factura (Drive)` con el enlace de la foto (varias separadas por salto de línea). El conductor (ingreso) o mantenimiento (salida) puede adjuntarla; queda en la carpeta de Drive "Facturas taller Volmaco" (id en la propiedad `CARPETA_FACTURAS`), sin compartir. Requiere el permiso de Drive (se concede al ejecutar `setup()`).
Hojas auxiliares: `PLACAS` (col. A) y `CONDUCTORES` (col. A) alimentan las sugerencias del formulario.

## Instalar / desplegar
1. Hoja de Google nueva + proyecto de Apps Script. Pegar `Codigo.gs` e `index.html` (HTML llamado `index`). Poner el id de la hoja en `SS_ID`.
2. Ejecutar `setup()` una vez y aceptar permisos. Crea la hoja, la CLAVE de mantenimiento y el disparador `revisarEnTaller` (cada 6 h; correo si un vehículo lleva más de 48 h en taller).
3. Implementar > Nueva implementación > Aplicación web: ejecutar como **yo**, acceso **Cualquiera**.
4. Cambios posteriores: Implementar > Administrar implementaciones > lápiz > Nueva versión (la URL no cambia).

## Uso
- Conductor: `URL/exec?placa=ABC123` (QR en la cabina) → pestaña "Ingresar vehículo".
- Mantenimiento: pestaña "Salida de taller"; SIN clave (v3, a pedido del usuario: cualquiera con el enlace puede cerrar OTs). Permite indicar la hora real de salida si se olvidó cerrar la OT.
- App Fleet (solo lectura): `URL/exec?exportar=CLAVE&desde=YYYY-MM-DD` → JSON.

## Reglas
- Hora de ingreso/salida la pone Google; el conductor no la escribe.
- Una placa no puede tener dos OT abiertas.
- Ver CLAVE: ejecutar `verClave()`. Cambiarla: Configuración del proyecto > Propiedades del script > `CLAVE`.
- La hoja no tiene columna de costos: el costo oficial sigue saliendo de la OT/OC de la app.
