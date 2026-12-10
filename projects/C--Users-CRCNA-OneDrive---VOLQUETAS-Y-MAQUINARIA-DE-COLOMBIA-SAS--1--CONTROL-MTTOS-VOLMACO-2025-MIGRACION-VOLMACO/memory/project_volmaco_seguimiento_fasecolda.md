---
name: project_volmaco_seguimiento_fasecolda
description: "Seguimiento mensual de valores Fasecolda de la flota (Excel en OneDrive), cómo consultarlos y regla de ajuste de póliza si el total baja"
metadata:
  node_type: memory
  type: project
  originSessionId: 6b434ebd-ed00-4fb2-b8cc-c087697c1220
  modified: 2026-11-11T19:35:10.987Z
---

Archivo mensual: `...\CONTROL MTTOS VOLMACO 2025\SEGUIMIENTO VALORES FASECOLDA\Seguimiento mensual Fasecolda - <MES> 2026.xlsx` (hoja Inventario, fila 2 encabezados, datos filas 3-35, columnas M..X = Vlr Fasecolda 2026.01..2026.12 en orden; fila 37 Total, 38 Diferencia del período, 39 acumulada). Cada mes se copia el archivo anterior con el mes nuevo en el nombre y se llena la columna del mes.

Consulta: la guía https://www.fasecolda.com/guia-de-valores/ corre en un iframe; la búsqueda directa por código es `https://d2eqscyubtix40.cloudfront.net/search?codigo=<CODIGO_FASECOLDA>` (primera columna del Excel), leer con get_page_text (responde 403 pero carga). Pide aceptar términos de uso la primera vez (pedir permiso al usuario). Tomar el valor "Usado" del MODELO de cada placa (2019, 2022, 2024, 2026, 2027...). Escribir con PowerShell/COM sobre copia local.

**Regla del usuario (11/11/2026):** si hay CUALQUIER variación negativa en el valor total del parque automotor (fila "Diferencia del período" < 0), hay que hacer petición de ajuste del valor promedio de la póliza y enviar correo. Nov-2026: variación 0, no aplicó (oct-2026 fue -532.200.000 por TLK 688,4M→599,7M).

**Why:** el valor asegurado debe seguir al valor comercial; si baja, ajustar la póliza.
**How to apply:** tras llenar el mes, revisar la diferencia; si es negativa, redactar el correo (borrador en Outlook) y pedir confirmación y destinatario antes de enviarlo. Nota: la fórmula Total suma X4:X35 y excluye la fila 3 (JYM506), pendiente de corregir.
