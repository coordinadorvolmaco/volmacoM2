---
name: project-volmaco-bonificaciones-conductores
description: "Bonificaciones quincenales de conductores — fuente registro de viajes (Google Sheet), cruce con corte del cliente, regla de cálculo San Marcelo y plantilla"
metadata:
  node_type: memory
  type: project
  originSessionId: 442d09a1-1159-4b82-ac35-9c450cf33e78
  modified: 2026-11-30T15:47:10.573Z
---

Proceso quincenal: cruzar los viajes de cada conductor (por placa y quincena) contra el corte del cliente, enviar a cada conductor su conciliación y después calcular la bonificación.

- **Registro de viajes (conductores):** Google Sheet `1mQP8LLmV_x1SVoD7fFz3x9UHuDnmXOX3bSjzX2tUM_8`, gid 1026320579; se descarga con `/export?format=csv&gid=...` (es público). Columnas clave: Placa, Fecha del viaje, Proyecto / Obra, N° de recibo, Recibo en Foto (lectura de la foto), Estado Auditoría, Documento (cédula), ID de envío.
- **Cruce por vale:** comparar N° de recibo Y Recibo en Foto (los conductores digitan mal; la foto suele tener el número correcto). El mismo envío puede estar duplicado (mismo vale, distinto ID de envío) — contarlo una vez.
- **Conductor real = cédula del registro**, no el nombre del corte del cliente (en San Marcelo nov-2026 el cliente traía otros nombres en NNL075/NNL076/WOM605). Nombres por cédula en hoja COND de la plantilla.
- **Plantilla:** `C:\Users\CRCNA\Downloads\20. BONIFICACIONES 16 AL 31 DE OCTUBRE.xlsx` (hojas COND, INFORME 1 consolidado, PRODUCCION por quincena, SIC TRANS). Bonificación = 10% de TOTAL PRODUCCION.
- **San Marcelo (Vía Caracolí Sexta–Malambo, Barranquilla, cliente Consorcio San Marcelo 010):** producción = m³ × km × $750 (plantilla oct), aunque el corte del cliente usa tarifa $850. Km = abscisa/1000 + 2,9 (Tramo 1) / 13,8 (Sexta Entrada) / 53 (CONSIPE).
- Primer cruce hecho: 1–15 nov 2026 → `C:\Users\CRCNA\Downloads\CRUCE SAN MARCELO 1-15 NOVIEMBRE 2026.xlsx` (bonificación total $5.064.125; vale 17061 LKM418 pendiente de soporte).

- **Llenar CONDUCTOR/CEDULA de la hoja PRODUCCION:** cruzar #INT RECIBO + PLACA contra el registro (recibos con prefijo tipo `COLVIT0101-W-0015070` → comparar solo dígitos sin ceros). Trabajar en copia `... - CONDUCTORES.xlsx`. Regla del usuario: lo de cada conductor según el registro; **cualquier duda → dejar en blanco** (nota en Columna1) y listarla. La hoja de nov trae #N/A pegados en CEDULA (no son fórmulas). Hoja extra "DIFERENCIAS" con filas sin conductor + viajes registrados que no están en la bonificación. 1–15 nov hecho el 30/11/2026.

**Why:** el usuario paga bonificaciones por quincena y necesita conciliar con cada conductor antes de pagar.
**How to apply:** para una nueva quincena, repetir el cruce con el corte nuevo; confirmar con el usuario si el valor unitario sigue en $750. Excel por COM: hacer una escritura en bloque de "calentamiento" antes de escribir texto (bug de PowerShell 5.1 que fija Value2 como String) y usar NumberFormatLocal. Relacionado: [[project-volmaco-despacho-diario]].
