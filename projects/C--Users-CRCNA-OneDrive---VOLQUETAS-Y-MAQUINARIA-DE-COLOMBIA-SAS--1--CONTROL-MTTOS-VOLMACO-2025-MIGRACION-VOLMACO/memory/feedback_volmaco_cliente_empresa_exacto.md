---
name: volmaco-cliente-empresa-exacto
description: "CLIENTE debe coincidir exacto con la tabla Empresa (si no, el NIT sale \"ahh\"); el usuario abrevia nombres y a veces da nombre de cliente donde yo asumo obra"
metadata:
  node_type: memory
  type: feedback
  originSessionId: e97d5adf-0142-4b48-8128-173309b5dcc2
  modified: 2026-10-02T15:58:38.637Z
---

Antes de escribir CLIENTE en Tabla6, buscar el nombre en la tabla `Empresa` (columna Empresa, con Nit-CC) y usar el texto exacto. Si no coincide, la fórmula NIT devuelve "ahh".

**Why:** el 2026-10-02 el usuario dijo "cliente es GIN45" y en Empresa es "CONSORCIO GIN 45". Además "Cálculo y Construcciones" era el cliente "CALCULO Y CONSTRUCCIONES S.A.S" y el proyecto es "CORAZON TANQUES EPM" (encargado JUAN CAMILO, contacto 3176757301, cargue CONDOR, descargue TANQUE EPM). Yo lo había registrado como proyecto nuevo y tuve que corregirlo.

**How to apply:**
- Cuando un nombre del cuaderno no aparezca como proyecto en el histórico, buscarlo también como cliente en Empresa y mirar qué proyectos tiene ese cliente.
- Si el usuario dice "no le pongas contacto", dejar CONTACTO vacío y no copiar el de otra obra del mismo cliente.
- Para convenciones usar las filas más recientes del mismo proyecto (por ejemplo CEMCA/Fábricas Unidas en septiembre es "AMPLIACION FABRICAS UNIDAS", cargue CEMCA y descargue CONASFALTOS para escombro), no las de meses atrás.
- Placas del cuaderno que no existan en la tabla Vehiculos (por ejemplo SNO428) probablemente son lectura errada de una placa de la flota (SNO468 o SRO428); asumir la habitual de la obra y avisar.
