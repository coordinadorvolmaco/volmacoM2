---
name: volmaco-archivo-ubicacion
description: "BSDT_PROGRAMACION2026.xlsx a veces desaparece de la ruta local y reaparece en OneDrive (incluso como \"- copia\"); cómo elegir la versión vigente y trabajar"
metadata:
  node_type: memory
  type: project
  originSessionId: e97d5adf-0142-4b48-8128-173309b5dcc2
  modified: 2026-10-02T15:58:33.340Z
---

La carpeta local `Documents\PAGINA\PROGRAMACION DIARIA` ha desaparecido más de una vez (2026-09-23 y 2026-10-02), porque el usuario mueve/copia el archivo a OneDrive (`OneDrive - VOLQUETAS Y MAQUINARIA DE COLOMBIA SAS\Documentos\PAGINA\PROGRAMACION DIARIA`).

**Why:** el archivo principal en OneDrive puede quedar viejo mientras la versión más reciente aparece como `BSDT_PROGRAMACION2026 - copia.xlsx` en la misma carpeta (el usuario pega la local con "conservar ambos"). El 2026-10-02 el principal tenía 6443 filas con datos viejos y el " - copia" tenía todo (6450).

**How to apply:**
- Si falta el archivo local: listar la carpeta de OneDrive, comparar fecha y tamaño, y mirar las últimas filas (copiar a scratchpad y abrir de solo lectura) antes de elegir.
- No abrir con COM directo desde OneDrive (da RPC_E_CALL_REJECTED). Copiar a la ruta local y trabajar ahí.
- No copiar de vuelta a OneDrive: lo hace el usuario. Decirle cuál archivo es el vigente.
- Si un script de escritura falla con error de conversión tras modificar celdas, no guardó nada. Reintentar en una sesión de Excel nueva y separar modificaciones de altas de filas.
- Existe `_backups_claude` en esa carpeta de OneDrive con respaldos del 2026-09-21.
