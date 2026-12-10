---
name: project-volmaco-informe-comite-mensual
description: "Informe mensual de comité (Dirección Operativa y Mantenimiento): generador node que lee 3 Google Sheets + 2 Excel y produce el PPTX del mes"
metadata:
  node_type: memory
  type: project
  originSessionId: 3d55737d-c231-43b0-9948-42dfaf1b74a3
  modified: 2026-11-05T15:59:48.998Z
---

Informe mensual para comité de flota propia, presenta Juan de Dios Atehortua Duque. Un PowerPoint por mes, estilo nuevo (no copia el de mayo).

**Generador:** `C:\Users\Oficina Volmaco\Documents\PAGINA\INFORMES COMITE\generar_informe.js` → `node generar_informe.js 2026-10 .` (pptxgenjs + xlsx en esa carpeta). Salida `Informe_Gestion_<Mes><Año>.pptx`.

**Fuentes (se leen solas):**
- Google Sheets públicos por CSV: horas SANY `1idV808M…`, combustible `1Q9QamPy…`, viajes `1mQP8LLm…` (viajes y horas solo desde oct-2026; combustible desde may).
- Excel producción `OneDrive\Documentos\500listadoPendientePorFacturarConsol.xlsx` (hoja 2, filtrar Propietario = VOLMACO SAS, valor = ValorTotaCliente, fecha Texto135 es serial Excel).
- Excel documentos `…\5.8 D.CARROS\0. VEHÍCULOS PROPIOS\Vehículos Propios (1).xlsx` (SOAT, RTM, póliza, licencias).

**Why:** el usuario quiere ver mes a mes todo lo que se hizo; mantenimiento/inventario/disponibilidad no están en esas fuentes (BD local llega a jul-2026; falta respaldo de producción).

**How to apply:** antes de regenerar un mes, confirmar que el listado de producción de ese mes esté cargado (oct-2026 estaba en 12 %: 276 de 2.292 viajes). Septiembre de combustible también venía incompleto.
