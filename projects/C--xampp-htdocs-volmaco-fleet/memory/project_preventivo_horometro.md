---
name: project-preventivo-horometro
description: Preventivo (aceites) mide por km Y por horas entre cambios; horómetro registrable; segunda frecuencia opcional (v338)
metadata:
  node_type: memory
  type: project
---

**Pedido (3-dic-2026):** en el Programa de Mantenimiento Preventivo registrar también el horómetro e identificar las horas entre un cambio de aceite y otro, midiendo por km y por horas.

**Hecho en v338 (`app.js?v=316`, sin tocar el PHP):**
- `_prevGetEstAceite` guarda en cada cambio km Y horómetro (`kmV`/`hrV`). Devuelve además `usadoKm`/`usadoHr` (desde el último cambio), `porKm`/`porHr`, `rige`, `dosMedidas`. Registros viejos de volquetas con horómetro = km (de `_prevConfirmarOT`) se ignoran como horas.
- Segunda medida opcional: en «⚙️ Ajustar frecuencias» cada aceite tiene «y también cada __ (otra unidad)» → `DB.prevFrecOverride[k] = {frec, useHr, frec2}`; vence con lo que ocurra primero. La segunda medida solo cuenta con cambios que tengan ese dato real.
- La matriz muestra «↳ km · h desde el cambio» y km/horómetro actual; el detalle de celda trae Δ km, Δ horas, días entre cambios y promedio.
- Nuevo botón «⏱ Km / horómetro» (`openModalLecturaPrev`, guarda en `DB.kmRegistros` con fuente «Preventivo»); el modal «Registrar cambio» precarga el último horómetro (decimales, `decimal(10,1)`); «Crear OT» pide km y horómetro por separado (en maquinaria solo horómetro).

**Why:** el usuario quiere control por horas además de km en volquetas, no solo en maquinaria.
**How to apply:** si piden alertas por horas por defecto, poner `frec2` en `PREV_FREC_DEFAULTS` (hoy no se inventó ninguna frecuencia en horas). Ver [[project-bandeja-facturas-bot]] para el empaquetado de ZIP.

**v339 (hecho, 3-dic-2026, `app.js?v=317`):** a pedido del usuario, (1) se muestra el **tiempo desde el último cambio** («hace 2 meses (63 días)») en la celda y en el detalle (`est.diasDesde`, `_prevHaceTxt`); (2) si un cambio no trae km u horómetro, se toman de las **lecturas del módulo Kilometraje** (y de las OT) más cercanas a la fecha del cambio (`_prevKmEnFecha`, nueva `_prevHrEnFecha`), marcados con «~». Sin ningún registro de cambio no hay fecha que medir: sigue contando desde 0 (compra).

**v340 (hecho, 3-dic-2026, `app.js?v=319`):** el usuario aclaró que quiere ver las **«horas de trabajo del motor»** desde el último cambio (horómetro, no horas de calendario): la celda y el detalle dicen «470 h trabajo motor»; la tabla de historial usa «Horas motor» y «Δ horas motor».
