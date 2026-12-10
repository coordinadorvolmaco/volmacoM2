---
name: project-firma-juan-de-dios
description: "Firma/aprobación de Juan de Dios (director operativo) sobre las compras de las bandejas de facturas: hecha en v329 con revisión por lote; cómo funciona y qué falta"
metadata:
  node_type: memory
  type: project
  originSessionId: afd3a0b6-51ff-40e1-b55d-feb2e6438fe2
  modified: 2026-12-02T13:26:59.658Z
---

**Proceso real de la empresa (26-nov-2026):** llegan las facturas (electrónicas DIAN o manuales) → se registran y se hace la orden (OC directa u orden de servicio) → **todas** deben quedar firmadas por Juan de Dios, el director operativo → ya firmadas se **imprimen** (orden + factura) y se entregan a la **auxiliar contable**.

**Hecho en v329 (opción B elegida, revisión por lote):**
- Página `por_firmar` («✍ Por firmar», en el grupo Compras) en `bandeja_facturas.js` (`renderPorFirmar`, `pfPintar`, `pfAprobar`, `pfObjetar`, `pfVer`, `pfQuitarFirma`).
- Config `compras_firma`: {usuarioId, nombre, cargo, desde, img (PNG dataURL sin fondo, unos 5 KB)}. La configura solo un administrador con `bfFirmaConfig`; solo aprueba el usuario cuyo id coincide (`soyFirmante`). Las registradas antes de `desde` no piden firma.
- Etapas por factura (`etapa`): porfirmar / objetada → porimprimir (firmada) → entregada. Se guardan en la bandeja: `firma` {por, uid, fecha}, `objecion` {nota, por, fecha}, `entregada` {fecha, por}. Las cotizaciones no se firman: se firma la factura real.
- Las dos bandejas tienen las pestañas ✍ Por firmar / 🖨 Por imprimir / 📁 Entregadas, la etiqueta de etapa en cada fila y «↻ Reenviar a firma» en las objetadas.
- Al imprimir, la orden sale con el bloque de firma (imagen, nombre, cargo, fecha) o «PENDIENTE DE FIRMA». Después de imprimir, la app pregunta si se marcan como entregadas a contabilidad.

**v330 (hecho), firma adjunta de verdad:** al probar la v329 el usuario vio que la firma no quedaba en la factura ni en la orden, porque solo salía al imprimir. Ahora, al aprobar, `generarCopias` → `copiaFirmada` sella la primera hoja de la factura (`sellar`: recuadro «✔ APROBADO» + imagen de la firma + nombre + cargo + fecha, en la esquina con menos tinta), la sube con `upload.php` y la adjunta a la OT (`adjuntos`) o a la OC (`adjuntos`). Queda `it.copiaFirmada` {url, nombre, fecha}. La impresión usa la copia firmada (o sella al vuelo). Las bandejas muestran «📎 ver factura firmada» o «📎 generar copia firmada». Quitar la firma retira la copia de la orden (`_adjQuitados`). El original DIAN no se toca.

**v331–v332 (hecho):** «Por firmar» se adaptó a celular (tarjetas, contadores en una fila con `!important` porque styles.css fuerza las rejillas en línea a 2 columnas, botón de aprobar fijo abajo, 👁 Ver con la foto a lo ancho). Por pedido del usuario pasó a ser una opción propia del menú: **«✍ Aprobaciones»** (`#nav-aprobaciones`, debajo de Dashboard, con contador rojo `#nav-aprob-badge`), más una tarjeta arriba del Dashboard («N compras por firmar · $total»). **Acceso solo para el administrador y el firmante configurado** (`puedeAprobaciones`), sin importar los módulos asignados: el contenedor de `navigate` deja entrar al firmante aunque no tenga el módulo y saca a cualquier otro; `por_firmar` se quitó del catálogo de módulos de Usuarios. A Juan basta con darle el módulo Dashboard.

**v333 (hecho):** al deshacer (`bfDeshacerOT`) o desvincular (`bfDesvincular`/`desvincularOT`) una factura firmada, antes la firma se quedaba pegada. Ahora `confirmaQuitarFirma` avisa (y si estaba entregada a contabilidad, pide avisarle a la auxiliar) y `quitarFirmaDe` borra firma, copia firmada (y su adjunto en la OT/OC), entregada y objeción. Nuevo botón «↩ Volver a pendiente» (`bfVolverPendiente`) para las marcadas a mano con ✔ «ya registrada». Como no tienen datos leídos, quedan descartadas con un motivo para que se vuelva a cargar el archivo.

**v334 (hecho, 2-dic-2026):** el usuario pidió que la firma vaya abajo o donde no modifique la factura. `sellar` ya no dibuja encima: agrega una **franja blanca debajo** (alto ≈ sello + márgenes) con «Aprobación interna · el documento de arriba no fue modificado» y el sello a la derecha; se comprobó que la parte de arriba queda con 0 % de píxeles distintos. `copiaFirmada.v === 2` marca las copias nuevas; las anteriores (sello encima) se ven con «↻ actualizar» (`quitarAdjuntoCopia` + regenerar) y al imprimir se re-sellan al vuelo en vez de usar la vieja.

**Limitaciones conocidas:** sin cambiar el PHP, el permiso de firmar se controla en el navegador (no en el servidor) y la imagen de la firma está en la config que descargan todos los usuarios conectados. Si la orden se edita después de firmada, no vuelve sola a pendiente. Falta que el usuario cree el usuario de Juan en Fleet, le dé solo el módulo «✍ Por firmar», y que un administrador cargue la firma (PNG) en ⚙ Configurar firma.

**Why:** control de quién autoriza cada gasto antes de pasar a contabilidad.
**How to apply:** si piden más seguridad, mover la validación de la firma al PHP (sync.php) con una tabla o columna propia. Ver [[project-bandeja-facturas-bot]].

**v341 (hecho, 3-dic-2026, `bandeja_facturas.js?v=41`):** la franja blanca de v334 agrandaba la hoja y la factura salía muy pequeña al imprimir. Ahora `sellar` (v3, `SELLO_V = 3`) genera una hoja **carta completa** (1700×2200, o apaisada si la factura lo es) con la factura al 100 % ajustada a la hoja y la **firma transparente sin recuadro** abajo a la derecha, con una línea «✔ APROBADO · nombre» y cargo/fecha. Si el margen inferior derecho tiene tinta, la factura se reduce solo lo justo (máximo 20 %). La impresión por lote usa `@page{size:letter}`. Las copias v2 se ven con «↻ actualizar» (regenerar).

**v342 (hecho, 3-dic-2026, `bandeja_facturas.js?v=43`):** nueva opción en ⚙ Configurar firma → «Dónde va la firma»: `pos` = 'abajo' (por defecto, margen inferior derecho) o 'centro' (firma transparente en el centro de la hoja con `multiply`; nombre/cargo/fecha siguen en el margen de abajo). La hoja es carta en ambos casos y la factura no se agranda (solo se reduce lo justo si el margen de abajo tiene tinta). `copiaVigente()` compara `copiaFirmada.pos`: al cambiar la posición, las copias viejas se regeneran con «↻ actualizar».

**v343 (hecho, 3-dic-2026, `bandeja_facturas.js?v=44`):** en ✍ Aprobaciones ya no viene todo marcado: el director **elige** cuáles firma (`SF.sel`; antes `SF.quitar` marcaba todo). Botones «☑ Marcar todas las que se ven» y «☐ Quitar marcas», botón «✔ Aprobar las marcadas (n)» y **filtro por proveedor** (`SF.prov`, clave NIT o nombre; el selector sale de la lista actual con conteo). Cambiar cualquier filtro limpia las marcas, así solo se aprueba lo que está a la vista.

**v344 (3-dic-2026, `bandeja_facturas.js?v=45`):** con `pos: centro` la firma se centra en el medio de la FACTURA (alto real de la factura en la hoja, `hFin`), no de la hoja carta.

**v345 (sello = un solo bloque):** la copia firmada dibuja la firma (PNG transparente) con "✔ APROBADO · nombre" y "cargo · fecha" justo debajo, sin fondo. "En el centro" = mitad de la factura (modo multiply, no mueve ni reduce nada); "Abajo" = esquina inferior derecha (reduce la factura máx. 20 % solo si el margen no está libre). Hoja carta. Hay que pulsar "↻ actualizar" en facturas ya firmadas.

**v359 (10-dic-2026, `bandeja_facturas.js?v=51`) — objeción con conversación:** cuando Juan objeta, quien cargó la factura ya no solo «reenvía»: el botón «✏ Corregir y reenviar a firma» (`bfReenviarFirma`) abre una ventana con la nota del director, un acceso a la orden (`bfAbrirOrden`) y un cuadro obligatorio «¿Qué corrigió?». Se guarda `x.hilo` = [{t:'obj'|'resp', nota, por, fecha}] (historial completo, no se pierde al reenviar ni al aprobar) y `x.correccion` (respuesta abierta). En ✍ Aprobaciones la factura sale con «↻ Corregida: léala antes de firmar» y la conversación; `pfVer` muestra el hilo. Una nueva objeción borra `correccion`; aprobar o quitar firma la limpian. Avisos: el Dashboard muestra a quien carga (no firmante) «N factura(s) objetada(s)» (`#dash-objetadas`) y el menú de las bandejas lleva un número rojo (`.bf-obj-badge`); la tarjeta del director cuenta «N corregida(s)». Las objetadas anteriores a v359 se muestran igual (`hiloDe` las convierte). Sin PHP.
