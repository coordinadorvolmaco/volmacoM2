---
name: volmaco-flujo-multiplaca
description: Estado y bloqueos técnicos del flujo Power Automate de despacho multi-placa/multi-material de Volmaco (Cóndor San Javier / Santa Rita)
metadata: 
  node_type: memory
  type: project
  originSessionId: 22564a68-a392-4734-a41d-4b00c52455e8
  modified: 2026-09-25T01:22:42.860Z
---

Flujo: "Cuando se envía una respuesta nueva -> Obtener los detalles de la r..." (Flow ID `fe178ff4-a358-44d3-a02c-c519c0bd92e1`, entorno `Default-a7dc256a-ba73-455a-90f6-9e56ba628c7c`, editor clásico `?v3=false`). Envía autorizaciones de despacho de cantera (Cóndor/San Javier o Santa Rita) tras aprobación del coordinador.

**Objetivo en curso:** permitir que un solo número de VM cubra varias placas, cada una con su propia cantidad y material (formato por línea: `PLACA-CANTIDAD-MATERIAL`, ej. `ABC123-2-ARENILLA`).

## Estado actual (2026-09-24): correo con tabla HTML — COMPLETO Y PROBADO

El Office Script se reescribió por completo (una sola línea, ver sección de bugs de Monaco más abajo) para devolver JSON (`{vm, filas:[{fechaDesde,obra,nOrden,placa,material,cantidad}]}`) en vez de solo el VM como string plano. Se agregaron, en AMBAS ramas, justo después de "Ejecutar script"/"Ejecutar script 2": **"Análisis del archivo JSON"** (Contenido = pill `result`, Esquema autogenerado con "Generar desde la muestra") → **"Crear tabla HTML"** (Desde = pill `filas`, Columnas = Personalizado con Encabezado/Valor: FECHA DESDE→fechaDesde, OBRA→obra, N° ORDEN→nOrden, PLACA→placa, MATERIAL→material, CANTIDAD→cantidad).

El cuerpo de "Enviar correo electrónico (V2)" (ambas ramas) se reescribió como: "¡Cordial saludo!" + "Amablemente envío la autorización de despacho de material, orden # [pill vm], de acuerdo a la siguiente información:" + la tabla. **Técnica clave:** el pill "Salida" de "Crear tabla HTML" se insertó usando el botón "</>" (vista de código/HTML crudo) del editor de Cuerpo, posicionando el cursor justo antes de `</p>` — insertarlo directamente en modo enriquecido (WYSIWYG) sin este paso probablemente lo habría escapado como texto literal en vez de renderizar como tabla real.

El usuario decidió explícitamente **no** agregar el logo de Volmaco al correo (no hay URL pública disponible para la imagen) — dejarlo así, no volver a ofrecerlo salvo que el usuario lo pida.

**Probado end-to-end de forma segura:** se envió una respuesta real al Form ("Solicitud de despacho - Cantera", 2 placas) y, al llegar la aprobación, se **rechazó** (protocolo estándar de pruebas de este proyecto, ver [[feedback_persistencia_proteccion]] y la instrucción permanente del usuario de nunca dejar que una prueba llegue a enviar correo real a una cantera). Orden real del flujo: "Iniciar y esperar una aprobación" corre ANTES que "Ejecutar script"/"Análisis del archivo JSON"/"Crear tabla HTML"; estos tres sí se ejecutan siempre (incluso si se rechaza), y solo la Condición 2/3 posterior decide si se envía el correo. Por eso rechazar la aprobación permite inspeccionar la salida real de "Crear tabla HTML" en el historial de ejecuciones sin que el correo se envíe jamás. La salida verificada fue exactamente la tabla esperada con las 6 columnas y ambas filas de placas correctas (probado con VM5729, placas TDW038-3-ARENILLA y SOR250-5-RECEBO).

## Formulario en vivo

URL de respuesta del Form "Solicitud de despacho - Cantera": `https://forms.office.com/pages/responsepage.aspx?id=aiXcp3O6WkWQ9p5WumKMfHm1xsqN-opGsfeZRIjGj_lUOU9VVTc3MDgyN043SkZBTzFZTzM5MUlZMy4u` (encontrado navegando a forms.office.com → "Mis formularios", ya que Microsoft Forms bloquea abrir el formulario en pestaña nueva desde el navegador embebido de Claude; el id se extrae del atributo `id="form-item-<id>"` del tile en el DOM).

Aprobaciones pendientes/histórico: `https://make.powerautomate.com/environments/Default-a7dc256a-ba73-455a-90f6-9e56ba628c7c/approvals/received` (o `/history`). Para rechazar: seleccionar la fila (checkbox), en el panel "Responder" abrir el desplegable "Elija su respuesta" → "Rechazar" → "Confirmar".

## Bugs del editor Monaco de Office Scripts descubiertos 2026-09-24

**Bug de duplicación de líneas al escribir código multi-línea:** usar la acción `type` con texto que contiene saltos de línea (`\n`) reales, combinado con el auto-cierre de llaves/auto-indentado de Monaco, duplica sistemáticamente líneas en blanco/basura (un script de ~75 líneas terminaba con ~86-90 líneas y un error de compilación "Declaration or statement expected"). **Solución que eliminó el bug por completo: escribir el script entero como UNA SOLA LÍNEA** (sin ningún `\n` en el texto tecleado, separando sentencias con `;`). Verificar con `Ctrl+End` que el archivo tiene exactamente 1 línea antes de ejecutar.

**Bug de texto invisible:** tras un reemplazo grande, partes del código pueden verse completamente en blanco (no es solo "envuelto", el cursor con `End` no se mueve ni hace scroll horizontal, dando la falsa impresión de líneas vacías). Confirmado que el texto SÍ estaba ahí con `Ctrl+A` (la selección resaltada en azul mostraba anchos variables sobre las líneas "en blanco") — era texto blanco sobre fondo blanco, no contenido faltante. Se resolvió solo al reemplazar el archivo completo de una vez.

**Inestabilidad severa del panel de Excel Online/Office Scripts:** causada por el usuario teniendo el mismo archivo Excel abierto en otra pestaña/sesión (contención de coautoría) — confirmado explícitamente por el usuario, se resolvió por completo al cerrar la otra pestaña.

## Bug de plataforma descubierto (crítico)

En este flujo específico, **cualquier expresión escrita manualmente que empiece con `@`** (necesaria para `split()`, `concat()`, `trim()`, etc.) se guarda duplicada como `@@`, rompiendo la evaluación en tiempo de ejecución. Confirmado con la prueba mínima posible (`@1` se guarda como `@@1`), verificado con "Inspeccionar código" (JSON crudo), no solo con lo que se ve en pantalla (el editor visual puede mostrar `@` simple mientras el JSON real tiene `@@`).

**Afecta:** el selector de "Aplicar a cada uno" (foreach), el campo "Valor" de "Inicializar variable", y las columnas de "Agregar una fila a una tabla" (Columna3/PLACA/CANTIDAD en ambas ramas). Es decir, **todas las fórmulas escritas a mano en este flujo durante las sesiones de rediseño multi-placa están rotas**, incluidas las de la rama Santa Rita aunque no se hayan tocado en esta sesión (se escribieron con el mismo método en sesiones previas).

**No afecta** al flujo original de una sola placa (usaba referencias directas a campos del formulario — "pills" — sin fórmulas escritas a mano), así que las autorizaciones normales siguen funcionando.

**Única solución encontrada que sí funciona:** referencias "pill" puras (sin ningún texto tecleado alrededor) — ej. apuntar "Aplicar a cada uno" directamente a una variable (`PlacasArray`) sin escribir nada más en el campo. Cualquier mezcla de texto tecleado + `@` reproduce el bug, sin excepción, probado con: tecleo directo, pegar por portapapeles, envolver con `@{...}`, insertar el pill y escribir texto alrededor.

Ver [[feedback_persistencia_proteccion]] para patrones relacionados de edición de flujos.

## Solución elegida: Office Script

En vez de pelear con las fórmulas de Power Automate, la lógica de parseo (dividir el texto de placas y escribir las filas en Excel) se movió a un **Office Script (TypeScript)** en el archivo Excel, invocado desde Power Automate con la acción "Ejecutar script" (parámetros pasados como pills puros, sin necesidad de escribir `@`).

- El script ya está creado y guardado en el archivo Excel (visible en "Este libro" dentro del panel "Scripts de Office"), con nombre por defecto "Script" (pendiente renombrar a algo descriptivo).
- Recibe: `nombreTabla`, `nombreColumnaOrden`, `placasTexto`, `cliente`, `cantera`, `fechaDesde`, `obra`. Calcula el próximo VM buscando el máximo existente en la columna de orden, parsea cada línea `PLACA-CANTIDAD-MATERIAL`, agrega las filas con `table.addRows(-1, ...)` y devuelve el nuevo VM como string.
- **Pendiente:** conectar este script a la acción "Ejecutar script" en AMBAS ramas (San Javier: tabla `Tabla245`, columna `Columna3`; Santa Rita: tabla `Tabla2456`, columna `N° ORDEN`), eliminar las acciones viejas rotas ("Enumerar las filas de una tabla", "Aplicar a cada uno", "Agregar una fila a una tabla" en cada rama), y actualizar las referencias de VM en "Iniciar y esperar una aprobación" y "Enviar correo electrónico" para usar la salida del script en vez del `@concat(...)` roto.

## Descubrimiento clave: por qué "Guardar" parecía no funcionar

**"Guardar" en este editor RECHAZA silenciosamente el guardado si el flujo tiene errores de validación** (los que muestra "Comprobador de flujo", ej. referencias rotas a una acción eliminada) — en vez de mostrar un mensaje de error, simplemente abre el panel "Comprobador de flujo" y no persiste nada. Esto se confirmó de forma concluyente: tras eliminar "Enumerar las filas de una tabla" (que dejaba 2 errores de referencia rota en "Iniciar y esperar una aprobación" y "Enviar correo electrónico"), CADA clic en "Guardar" (probado >10 veces, incluyendo clic directo, doble-clic, clic por referencia de accesibilidad, e incluso `button.click()` invocado por JavaScript directamente sobre el botón real del DOM) abrió el panel de errores en vez de guardar. En cuanto se eliminaron las dos referencias rotas (dejando el Comprobador en "0 errores, 0 advertencias"), el SIGUIENTE clic en "Guardar" en la MISMA posición funcionó de inmediato y mostró "Su flujo está listo para usarse", confirmado además recargando la página.

**Conclusión práctica: nunca eliminar una acción de la que otras acciones dependen (referencias/pills) sin antes o inmediatamente después limpiar esas referencias rotas.** Si vas a eliminar "Enumerar las filas de una tabla" / "Agregar una fila a una tabla", ve primero a "Iniciar y esperar una aprobación" (campo Detalles) y "Enviar correo electrónico" (campo Cuerpo) y quita el pill roto (ej. `concat(...)` con la "x" de la burbuja) ANTES de intentar guardar — así el Comprobador de flujo queda en 0 errores y "Guardar" funciona en el primer intento. No hace falta rellenar el valor correcto en ese momento (se puede dejar vacío temporalmente), solo quitar la referencia rota.

Lo que antes se documentó como "bug de framebuffer/coordenadas desincronizadas" (clics en la barra de herramientas activando el botón vecino) **era en realidad este mismo comportamiento** — el clic en "Guardar" SÍ acertaba, solo que abría el Comprobador de flujo en vez de guardar, dando la falsa impresión de haber activado el botón equivocado.

## Estado guardado actual (checkpoint estable, 0 errores en Comprobador de flujo) — actualizado 2026-09-18 (AMBAS RAMAS COMPLETAS)

- **Rama San Javier: COMPLETA Y GUARDADA.** Secuencia: Condición → "Iniciar y esperar una aprobación" → **"Ejecutar script" (nuevo, totalmente configurado)** → "Condición 2" → "Enviar correo electrónico (V2)".
- "Ejecutar script" (San Javier) config final: Ubicación=SharePoint Site - VolmacoFiles, Biblioteca=DIRECCION TECNICA, Archivo=.../DESPACHO MATERIAL EL CONDOR/AUTORIZACION DE DESPACHO.xlsx, Script=Script. Parámetros: `nombreTabla`="Tabla245" (literal), `nombreColumnaOrden`="Columna3" (literal), `placasTexto`=pill "Placas y cantidades", `cliente`=pill "Cliente", `cantera`="CONDOR SAN JAVIER" (literal), `fechaDesde`=pill "Fecha desde", `obra`=pill "Obra". Guardado confirmado ("Su flujo está listo para usarse"). El campo Cuerpo del correo tiene el pill de salida ("result") de "Ejecutar script" conectado en "N Orden:".
- **Rama Santa Rita: COMPLETA Y GUARDADA (terminada 2026-09-18).** Misma secuencia: Condición → "Iniciar y esperar una aprobación 2" → "Ejecutar script 2" → "Condición 3" → "Enviar correo electrónico (V2) 2". Acciones rotas viejas (`Enumerar las filas de una tabla 2`, `Aplicar a cada uno 2`) ya estaban eliminadas de una sesión anterior; "Ejecutar script 2" ya estaba insertado y con los 7 parámetros llenos salvo `obra`, que se completó esta sesión.
- "Ejecutar script 2" (Santa Rita) config final: mismo archivo Excel que San Javier (es el mismo libro con dos tablas). Parámetros: `nombreTabla`="Tabla2456" (literal), `nombreColumnaOrden`="N° ORDEN" (literal), `placasTexto`=pill "Placas y cantidades", `cliente`=pill "Cliente", `cantera`="SANTA RITA" (literal), `fechaDesde`=pill "Fecha desde", `obra`=pill "Obra".
- Se encontró y arregló un **error de validación que bloqueaba "Guardar"**: el campo "Detalles" de "Iniciar y esperar una aprobación 2" tenía un pill roto `concat(...)` en su placeholder "N Orden:" (referencia a la acción eliminada `Enumerar_las_filas_de_una_tabla_2`, el mismo patrón ya documentado abajo pero esta vez en el campo Detalles de la aprobación, no en el correo). Se quitó el pill roto (se dejó "N Orden:" sin valor ahí, igual que en San Javier — no es crítico porque en ese punto del flujo el VM todavía no existe).
- El campo Cuerpo de "Enviar correo electrónico (V2) 2" quedó con el pill de salida ("result") de "Ejecutar script 2" conectado, con el texto final: `...Material: [Material] |N Orden[result]: Placas y cantidades: [pill]`. Nota: queda un carácter "|" suelto y cosmético justo antes de "N Orden" (residuo de una edición de texto fallida) y falta un espacio entre "Orden" y el pill — ambos son puramente visuales, no afectan el valor del VM que llega a la cantera. Pendiente arreglar si se quiere prolijidad, no bloqueante.
- **Verificado con recarga completa de página**: los 7 parámetros de "Ejecutar script 2" y el Cuerpo del correo persistieron correctamente. Comprobador de flujo en 0 errores tras el arreglo.

## RESUELTO (2026-09-18): "Ejecutar script" no mostraba los parámetros — causa raíz real

**Causa raíz real, encontrada el 18 de sept:** el script que Power Automate veía NUNCA fue nuestro código — seguía siendo la plantilla de ejemplo por defecto de Office Scripts (`function main(workbook) { ... selectedCell.getFormat().getFill().setColor("yellow") ... }`, con un solo parámetro `workbook`). Todos los "arreglos de sintaxis" de la sesión anterior (17 sept) se hicieron sobre un buffer del editor que **nunca se persistió** al script real guardado en el libro — probablemente porque nunca se hizo clic explícito en el ícono de Guardar (disquete) del panel "Scripts de Office" tras escribir el código, solo se usó "Ejecutar" (▷) para probarlo, lo cual NO persiste el contenido de forma duradera en todos los casos.

**Cómo se detectó:** al reabrir "Scripts de Office" → "Todos los scripts" → pestaña "Recientes" → "Editar", el código mostrado era la plantilla amarilla de ejemplo, no el código multi-placa. Esto explicaba perfectamente por qué Power Automate nunca detectaba parámetros: literalmente no existían en el script guardado.

**Solución:** reescribir el script (misma técnica de selección total + `type`, ver abajo), y esta vez hacer clic EXPLÍCITO en el ícono de guardar (disquete, junto al ícono de deshacer/rehacer en la barra del editor de script) inmediatamently después de que "Ejecutar" confirme 0 errores. Verificar la persistencia real cerrando el panel (flecha "Todos los scripts") y volviendo a abrir "Editar" — si el código correcto sigue ahí, quedó guardado de verdad.

**Una vez el script quedó realmente guardado, Power Automate mostró los 7 campos de parámetros inmediatamente** al volver a seleccionar "Script" en el desplegable de la acción "Ejecutar script" (no hizo falta renombrar el script, ni tocar la conexión, ni esperar caché — el bloqueo NUNCA fue de Power Automate).

**Lección para cualquier Office Script futuro en este proyecto: después de escribir/editar código, SIEMPRE hacer clic explícito en el ícono de Guardar del editor y verificar reabriendo el script desde cero, antes de asumir que quedó persistido.**

## Bug del editor de Office Scripts: escribir `}` standalone lo duplica

Al reescribir el script completo (seleccionar todo + escribir el reemplazo con la técnica de abajo), el texto en bloque se inserta correctamente, PERO si se escribe un carácter `}` suelto como acción independiente (ej. para corregir el final del archivo), el editor lo duplica (aparecen dos `}}` en vez de uno). Los intentos de borrar el carácter sobrante con teclas individuales (`Backspace`, `Delete`, incluso con una selección de un solo carácter vía `shift+Left`) **no tuvieron ningún efecto visible**, pese a que el clic había posicionado el cursor correctamente — las pulsaciones de tecla sueltas parecen no llegar de forma fiable al editor en ciertos estados.

**La única técnica que funcionó**: usar `triple_click` sobre la línea para seleccionar TODO su contenido (selección real, visible en azul), y luego usar la acción de "escribir texto" (`type`) para reemplazar la selección con el contenido correcto (ej. escribir `}` una sola vez sobre una selección de `}}`) — igual que reemplazar toda la selección de una vez funciona de forma consistente, mientras que pulsaciones de tecla individuales (Backspace/Delete/flechas) no.

**Método completo que sí corrigió el error de sintaxis** (error era "[76,1] Declaration or statement expected" / "'}' expected" alternando según el intento):
1. Seleccionar todo el archivo: clic al inicio de la línea 1 + `Home`, luego arrastrar la barra de scroll vertical hasta el final + `shift+click` al final de la última línea + `shift+End`.
2. Escribir el código completo de reemplazo con `type` (esto NO duplica llaves cuando van embebidas en un bloque grande de texto — solo se duplican cuando se escribe una `}` como acción aislada).
3. Ejecutar el script (botón ▷) para verificar el error exacto y la línea.
4. Si sobra o falta exactamente una llave al final (típico: la última línea del archivo), usar `triple_click` en esa línea + `type` con el contenido corregido (no usar teclas sueltas).
5. Repetir ejecución hasta 0 errores.

**Nota para diagnóstico rápido:** desactivar el ajuste de línea (Configuración del editor → "Ajuste automático de línea" → "Desactivado") ANTES de intentar depurar visualmente — con el ajuste activado, la indentación progresiva que introduce el auto-indentado del editor empuja el código muy a la derecha y las líneas "parecen vacías" (hay que desplazar horizontalmente para verlas), hasta el punto de hacer casi imposible ubicar visualmente una línea de error.

## Técnica que sí funciona para clics fallidos en la barra de herramientas

Cuando un clic de coordenadas en la barra de herramientas parece "no hacer nada" o activar el botón equivocado de forma consistente, antes de sospechar de un problema de coordenadas, **revisar si el Comprobador de flujo tiene errores** — probablemente "Guardar" los esté bloqueando silenciosamente (ver arriba). Si de verdad hace falta un clic fiable en un botón puntual, usar `javascript_tool` para ubicar el botón por su `aria-label` exacto y llamar `.click()` directamente sobre el elemento visible (`offsetParent !== null`), evitando así cualquier problema de mapeo de coordenadas.

Insertar una acción nueva al PRINCIPIO de una rama (antes de su primera acción) no tiene un "+" directo en este editor (ni con hover ni con clic) — hay que insertarla usando el "+" que aparece DESPUÉS de la primera acción existente de la rama, y luego (si el orden importa) arrastrarla (drag) a su posición correcta. Esto último aún no se ha probado con éxito esta sesión.

## Inestabilidad de servicio observada en sesiones previas (2026-09-17, primera mitad)

Excel Online mostró errores 503 (Service Unavailable) repetidos y hubo pérdida de cambios no guardados al recargar. Gran parte de lo que parecía inestabilidad de la plataforma en esa sesión probablemente era en realidad el mismo problema de "Guardar bloqueado por errores de validación" documentado arriba, no necesariamente degradación real de Microsoft 365 — pero vale la pena seguir atento al patrón de errores 503 genuinos si reaparecen.

**Cómo retomar la próxima vez:** ambas ramas (San Javier y Santa Rita) están completas y guardadas (ver arriba, actualizado 2026-09-18). Lo único pendiente de este rediseño es: (1) opcionalmente prolijar el "|" suelto y el espacio faltante antes del pill "N Orden" en el Cuerpo del correo de Santa Rita (cosmético, no bloqueante). (2) Probar el flujo end-to-end para ambas ramas — **respetando siempre la instrucción explícita del usuario de NUNCA dejar que una prueba llegue a enviar un correo real a las canteras**; detener la prueba en o antes del paso de aprobación. (3) Tareas mencionadas en sesiones previas y aún no abordadas: actualizar la etiqueta de la pregunta del Microsoft Form para reflejar el formato `PLACA-CANTIDAD-MATERIAL` por línea, y quitar/reutilizar la pregunta suelta de "Material" ya que ahora es por placa.

## Bugs de edición de texto enriquecido descubiertos (campos Cuerpo/Detalles con pills mezclados) — 2026-09-18

Insertar un pill de contenido dinámico en medio de texto ya existente (no en un campo vacío) dentro de los campos ricos "Cuerpo" (correo) o "Detalles" (aprobación) es **extremadamente frágil** cuando hay pills previos cerca del punto de inserción. Síntomas observados repetidamente esta sesión al intentar insertar el pill "result" de "Ejecutar script 2" en medio de "N Orden:  Placas y cantidades:":

- **Clic de coordenadas para posicionar el cursor no es preciso**: el mismo clic (mismas coordenadas relativas al texto) puede aterrizar 1-3 caracteres antes/después de lo esperado, partiendo palabras a la mitad (ej. "Orden:" → "Or:den").
- **Doble-clic para seleccionar una palabra es peligroso cerca de un pill**: si la palabra está pegada (sin espacio) a un pill adyacente, el doble-clic puede extender la selección para incluir el pill completo, y escribir encima lo borra sin aviso.
- **Insertar un pill con una selección de texto activa reemplaza esa selección** (comportamiento estándar de rich text) — si una selección quedó "colgada" de un paso anterior (ej. tras un `Left` que no la colapsó como se esperaba), el siguiente clic en un botón de pill del panel de contenido dinámico borra lo seleccionado y pone el pill ahí, no en el cursor donde se pensaba.
- **Las capturas de pantalla (screenshot) de este campo específico pueden quedar "congeladas"** (mostrar el estado previo) hasta que ocurre un clic de "blur" (perder foco) en un punto seguro y alejado del campo — `get_page_text` SIEMPRE refleja el estado real y debe usarse como fuente de verdad para verificar antes de seguir editando, no la captura visual.
- **Un clic que aterriza sobre un botón del panel de contenido dinámico que quedó con foco de teclado, seguido de `type` con un espacio, puede activar ese botón** (Space activa un `<button>` enfocado en HTML estándar) e insertar un pill no deseado (ej. "Resumen de las respuestas") en vez de escribir un espacio en el texto.

**Técnica que sí funcionó de forma confiable, al final:** en vez de intentar insertar el pill quirúrgicamente en el punto exacto, (1) seleccionar con `left_click_drag` (arrastre real, no doble-clic) todo el tramo de texto dañado/ambiguo y reemplazarlo por texto plano limpio escribiéndolo con `type` (esto sí es confiable), dejando el campo en un estado de texto plano conocido y verificado con `get_page_text`; (2) hacer un **único clic simple** (sin arrastre, sin doble-clic) justo en el punto donde debe ir el pill; (3) inmediatamente después, sin ninguna acción intermedia, usar `find` para obtener una ref fresca del botón del pill deseado en el panel de contenido dinámico y hacer clic en esa ref; (4) verificar el resultado con `get_page_text` (no con captura de pantalla) antes de continuar. Aun así, el resultado puede no ser pixel-perfecto (puede faltar un espacio o sobrar una palabra suelta) — para un texto de correo esto es aceptable si el valor del pill en sí es correcto; no vale la pena perseguir la prolijidad exacta a costa de mucho tiempo, dado el patrón de fragilidad de este editor.

## Técnica de edición que sí funciona en editores de código embebidos (Office Scripts)

Los atajos de teclado estándar (Ctrl+A, Ctrl+Home, Ctrl+Shift+End) **no funcionan de forma fiable** dentro del editor Monaco embebido de Office Scripts en este entorno — quedan capturados por la app contenedora o no seleccionan nada. Lo único que funcionó de forma reproducible fue **clic-y-arrastre real con el mouse** (`left_click_drag`) desde el inicio hasta el final del texto a reemplazar, seguido de escribir el reemplazo completo. Aplica también como respaldo en los campos de expresión de Power Automate si el truco habitual de triple-clic falla.
