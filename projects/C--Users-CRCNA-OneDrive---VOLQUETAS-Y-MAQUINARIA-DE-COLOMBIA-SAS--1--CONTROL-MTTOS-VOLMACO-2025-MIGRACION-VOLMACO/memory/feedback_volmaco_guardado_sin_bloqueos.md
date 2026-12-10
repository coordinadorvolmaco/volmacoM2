---
name: feedback-volmaco-guardado-sin-bloqueos
description: "Volmaco Fleet: el guardado debe ser 'sí o sí' y ningún botón puede quedar muerto tras un movimiento; el botón #modal-confirm es compartido — nunca dejarlo disabled"
metadata:
  node_type: memory
  type: feedback
  originSessionId: 1e9a7607-8bfb-402a-93d8-701fc17ca269
  modified: 2026-10-17T13:57:17.407Z
---

El dueño exige (2026-10-13, urgente, "por el momento solo corrige"): (1) todo lo que registra debe guardarse **sí o sí** tras cualquier movimiento y aparecer siempre al recargar; (2) tras crear una orden o hacer un movimiento, los botones no pueden dejar de funcionar (crear orden, registrar pasaje, editar).

**Why:** en v250 el botón `#modal-confirm` (UNO solo para todos los cuadros) quedaba `disabled` en "⏳ Guardando..." tras varios guardados y tras crear una orden (`guardarOrdenCF` lo tocaba aunque es una página); el siguiente cuadro no respondía y al recargar se perdía lo no guardado.

**Otra causa real (v254):** los avisos flotantes (🔄 "otro usuario hizo cambios", toasts) eran `position:fixed` con z-index mayor que el cuadro y tapaban el botón de Guardar/Crear al minuto o dos. Regla: ningún elemento flotante nuevo puede quedar sobre `#modal-overlay`; `robustez.js` ya oculta/deja pasar el clic de `#vf-aviso-cambios` y `#vf-toasts` mientras hay un cuadro abierto (clase `vf-modal-abierto`); si se crea otro aviso flotante, añadir su id a esa regla CSS.

**How to apply:** al tocar app.js, **nunca** deshabilitar `#modal-confirm` sin que `closeModal()`/`navigate()`/`robustez.js` lo restauren (`_vfRestaurarBotonConfirm`); los flujos de página no deben usarlo; cualquier candado `_running` debe liberarse en `finally`; todo envío interactivo con espera suave (`vfSend` 12 s) y lo pendiente respaldado en `volmaco_pend_v1_<usuario>`. Ver [[project-volmaco-fleet-sync-v248]] (sección v251) y [[feedback-persistencia-proteccion]].
