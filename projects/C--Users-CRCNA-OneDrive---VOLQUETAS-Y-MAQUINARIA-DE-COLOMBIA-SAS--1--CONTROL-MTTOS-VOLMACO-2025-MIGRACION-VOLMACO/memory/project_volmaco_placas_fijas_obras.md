---
name: project-volmaco-placas-fijas-obras
description: "Rosters de placas fijas por obra (Río Recreo, ICATU) y placas disponibles sin asignar en Santa Fe de Antioquia"
metadata: 
  node_type: memory
  type: project
  originSessionId: e97d5adf-0142-4b48-8128-173309b5dcc2
  modified: 2026-09-22T19:13:07.823Z
---

Rosters de flota dedicada por obra, tal como los ha ido dando el usuario. Estos son de referencia para futuras asignaciones — no implican que ya estén registradas todas como viajes en Tabla6, solo que son las placas "propias" de esa obra cuando llegue la solicitud.

## Río Recreo (VIAS S.A.S / RIO SECRETO - RECREO (2026), encargada María Fernanda, 3197632361)

**Roster actualizado 2026-09-22** (reemplaza la lista anterior de 7 placas dada el 2026-09-21): WOX130, EQW936, JYN002, TRG320, SZR131. Las 5 con OPERATIVO=SI confirmado en el archivo de propietarios.

TRL071 (que estaba en la lista anterior) pasó al roster de ICATU (ver abajo) el mismo día — parece que se reasignó de obra. TAY131 y TAY155 (también en la lista anterior) no se repitieron en ninguna lista nueva; no asumir que siguen en Río Recreo sin confirmar.

## ICATU (obra nueva, registrada completa el 2026-09-22)

Cliente/encargado: ISAAC SEPULVEDA (contacto pendiente — el usuario no dio teléfono). Material: TIERRA. Cargue: ICATU. Descargue: CONASFALTOS. Tipo: TP.

Roster de placas fijas: WCR604, TAV243, TNH288, TGL234, TAY167, WFB820, WFB819, TAY161, WFB808, WFB870, TRL071, SNV338, GDZ053 (13 placas, 1 viaje de tierra cada una registrado el 2026-09-22).

**Conflicto detectado y resuelto el 2026-09-22:** inicialmente registré 2 de estas placas (TAY161, WFB808) también en un viaje de Base Granular para ARISTA — el usuario aclaró que ese viaje de Arista era para la programación del día SIGUIENTE (no para el mismo día), así que se eliminaron esas 2 filas de Arista de la programación de hoy. También apareció TRL071 duplicada (registrada antes en Río Recreo con el roster viejo) — se eliminó esa fila vieja de Río Recreo, dejando TRL071 solo en Icatu. **Lección:** cuando el usuario da una lista de "placas que están en X obra ahora mismo", verificar si alguna ya quedó asignada a otra obra el mismo día antes de registrar, y confirmar la FECHA exacta (hoy vs. mañana) antes de escribir — no asumir que toda solicitud nueva es para el día en curso.

**Pendiente:** el usuario no ha dado cliente, encargado, contacto, cantera de cargue/descargue ni material para ICATU — hace falta preguntar o esperar la primera solicitud de viaje real para esa obra antes de poder registrar filas en Tabla6.

**Aviso:** la mayoría de estas placas figuran con OPERATIVO en blanco (no "SI" explícito) en el archivo de propietarios, y **GDZ053 no aparece en absoluto** en ese archivo (ni la placa ni el propietario) — puede ser una placa nueva aún no cargada a la base de datos, o un typo. Confirmar con el usuario antes de asignarle un viaje.

## Placas disponibles sin asignar (pendientes de obra)

- **LKL930** — disponible en Santa Fe de Antioquia desde el 2026-09-23 (mañana) para bajar un viaje a cualquier obra de Capital. El usuario pidió esperar la programación de ese día para asignarle viaje (no asignar de una vez). **Tampoco aparece en el archivo de propietarios** — mismo aviso que GDZ053.

Ver [[project_volmaco_despacho_diario]] para el flujo general de registro.
