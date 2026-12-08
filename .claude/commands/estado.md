---
description: Muestra el avance del cierre de cada empresa de la carpeta vinculada, qué módulo sigue y qué falta, sin cambiar nada
argument-hint: <carpeta vinculada> [--empresa <NIT o parte de la razón social>] [--salida <carpeta de salidas>]
---

Muestra el avance del cierre de: $ARGUMENTS

Esta orden solo lee: no cambia estados, no lanza agentes y no escribe archivos.

1. La carpeta es el primer valor; si no vino ninguno, usa la carpeta que el contador vinculó a esta conversación. Las salidas están en `<carpeta>/_Cierre_Salidas`, o en la carpeta que indique `--salida`. Si esa carpeta no existe, dilo y sugiere correr `/recepcion <carpeta>`.
2. `python -I scripts/estado_empresa.py --global <salidas>` da una fila por empresa con su avance. Con `--empresa <texto>` muestra solo las empresas cuyo NIT o razón social contienen el texto.
3. Para cada empresa: `python -I scripts/estado_empresa.py <carpeta_empresa> --mostrar` (la tabla de módulos con su estado, insumos, notas y entregables) y `python -I scripts/estado_empresa.py <carpeta_empresa> --siguiente` (qué puede correr ahora y por qué esperan los demás).
4. Resume al contador, en español de Colombia y sin rayas largas: por empresa, qué módulos están terminados, cuáles parciales o bloqueados y por qué, cuáles están marcados para repetir, qué corre ahora y qué documento le falta para destrabar lo pendiente. Si todavía no se ha corrido la recepción, dilo y propón `/recepcion`.
