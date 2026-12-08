---
description: Recepción de la información, lee la carpeta vinculada tal como esté, separa las empresas, clasifica cada documento, completa la ficha de cada empresa y dice qué falta
argument-hint: <carpeta vinculada> [--salida <carpeta de salidas>]
---

Corre la recepción de la información sobre: $ARGUMENTS

Si en esta conversación no has leído `CLAUDE.md` (está en la raíz del pipeline), léelo ahora: son las reglas de todo el trabajo.

## Qué hacer

1. **Carpeta.** Es el primer valor de los argumentos; si no vino ninguno, usa la carpeta que el contador vinculó a esta conversación. Si la ruta no existe o no es una carpeta, dilo en una frase y detente: es el único caso en que esta orden se detiene. `--salida <carpeta>` cambia dónde se escriben los resultados (por defecto, `_Cierre_Salidas` dentro de la carpeta vinculada); sirve cuando la carpeta es de solo lectura.
2. **Agente.** Lanza el subagente `00-recepcion-clasificacion` (la herramienta de subagentes de Claude Code, que según la versión se llama Task o Agent) con la ruta de la carpeta y, si se indicó, la de salidas, y la instrucción de ejecutar su método completo. Si en esta conversación no tienes subagentes, lee `agentes/00-recepcion-clasificacion.md` y ejecútalo tú mismo, paso por paso.
3. **Comprobación propia.** No te quedes con el informe del agente. Corre `python -I scripts/estado_empresa.py --global <carpeta de salidas>`: debe aparecer una fila por cada empresa que el agente dice haber encontrado. Revisa también que exista `<carpeta de salidas>/_recepcion/Inventario_Recepcion.xlsx`. Si algo no coincide, corrige antes de responder: la recepción se puede repetir sin riesgo con `python -I scripts/recepcion.py <carpeta> --salida <carpeta de salidas>`.
4. **Respuesta al contador**, en español de Colombia y sin rayas largas:
   - las empresas encontradas (razón social y NIT) y cuántos documentos tiene cada una;
   - por empresa, qué módulos pueden correr completos, cuáles correrían parciales y cuáles no tienen insumos, diciendo qué documento falta;
   - las alertas (sin clasificar, formato que no se puede leer, sin empresa, duplicados, dígito de verificación), una línea cada una con lo que debe hacer el contador;
   - dónde quedó todo: la ficha de cada empresa y el inventario.

   Cierra con el paso siguiente: `/cierre <carpeta>`.

## Reglas

- Esta orden no corre ningún módulo de análisis y no modifica los originales.
- Se puede repetir. Si el contador agrega, renombra o reemplaza archivos y la vuelve a correr, el avance de cada empresa se conserva; los módulos terminados cuyos insumos cambiaron quedan marcados para reejecutar, y también los que se apoyaron en ellos.
- Si el contador pidió el plan completo («aplica el plan de trabajo», «haz todo»), después de responder sigue con `/cierre` sin esperar otra orden.
