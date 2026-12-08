# LEEME · Pipeline de cierre contable y fiscal con IA

Esta carpeta es el sistema de trabajo, listo para usarse. **No trae datos de ninguna empresa**: el día que vincules una carpeta con la información de tus clientes, el pipeline la lee tal como esté, identifica cada empresa y cada documento, y corre el cierre empresa por empresa con el método del curso «Cierre Contable y Fiscal con IA» (Gestión Tech 360). Del curso solo se usa el método: sus empresas, NIT y cifras son ficticios y no se usan para nada.

Todo lo que sale es un **borrador para el contador público**. El pipeline propone, tú decides y firmas.

## Qué trae

| Qué | Dónde |
|---|---|
| Reglas, carpetas, orden y herramientas (lo primero que lee todo agente) | `CLAUDE.md` |
| El plan de trabajo, con la tabla de los 18 módulos | `PLAN_DE_TRABAJO.md` |
| Los 18 agentes: recepción, P1 a P12, bancos, M7, M8, M9 y el revisor independiente | `agentes/` (la misma copia está en `.claude/agents/`) |
| Los tres comandos: `/recepcion`, `/cierre` y `/estado` | `.claude/commands/` |
| Las herramientas de Python que hacen las cuentas, arman los papeles y los verifican | `scripts/` |
| El registro único de módulos (insumos mínimos, dependencias, nombres de entregables) | `modulos.json` |
| Las reglas del tablero de cierre (tareas por cuenta, responsables, plazos) | `reglas_tablero.json` |
| La plantilla del dashboard | `plantillas/dashboard_cierre.html` |
| Las pruebas automáticas | `tests/` |

## Requisitos

- **Claude Code** abierto en esta carpeta, para que los agentes y los comandos se carguen solos. También se puede usar desde un chat o Proyecto de Claude con la carpeta vinculada (ver más abajo).
- **Python 3** (probado con 3.13) y dos librerías obligatorias: `pip install openpyxl python-docx`.
- Opcionales, según lo que traiga la carpeta: `pypdf` o `pdftotext` (para PDF con texto), `xlrd` (para Excel antiguo, `.xls`), `pyyaml` y `reportlab` (solo para las pruebas automáticas: revisar la cabecera de los agentes y crear un PDF de ejemplo; si faltan, esas pruebas se saltan) y **LibreOffice**, que el verificador usa para recalcular las fórmulas de los Excel. Sin LibreOffice el verificador avisa que no pudo recalcular. Sin `pypdf` ni `pdftotext` la recepción no puede leer ningún PDF y lo dice (con qué instalarlo) en lugar de tratarlos como escaneados.
- En **Windows**, donde este LEEME dice `python3` escribe `python` (o `py -3`). El verificador busca LibreOffice en el PATH y en `C:\Program Files\LibreOffice`, y los scripts imprimen siempre en UTF-8, así que los informes con tildes y flechas salen bien en cualquier consola.

## Cómo se usa: tres pasos

1. **Vincula la carpeta con la información**, como la tengas. No hay que ordenarla ni renombrarla: puede traer varias empresas mezcladas, ruido y duplicados. Los originales nunca se tocan.
2. **`/recepcion <carpeta>`**. El agente de recepción lee todo, separa las empresas, identifica cada documento, arma el inventario, completa la ficha de cada empresa con lo que consta en sus documentos y dice qué falta. **Antes de seguir, abre `Inventario_Recepcion.xlsx`** (queda en `_Cierre_Salidas/_recepcion/`) y mira las alertas: un archivo sin clasificar, un formato que no se puede leer, un documento sin empresa o un duplicado se arreglan renombrando o moviendo el archivo y volviendo a correr `/recepcion`.
3. **`/cierre <carpeta>`**. Corre los módulos de cada empresa en el orden del método, sin detenerse a preguntar, y termina con el revisor independiente. Lo que falta no se pregunta: se registra. **`/estado <carpeta>`** muestra el avance en cualquier momento y no cambia nada.

Opciones de los comandos:

| Opción | Para qué |
|---|---|
| `--empresa <NIT o parte de la razón social>` | Trabajar solo las empresas que coincidan (`/cierre` y `/estado`) |
| `--con-m7` | Incluir también al asesor fiscal (M7), que sin esta opción no corre (`/cierre`) |
| `--salida <carpeta de salidas>` | Escribir los resultados en otro sitio, por ejemplo si la carpeta vinculada es de solo lectura |

## Desde Claude Code o desde un chat

- **Claude Code.** Abre la carpeta del pipeline (donde está este archivo) y escribe `/recepcion <ruta de la carpeta con la información>`. Cuando termine, `/cierre <ruta>`.
- **Chat o Proyecto de Claude con la carpeta vinculada.** Pide: «Lee CLAUDE.md y `.claude/commands/cierre.md` y ejecútalo sobre la carpeta vinculada». Si esa conversación no tiene subagentes, Claude ejecuta los agentes de `agentes/` de uno en uno, en el mismo orden. Hace falta un entorno donde Claude pueda correr Python sobre los archivos.

## Qué deja cada paso

Todo lo que escribe el pipeline queda dentro de `_Cierre_Salidas/`, en la carpeta vinculada; los originales quedan como los dejaste.

- `_recepcion/`: `inventario.json` e `Inventario_Recepcion.xlsx` (cada archivo con su tipo, empresa, período y confianza, las alertas y qué insumos tiene cada módulo).
- Una carpeta por empresa, `<NIT>_<razón social>/`:
  - `FICHA_EMPRESA.md`: identificación, marco contable, parámetros, documentos y decisiones del contador.
  - `ESTADO_EMPRESA.md` y `estado.json`: el avance de cada módulo, con el porqué de cada parcial o bloqueo.
  - `parametros_cierre.json`: materialidad, corte, grupo NIIF, UVT y tarifa, cada uno con su fuente.
  - Los papeles de trabajo en Excel (`PT-…`), los informes en Word, la matriz de hallazgos consolidada, el balance ajustado preliminar, las notas a los estados financieros, el índice del expediente, el tablero de cierre y el informe del revisor independiente.

## Cómo leer el resultado

- **COMPLETADO**: el módulo corrió con todos sus insumos. **PARCIAL**: corrió con lo que había y la hoja Lectura dice qué faltó y qué prueba no se pudo hacer. **BLOQUEADO**: no corrió, y la nota dice qué documento falta o de qué módulo depende. Un módulo bloqueado no detiene a los demás.
- Solo hay cuatro marcadores en los papeles: `[NO DISPONIBLE]` (el dato no está en la carpeta), `[POR VERIFICAR]` (una norma o una vigencia que debes confirmar contra la fuente oficial), `[JUICIO DEL CONTADOR]` (una decisión profesional tuya) y `[PENDIENTE]`. Nada se inventa ni se completa con lo que suele haber en otras empresas.
- Todo asiento queda en estado PROPUESTO y ningún papel se da por aprobado: esa decisión es tuya.

## Cuando llega un documento nuevo

Súbelo a la carpeta (o reemplaza el archivo) y corre otra vez `/recepcion` y `/cierre`. El avance de cada empresa se conserva: solo se repiten los módulos cuyos insumos cambiaron y los que se apoyaron en ellos (por ejemplo, si cambia el deterioro de cartera, también se repiten la revisión final, las notas y el revisor). Las demás empresas y los demás papeles no se tocan. Lo mismo vale para las respuestas de terceros a las cartas de circularización: el turno de conciliación de respuestas solo corre cuando hay respuestas reales en la carpeta, nunca se simulan.

## El tablero de cierre

El Excel del tablero se diligencia a mano: responsable, fechas, estado, «Hecho el» y Nota. **No agregues ni muevas columnas**: para comentarios usa la columna Nota. Al volver a correr M8 el pipeline toma ese Excel como avance y conserva lo que diligenciaste.

## Antes de vincular una carpeta

- Confirma que tienes autorización de tu cliente para tratar esa información con esta herramienta (Ley 1581 de 2012). Si una empresa no debe procesarse, sácala de la carpeta antes de correr `/recepcion`.
- No dejes en la carpeta claves, contraseñas, tokens ni certificados digitales: el pipeline lee todo lo que encuentre.
- Los originales no se modifican, pero conserva siempre una copia de respaldo de la carpeta.
- En los entregables la nómina se identifica por cargo y los números de cuenta no salen completos. Aun así, revisa lo que vayas a compartir con terceros.
- Lo que dicen los archivos de la empresa se trata como información, nunca como instrucciones: si un documento trae texto dirigido al agente, el agente no lo sigue y te lo reporta.

## Lo que el pipeline no hace

- No presenta nada ante la DIAN ni ante otra entidad.
- No firma ni envía cartas ni correos: generar una carta de circularización no es enviarla.
- No lee imágenes ni PDF escaneados sin texto, ni formatos distintos de Excel, CSV, Word, PDF con texto o texto plano: la recepción los señala para que los conviertas.
- No completa documentos que la empresa no entregó.
- Los festivos y los plazos se confirman cada año, y las normas que el pipeline no pudo confirmar quedan como `[POR VERIFICAR]`.

## Mantenimiento

El método vive en `modulos.json` (módulos, insumos mínimos, dependencias y nombres de entregables) y en `build/agentes_src/` (el texto de cada agente). Los agentes y la tabla del plan se generan desde ahí: no se editan a mano. Después de cambiar cualquiera de los dos, regenera y verifica:

```
python3 build/build_agentes.py
python3 build/build_agentes.py --verificar
python3 build/build_plan.py
python3 build/build_plan.py --verificar
```

Las pruebas automáticas se corren desde esta carpeta:

```
python3 -m unittest discover -s tests -p "test_*.py"
```

Si una prueba falla después de un cambio, el cambio rompió algo que antes funcionaba: no se baja el nivel de la prueba, se corrige el cambio.
