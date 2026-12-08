# Plan de trabajo · Cierre contable y fiscal con IA

ERS Global Consulting. Este documento es para el contador: explica qué hace el pipeline, en qué orden, qué entrega y en qué puntos le toca decidir a él. Las reglas detalladas que siguen los agentes están en `CLAUDE.md`, y el método propio de cada módulo, en su agente (carpeta `agentes/`).

## Para qué sirve

Convierte el método del curso «Cierre Contable y Fiscal con IA» (Gestión Tech 360) en un sistema que se aplica solo a la información de cada empresa. El contador vincula una carpeta con lo que tenga; 18 agentes, cada uno con el papel de un contador experto en su tema, leen, analizan, proponen y documentan el cierre empresa por empresa y en el orden correcto.

- **No trae datos de ninguna empresa.** Las empresas, los NIT y las cifras del curso son ficticios y no se usan para nada: el curso es solo el método. Todo parte de la carpeta que se vincule.
- **No inventa.** Toda cifra sale de un archivo de la empresa o de un parámetro con su fuente. Lo que falta queda marcado como `[NO DISPONIBLE]`, `[POR VERIFICAR]`, `[JUICIO DEL CONTADOR]` o `[PENDIENTE]`, nunca completado con lo que «suele ser».
- **Todo es borrador.** La IA propone; el Contador Público revisa, decide y firma. Ningún agente presenta una declaración, envía una carta ni da algo por aprobado.

## Cómo se trabaja, en tres pasos

1. **Vincular la carpeta**, como esté. No hay que ordenarla ni renombrar nada, y puede traer varias empresas mezcladas.
2. **`/recepcion <carpeta>`.** El agente de recepción lee todo sin tocar los originales, separa las empresas, identifica cada documento, arma el inventario y la ficha de cada empresa, y dice qué falta para cada módulo.
3. **`/cierre <carpeta>`.** Corre los módulos de cada empresa en el orden del método, sin detenerse a preguntar: lo que falta queda registrado como pendiente. Termina con el revisor independiente.

En cualquier momento, `/estado <carpeta>` muestra el avance y qué sigue. Si llegan documentos nuevos o cambia uno, se vuelve a correr `/recepcion` y luego `/cierre`: se repite lo que cambió y lo que se apoyaba en ello, y lo demás se conserva.

## Fases y módulos

<!-- INICIO TABLA_MODULOS (la genera build/build_plan.py a partir de modulos.json; no se edita a mano) -->
| Ola | Módulo | Qué hace | Agente | Modo | Mínimo para correr | Depende de | Entregables |
|---|---|---|---|---|---|---|---|
| 0 | REC | Recepción y clasificación de la información | `00-recepcion-clasificacion` | Automático | Ninguno | Ninguno | Inventario_Recepcion.xlsx |
| 1 | P1 | Planeación del cierre: materialidad, mapa de riesgo y cronograma | `p1-planeacion-materialidad` | Automático | Balance de prueba por tercero | Ninguno | PT-P1_Planeacion_Cierre_<EMPRESA>.xlsx, Memorando_Planeacion_<EMPRESA>.docx |
| 2 | P2 | Del balance de prueba a la matriz de hallazgos | `p2-depuracion-saldos` | Automático | Balance de prueba por tercero | P1 | PT-P2_Depuracion_Saldos_<EMPRESA>.xlsx, Informe_PT-P2_<EMPRESA>.docx |
| 2 | P3 | ¿Se causó todo, todos los meses? | `p3-causacion-corte` | Automático | Estado de resultados por meses | P1 | PT-P3_Causacion_Corte_<EMPRESA>.xlsx, Informe_PT-P3_<EMPRESA>.docx |
| 3 | P4 | Circularización de clientes y proveedores | `p4-circularizacion` | Tres turnos | Cartera de clientes por edades | P1; usa si existen P2, P3, P5 | PT-P4_Circularizacion_<EMPRESA>.xlsx, Informe_PT-P4_<EMPRESA>.docx |
| 2 | P5 | Deterioro de cartera según la política de la empresa | `p5-deterioro-cartera` | Automático | Cartera de clientes por edades y Balance de prueba por tercero | P1; usa si existen P4 | PT-P5_Deterioro_Cartera_<EMPRESA>.xlsx, Informe_PT-P5_<EMPRESA>.docx |
| 2 | P6 | Inventarios: la política frente a la norma | `p6-inventarios` | Automático | Inventario valorizado por referencia y Balance de prueba por tercero | P1 | PT-P6_Inventarios_<EMPRESA>.xlsx, Informe_PT-P6_<EMPRESA>.docx |
| 2 | P7 | ¿Está todo causado? Nómina y prestaciones contra el balance | `p7-nomina-prestaciones` | Automático | Nómina: consolidado de prestaciones sociales al corte y Balance de prueba por tercero | P1 | PT-P7_Nomina_Prestaciones_<EMPRESA>.xlsx, Informe_PT-P7_<EMPRESA>.docx |
| 2 | BANCOS | Conciliación bancaria del mes | `bancos-conciliacion` | Por período | Libro de bancos / auxiliar de bancos del mes y Extracto bancario del mes | Ninguno | Conciliacion_Bancaria_<EMPRESA>_<MMMAAAA>.xlsx |
| 2 | P8 | Propiedades, planta y equipo, provisiones y contingencias | `p8-ppye-provisiones` | Automático | Balance de prueba por tercero y Registro de propiedades, planta y equipo o Relación de procesos, reclamaciones y estimaciones | P1 | PT-P8_PPyE_Provisiones_<EMPRESA>.xlsx, Informe_PT-P8_<EMPRESA>.docx |
| 4 | P9 | Revisión final: hechos posteriores, negocio en marcha y memorando de ajustes | `p9-revision-final` | Final | Balance de prueba por tercero y Matriz de hallazgos del cierre | P1; usa si existen P2, P3, P4, P5, P6, P7, P8, P10, P11 | PT-P9_Revision_Final_Cierre_<EMPRESA>.xlsx, Memorando_Revision_Final_PT-P9_<EMPRESA>.docx |
| 2 | P10 | Lo que la DIAN ya sabe y su contabilidad no | `p10-dian-vs-contabilidad` | Automático | Balance de prueba por tercero y Facturación electrónica emitida o Facturación electrónica recibida | P1 | PT-F_DIAN_vs_Contabilidad_<EMPRESA>.xlsx, Informe_PT-F_<EMPRESA>.docx |
| 3 | P11 | El gasto ante la DIAN | `p11-gasto-ante-la-dian` | Automático | Balance de prueba por tercero y Papel de riesgo fiscal de la facturación electrónica del año o Comprobantes detallados del año o Movimiento auxiliar de la caja general del año | P1; usa si existen P10 | PT-G_Gasto_ante_la_DIAN_<EMPRESA>.xlsx, Informe_PT-G_<EMPRESA>.docx |
| 2 | P12 | El IVA declarado contra la facturación | `p12-iva-formulario-300` | Por período | Facturación electrónica emitida y Facturación electrónica recibida | Ninguno | PT-IVA_Papel_Trabajo_300_<EMPRESA>.xlsx, Informe_PT-IVA_<EMPRESA>.docx |
| 5 | M7 | Asesor fiscal de cierre (barrido proactivo y consultas) | `m7-asesor-fiscal` | Bajo demanda | Balance de prueba por tercero | Usa si existen P1, P10, P11, P12 | Barrido_Fiscal_<EMPRESA>.xlsx, Barrido_Fiscal_<EMPRESA>.docx |
| 5 | M8 | Tablero de cierre: tareas, cronograma y dashboard | `m8-tablero-cierre` | Automático | Balance de prueba por tercero | Usa si existen P1 | Tablero_Cierre_<EMPRESA>.xlsx, Dashboard_Cierre_<EMPRESA>.html |
| 5 | M9 | Notas a los estados financieros | `m9-notas-estados-financieros` | Final | Balance de prueba por tercero ajustado o Balance de prueba por tercero | P9; usa si existen P10, P11 | Indice_Expediente_Cierre_<AAAA>.xlsx, Notas_EEFF_<AAAA>_<EMPRESA>.docx |
| 6 | REV | Revisión independiente de calidad y consistencia | `99-revisor-independiente` | Final | Ninguno | Todos los demás, salvo los bajo demanda | Informe_Revision_Independiente_<EMPRESA>.md |
<!-- FIN TABLA_MODULOS -->

Cómo leer la tabla:

- La **ola** es el orden. La 0 va primero y la 6 al final; los módulos de una misma ola corren en paralelo. P1 fija la materialidad que usan los demás.
- **Mínimo para correr** es lo que el módulo necesita sí o sí. Sin eso no corre: queda BLOQUEADO con una nota que dice qué archivo falta, y el pipeline sigue con los demás. Con el mínimo pero sin todo lo recomendado, corre y se cierra PARCIAL, declarando qué prueba no pudo hacer. La matriz de hallazgos que pide P9 no la sube el contador: la arma el propio pipeline con los papeles de los demás módulos.
- **Por período** (BANCOS y P12): una corrida por cada mes de conciliación o por cada período de IVA. **Tres turnos** (P4): población, cartas en borrador y conciliación de respuestas. **Final**: espera a todo lo anterior. **Bajo demanda** (M7): solo si el contador lo pide.

## Qué hace cada módulo

- **REC** recibe la carpeta y la ordena sin tocarla: empresas, tipo de cada documento, inventario, ficha de la empresa y lista de lo que falta.
- **P1** calcula la materialidad (con la base y el porcentaje que explica), el mapa de riesgo por área y el cronograma. Con la materialidad se prioriza todo el cierre.
- **P2** depura el balance de prueba por tercero: saldos contrarios a su naturaleza, cuentas puente, vinculados, anticipos, saldos sin movimiento y terceros genéricos o duplicados.
- **P3** prueba mes a mes si se causó todo: ingresos, costos y gastos sin causar, bajos, duplicados o con picos.
- **P4** propone a qué clientes y proveedores circularizar y deja las cartas en borrador. Cuando hay respuestas reales de terceros, las concilia; nunca las simula.
- **P5** calcula el deterioro de cartera con la política de la empresa (las tasas salen solo de ella) y lo contrasta con lo registrado.
- **P6** mide el deterioro de inventarios con dos ópticas, la de la política y la de la norma (valor neto de realización).
- **P7** recalcula cesantías, intereses, prima y vacaciones por cargo y los contrasta con el consolidado de prestaciones y el balance, sin datos personales.
- **BANCOS** cruza el libro de bancos con el extracto de cada mes y cuenta, arma las partidas conciliatorias y deja la cifra de control en cero o explica por qué no.
- **P8** recalcula la depreciación con la política y clasifica cada proceso o reclamación como provisión, pasivo contingente o remota, contra el balance.
- **P9** es la revisión final: hechos posteriores, negocio en marcha, patrimonio y el memorando de ajustes con los asientos propuestos de todos los papeles.
- **P10** cruza documento por documento la facturación electrónica de la DIAN con el auxiliar contable y deja el residuo sin explicar en cero.
- **P11** decide qué costos, gastos e IVA descontable aceptaría la DIAN y separa lo que lleva asiento de lo que va a la conciliación fiscal.
- **P12** reconstruye el formulario 300 desde la facturación electrónica, lo contrasta con la declaración presentada y explica cada diferencia, período por período.
- **M7** hace el barrido fiscal de cierre (IVA, retención, renta, exógena, ICA, beneficios, régimen y calendario) o responde una consulta puntual con norma, cifra y plazo.
- **M8** convierte el balance en las tareas del cierre por cuenta, repartidas en días hábiles de Colombia, con un Excel de seguimiento y un dashboard.
- **M9** redacta las notas a los estados financieros, cuadra cada cifra contra el balance ajustado y arma el índice del expediente de cierre.
- **REV** revisa todo lo anterior sin saber cómo se hizo, solo contra los originales, y deja un informe con lo que debe corregirse.

## Qué recibe el contador por cada empresa

Todo queda en la carpeta `_Cierre_Salidas` dentro de la carpeta vinculada, una subcarpeta por empresa. Los originales nunca se tocan.

- `FICHA_EMPRESA.md` y `ESTADO_EMPRESA.md`: quién es la empresa según sus documentos, y qué módulos están terminados, parciales, bloqueados o por repetir.
- Los papeles de trabajo en Excel (`PT-...`), con las hojas Lectura (qué se leyó y qué se asumió), Hallazgos (14 columnas), Ajustes propuestos y Control, y sus informes en Word.
- `Matriz_Hallazgos_Consolidada_<EMPRESA>.xlsx` y `Balance_Ajustado_PRELIMINAR_<EMPRESA>.xlsx`, con todos los hallazgos y el balance con los asientos propuestos aplicados.
- `Tablero_Cierre_<EMPRESA>.xlsx` y `Dashboard_Cierre_<EMPRESA>.html`, para seguir las tareas.
- `Notas_EEFF_<AAAA>_<EMPRESA>.docx` e `Indice_Expediente_Cierre_<AAAA>.xlsx`.
- `Informe_Revision_Independiente_<EMPRESA>.md`, la mirada final de un revisor que no participó.

## Dónde decide el contador

El pipeline no se detiene a preguntar, pero deja escritas las decisiones que son del contador:

- **Los asientos** salen en estado PROPUESTO. Ninguno se contabiliza solo.
- **Los `[JUICIO DEL CONTADOR]`** marcan lo que depende de una decisión profesional, por ejemplo dos documentos que dicen cosas distintas. Cada decisión que tomó un agente por su cuenta lleva escrito qué decidió, por qué y un «cámbielo si…».
- **Las normas `[POR VERIFICAR]`** se confirman contra la fuente oficial: artículo, decreto o resolución y su vigencia.
- **Los parámetros del año**: la UVT y la tarifa de renta quedan PENDIENTE hasta que alguien los registre contra la fuente oficial; los festivos y los plazos se confirman cada año.
- **La materialidad**: la propone P1 con la base y el porcentaje que explica. Si el contador prefiere otra, se registra su cifra y se repite P1 con todo lo que se apoyó en ella.
- **La circularización**: las cartas son borradores; generar una carta no es enviarla. La conciliación de respuestas solo corre cuando hay respuestas reales.
- **La ficha de cada empresa**: lo que el agente de recepción deduce de los documentos (por ejemplo, el dígito de verificación) se confirma contra el RUT.

## Controles de calidad

- **Verificación automática de cada papel** antes de darlo por entregado: hojas y columnas del método, IDs de hallazgo únicos, fórmulas vivas sin errores, marcadores permitidos, aviso de IA, sin texto ajeno al método.
- **Estado honesto.** Un módulo solo se marca COMPLETADO si todos sus insumos estaban completos; si no, queda PARCIAL con la nota de lo que faltó. Un módulo sin insumos mínimos queda BLOQUEADO y no se simula.
- **Prioridad por materialidad**: Alta si el valor llega a la materialidad, Media si llega al 5 % de ella, Baja por debajo. Si la materialidad todavía está pendiente, la prioridad queda «Sin definir» y el módulo se repite cuando P1 la fije.
- **Datos personales** (Ley 1581 de 2012): sin números de cuenta completos ni identificaciones; en nómina se identifica por cargo.
- **Revisor independiente** al final, y pruebas automáticas de cada script, de cada agente y de cada comando, para que un cambio en el método no deje a nadie trabajando con instrucciones que ya no existen.

## Cuando llega información nueva

1. Se agregan o reemplazan los archivos en la carpeta vinculada.
2. `/recepcion <carpeta>` los vuelve a leer. El avance de cada empresa se conserva; los módulos que estaban bloqueados por falta de documentos y ya los tienen vuelven a pendiente; los módulos ya terminados cuyos insumos cambiaron, y los que se apoyaron en ellos, quedan marcados para reejecutar.
3. `/cierre <carpeta>` repite solo eso, en el orden del método. El papel nuevo reemplaza al anterior.

## Lo que el plan no hace

- No presenta nada ante la DIAN ni ante otra entidad, no envía correos ni cartas, no firma.
- No lee imágenes ni PDF escaneados sin texto; la recepción los señala para que se conviertan a Excel o a un PDF con texto.
- No concilia respuestas de terceros que no existen ni completa documentos que la empresa no entregó.
- No reemplaza el criterio del contador: propone, explica y deja todo trazable para que él decida.
