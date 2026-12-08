# -*- coding: utf-8 -*-
"""Plantillas de los entregables: papel de trabajo en Excel e informe en Word.

Los agentes calculan; esta libreria escribe, para que todos los papeles tengan la misma forma:
  - hojas en el orden del modulo (modulos.json), titulo en filas 1 a 4 y encabezado en la fila 6,
  - Hallazgos con las 14 columnas del metodo, IDs H-Px-NN consecutivos, estado y prioridad calculados,
  - Ajustes_propuestos con totales en formula (debitos, creditos y diferencia),
  - Control sin "OK" vacuos (si no se pudo evaluar, es N/A con su motivo),
  - nada inventado: sin norma queda [POR VERIFICAR], sin fecha queda [NO DISPONIBLE].

Ejemplo:
    pt = PapelTrabajo("P2", {"nit": "900000001", "dv": "2", "razon_social": "..."}, "2026-12-31", materialidad=1_000_000)
    pt.lectura(archivos=[...], parametros=[...])
    pt.hoja("Pruebas", ["tercero", "prueba", "saldo"], filas, formatos={"saldo": "pesos"})
    pt.hallazgo(cuenta=..., tercero=..., descripcion=..., valor=..., norma=..., responsable="Contador", asientos=[{...}])
    pt.control("Suma de saldos finales", esperado=0, obtenido=0)
    pt.guardar("PT-P2_Depuracion_Saldos_EMPRESA.xlsx")      # valida y falla si algo no cumple
"""
import json
import re
import shutil
import sys
import tempfile
import unicodedata
from pathlib import Path


def _salida_en_utf8():
    """El agente arma cada papel con un guion propio, que no pasa por el «__main__» de ningún script. En Windows la salida de un proceso sin consola
    usa cp1252 (y `python -I` ignora PYTHONUTF8): un «→» lo detendría y las tildes de los errores del método llegarían como «�». Al importar esta
    librería se fuerza UTF-8, como hace cada script en su «__main__»."""
    for flujo in (sys.stdout, sys.stderr):
        try:
            flujo.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError, OSError):  # sin consola, o un flujo sustituido (pruebas, cuadernos)
            pass


_salida_en_utf8()

RAIZ = Path(__file__).resolve().parent.parent
DISCLAIMER = "Preparado con asistencia de inteligencia artificial. Requiere revisión y aprobación del Contador Público."
SECCIONES_INFORME = ["Introducción", "Objetivos", "Pruebas realizadas", "Hallazgos", "Recomendación y criterios aplicados",
                     "Plan de mejora", "Plan de acción", "Plan de seguimiento"]
FUENTE = "Arial"
FORMATOS = {"pesos": '#,##0;(#,##0);"-"', "pct": "0.0%", "fecha": "yyyy-mm-dd", "entero": "#,##0", "decimal": "#,##0.00", "texto": "@"}


def cargar_registro():
    return json.loads((RAIZ / "modulos.json").read_text(encoding="utf-8"))


PRIORIDADES = ("Alta", "Media", "Baja")
SIN_DEFINIR = "Sin definir"  # solo cuando la materialidad está PENDIENTE: la prioridad no se inventa, se declara que falta


def prioridad_por_materialidad(valor, materialidad):
    """Alta si el valor llega a la materialidad; Media si llega al 5% de ella; Baja por debajo."""
    v = abs(valor)
    return "Alta" if v >= materialidad else "Media" if v >= 0.05 * materialidad else "Baja"


def _guardar_con_validacion(ruta, escribir, modulo, validar=True, recalcular=False):
    """Escribe el entregable en una carpeta temporal con el mismo nombre, lo valida y solo entonces lo deja en su ruta.
    Si no cumple las reglas del método, no queda nada nuevo en la ruta final ni se pisa un archivo bueno que ya existiera."""
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    if not (validar or recalcular):
        escribir(ruta)
        return ruta
    import verificar_entregable as V
    tmp = Path(tempfile.mkdtemp(prefix="entregable_"))
    try:
        borrador = tmp / ruta.name
        escribir(borrador)
        if recalcular and not validar:
            V.recalcular_xlsx(borrador)
        if validar:
            informe = V.verificar(borrador, modulo=modulo, recalcular=recalcular)
            if informe["errores"]:
                raise ValueError("El entregable no cumple las reglas del método:\n" +
                                 "\n".join(f"- [{e['codigo']}] {e['mensaje']} ({e['donde']})" for e in informe["errores"]))
        shutil.move(str(borrador), str(ruta))
        return ruta
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _pesos_texto(v):
    return f"{v:,.0f}".replace(",", ".")


def _nit_texto(emp):
    return f"{emp['nit']}-{emp['dv']}" if emp.get("dv") else str(emp.get("nit") or "PENDIENTE")


_FORMAS_SOCIETARIAS = {"SAS", "SA", "LTDA", "LIMITADA", "EU", "SCA", "SCS", "ESP", "SC"}
_MESES = ["ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"]


def empresa_corta(emp, largo=30):
    """Nombre corto para los archivos ({EMPRESA}): razón social en mayúsculas, sin tildes ni forma societaria, con guion bajo.
    Si la empresa no tiene razón social, usa el NIT."""
    texto = unicodedata.normalize("NFKD", emp.get("razon_social") or "").encode("ascii", "ignore").decode("ascii").upper().replace(".", "")
    tokens = re.findall(r"[A-Z0-9]+", texto)
    while tokens and (tokens[-1] in _FORMAS_SOCIETARIAS or (len(tokens[-1]) == 1 and tokens[-1].isalpha())):
        tokens.pop()
    salida = []
    for t in tokens:
        if len("_".join(salida + [t])) > largo:
            break
        salida.append(t)
    if not salida and tokens:
        salida = [tokens[0][:largo]]
    return "_".join(salida) or re.sub(r"\D", "", str(emp.get("nit") or "")) or "EMPRESA"


def nombre_entregable(modulo, tipo, empresa, periodo=None, anio=None, registro=None):
    """Nombre del archivo que fija modulos.json. tipo: 'excel' o 'word'. periodo 'AAAA-MM' para {MMMAAAA}; anio para {AAAA}."""
    reg = registro or cargar_registro()
    m = next((x for x in reg["modulos"] if x["id"] == modulo), None)
    if m is None:
        raise ValueError(f"Módulo desconocido: {modulo}")
    plantilla = m["entregables"].get(tipo)
    if not plantilla:
        raise ValueError(f"El módulo {modulo} no tiene entregable de tipo {tipo}")
    datos = {"EMPRESA": empresa_corta(empresa)}
    if "{MMMAAAA}" in plantilla:
        mm = re.fullmatch(r"(\d{4})-(0[1-9]|1[0-2])", str(periodo or ""))
        if not mm:
            raise ValueError(f"El entregable de {modulo} lleva el período: indíquelo como AAAA-MM")
        datos["MMMAAAA"] = f"{_MESES[int(mm.group(2)) - 1]}{mm.group(1)}"
    if "{AAAA}" in plantilla:
        if not anio:
            raise ValueError(f"El entregable de {modulo} lleva el año: indíquelo")
        datos["AAAA"] = str(anio)
    return plantilla.format(**datos)


RE_SUFIJO_PERIODO = re.compile(r"\d{4}P(?:0[1-9]|1[0-2])")


def con_sufijo(nombre, sufijo):
    """Nombre de un entregable con el período como sufijo: ('PT-IVA_x_EMPRESA.xlsx', '2026P02') -> 'PT-IVA_x_EMPRESA_2026P02.xlsx'.
    Así un módulo que se corre una vez por período (el IVA) no pisa el archivo del período anterior.
    El sufijo es AAAAPNN: el año gravable y el número del período en el formulario, de 01 a 12."""
    if not isinstance(sufijo, str) or not RE_SUFIJO_PERIODO.fullmatch(sufijo):
        raise ValueError(f"El período del nombre va como AAAAPNN (año y número del período, por ejemplo 2026P02); recibí {sufijo!r}")
    if not isinstance(nombre, str):
        raise ValueError("El nombre del archivo debe ser un texto")
    base, punto, extension = nombre.rpartition(".")
    if not punto or not base or not extension:
        raise ValueError(f"El nombre {nombre!r} no tiene extensión: no se puede poner el período antes de ella")
    if re.search(r"_\d{4}P\d{2}$", base):
        raise ValueError(f"El nombre {nombre!r} ya trae un período")
    return f"{base}_{sufijo}.{extension}"


RE_PERIODO_EN_NOMBRE = re.compile(r"_(?:(\d{4})P(0[1-9]|1[0-2])|(" + "|".join(_MESES) + r")(\d{4}))(?=[_.])", re.IGNORECASE)


def periodo_de_nombre(nombre):
    """Período que trae el nombre de un entregable por período, con su orden cronológico: 'Conciliacion_..._NOV2026.xlsx' da
    ('NOV2026', 202611) y 'PT-IVA_..._2026P02.xlsx' da ('2026P02', 202602). Vale el último período del nombre; None si no trae uno
    reconocible (nunca se inventa). Es la lectura inversa de nombre_entregable (con período) y de con_sufijo."""
    hallados = list(RE_PERIODO_EN_NOMBRE.finditer(nombre))
    if not hallados:
        return None
    anio_iva, numero, mes, anio_mes = hallados[-1].groups()
    if anio_iva:
        return f"{anio_iva}P{numero}", int(anio_iva) * 100 + int(numero)
    mes = mes.upper()
    return f"{mes}{anio_mes}", int(anio_mes) * 100 + _MESES.index(mes) + 1


FILA_ENCABEZADO = 6
LEYENDA_IA = "La IA propone; el contador decide y firma. Todo asiento queda en estado PROPUESTO."


def estilos():
    from openpyxl.styles import Alignment, Font, PatternFill
    return {"normal": Font(name=FUENTE, size=10), "negrita": Font(name=FUENTE, size=10, bold=True),
            "titulo": Font(name=FUENTE, size=12, bold=True, color="1F3864"), "enc_font": Font(name=FUENTE, size=10, bold=True, color="FFFFFF"),
            "enc_fill": PatternFill("solid", fgColor="1F3864"), "amarillo": PatternFill("solid", fgColor="FFFF00"),
            "azul": Font(name=FUENTE, size=10, color="0000FF"), "ajuste": Alignment(wrap_text=True, vertical="top")}


def escribir_titulo(ws, ref, titulo, empresa, corte, periodo=None, materialidad=None):
    """Bloque de título de las filas 1 a 4: papel y nombre, empresa y NIT, corte (período, materialidad) y leyenda del método."""
    s = estilos()
    extra = f" · Período: {periodo}" if periodo else ""
    mat = f" · Materialidad: {_pesos_texto(materialidad)}" if materialidad is not None else ""
    filas = [f"{ref} {titulo}".strip(), f"{empresa.get('razon_social') or 'RAZÓN SOCIAL PENDIENTE'} · NIT {_nit_texto(empresa)}",
             f"Corte: {corte}{extra}{mat}", LEYENDA_IA]
    for i, t in enumerate(filas, 1):
        c = ws.cell(i, 1, t)
        c.font = s["titulo"] if i == 1 else s["normal"]


def _ajustar_anchos(ws, enc, filas):
    from openpyxl.utils import get_column_letter
    for j, e in enumerate(enc, 1):
        largo = max([len(str(e))] + [len(str(f[j - 1])) for f in filas if j - 1 < len(f) and f[j - 1] is not None and not str(f[j - 1]).startswith("=")])
        ws.column_dimensions[get_column_letter(j)].width = min(max(12, largo + 2), 60)


def escribir_tabla(ws, enc, filas, formatos=None, param=(), fila_enc=FILA_ENCABEZADO):
    """Encabezado en la fila 6 (azul, letra blanca), datos debajo en Arial 10, celdas de parámetro en amarillo y panel congelado."""
    s = estilos()
    for j, e in enumerate(enc, 1):
        c = ws.cell(fila_enc, j, e)
        c.font, c.fill, c.alignment = s["enc_font"], s["enc_fill"], s["ajuste"]
    for i, fila in enumerate(filas, fila_enc + 1):
        for j, v in enumerate(fila, 1):
            c = ws.cell(i, j, v)
            c.font, c.alignment = s["normal"], s["ajuste"]
            f = (formatos or {}).get(enc[j - 1]) if j - 1 < len(enc) else None
            if f:
                c.number_format = FORMATOS.get(f, f)
    for ref in param:
        ws[ref].fill, ws[ref].font = s["amarillo"], s["azul"]
    _ajustar_anchos(ws, enc, filas)
    ws.freeze_panes = ws.cell(fila_enc + 1, 1)


def normalizar_control(nombre, esperado=None, obtenido=None, tolerancia=1, nota="", na_motivo=None):
    """Un control con resultado se evalúa con fórmula; sin resultado es N/A y exige el motivo (nunca un OK vacuo)."""
    if obtenido is None and not na_motivo:
        raise ValueError(f"El control «{nombre}» no tiene resultado: indique na_motivo (por qué no se pudo evaluar)")
    return {"nombre": nombre, "esperado": esperado, "obtenido": obtenido, "tolerancia": tolerancia,
            "nota": nota or na_motivo or "", "na": obtenido is None}


def escribir_controles(ws, controles, fila_enc=FILA_ENCABEZADO):
    """Tabla de controles: Esperado, Obtenido, Diferencia y Estado (OK / REVISAR) en fórmula; sin resultado, N/A con su motivo."""
    enc = ["#", "Control", "Esperado", "Obtenido", "Diferencia", "Tolerancia", "Estado", "Nota"]
    filas = []
    for i, c in enumerate(controles, 1):
        r = fila_enc + i
        if c["na"]:
            filas.append([i, c["nombre"], c["esperado"], "N/A", "N/A", c["tolerancia"], "N/A", c["nota"]])
        else:
            filas.append([i, c["nombre"], c["esperado"], c["obtenido"], f"=D{r}-C{r}", c["tolerancia"],
                          f'=IF(ABS(E{r})<=F{r},"OK","REVISAR")', c["nota"]])
    escribir_tabla(ws, enc, filas, formatos={"Esperado": "pesos", "Obtenido": "pesos", "Diferencia": "pesos"}, fila_enc=fila_enc)


class PapelTrabajo:
    FILA_ENCABEZADO = FILA_ENCABEZADO

    def __init__(self, modulo, empresa, corte, materialidad=None, periodo=None, registro=None, primer_id=1):
        """primer_id: número del primer hallazgo del papel. Es 1, salvo que el módulo se corra varias veces (el IVA, uno por período):
        entonces continúa la numeración de los otros papeles del módulo para que los IDs sean únicos en la carpeta."""
        self.reg = registro or cargar_registro()
        m = next((x for x in self.reg["modulos"] if x["id"] == modulo), None)
        if m is None:
            raise ValueError(f"Módulo desconocido: {modulo}")
        if isinstance(primer_id, bool) or not isinstance(primer_id, int) or primer_id < 1:
            raise ValueError(f"primer_id debe ser un entero desde 1 (el número del primer hallazgo del papel); recibí {primer_id!r}")
        self.m, self.empresa, self.corte, self.materialidad, self.periodo, self.primer_id = m, dict(empresa), corte, materialidad, periodo, primer_id
        self._lectura, self._hojas, self._controles = None, {}, []
        self.hallazgos, self.asientos = [], []

    # ----------------------------------------------------------- captura
    def lectura(self, archivos=(), parametros=(), supuestos=(), normas=()):
        """archivos: [(descripcion, detalle)]; parametros: [(nombre, valor, fuente)];
        supuestos: [texto]; normas: [(cita, verificada)]. Una norma no verificada se marca [POR VERIFICAR]."""
        for p in parametros:
            if len(p) != 3 or not p[2]:
                raise ValueError("Cada parámetro necesita nombre, valor y fuente (documento, DEFECTO DEL MÉTODO, PENDIENTE o decisión del contador)")
        self._lectura = {"archivos": list(archivos), "parametros": list(parametros), "supuestos": list(supuestos), "normas": list(normas)}

    def hoja(self, nombre, encabezados, filas, formatos=None, nota=None, celdas_parametro=()):
        """Hoja libre con titulo estandar. Un texto que empieza por '=' se escribe como formula viva."""
        self._hojas[nombre] = {"enc": list(encabezados), "filas": [list(f) for f in filas], "formatos": formatos or {},
                               "nota": nota, "param": list(celdas_parametro)}

    def hallazgo(self, cuenta, tercero, descripcion, valor, norma, responsable, asientos=None, estado=None, prioridad=None, fecha_limite=None):
        m = self.m
        if not m["prefijo_id"] or not m["hoja_hallazgos"]:
            raise ValueError(f"El módulo {m['id']} no registra hallazgos")
        if isinstance(valor, bool) or not isinstance(valor, (int, float)):
            raise ValueError("El valor del hallazgo debe ser numérico")
        if prioridad is None:
            if self.materialidad is None:
                raise ValueError("Falta la materialidad: corra P1 o, si no se puede, pase prioridad=plantillas.SIN_DEFINIR "
                                 f"(\"{SIN_DEFINIR}\") y decláreselo al contador en la hoja Lectura")
            prioridad = prioridad_por_materialidad(valor, self.materialidad)
        if prioridad == SIN_DEFINIR:
            if self.materialidad is not None:
                raise ValueError("Hay materialidad: la prioridad se clasifica contra ella y no puede quedar «Sin definir»")
        elif prioridad not in PRIORIDADES:
            raise ValueError("La prioridad debe ser Alta, Media o Baja («Sin definir» solo si la materialidad está pendiente)")
        estado = estado or ("PROPUESTO" if asientos else "PRESUNTA")
        if estado not in m["estados_permitidos"]:
            raise ValueError(f"Estado {estado} no permitido en {m['id']}: {m['estados_permitidos']}")
        if estado == "PROPUESTO" and not asientos:
            raise ValueError("Un hallazgo PROPUESTO necesita al menos un asiento")
        if not responsable:
            raise ValueError("Todo hallazgo lleva responsable (cargo)")
        id_ = f"{m['prefijo_id']}-{self.primer_id + len(self.hallazgos):02d}"
        nuevos, partes = [], []
        for a in asientos or []:
            if not a.get("debito") or not a.get("credito"):
                raise ValueError("Cada asiento necesita cuenta débito y cuenta crédito")
            if isinstance(a.get("valor"), bool) or not isinstance(a.get("valor"), (int, float)) or a["valor"] <= 0:
                raise ValueError("El valor de cada asiento debe ser un número positivo")
            nuevos.append({"id": id_, "ref": m["ref_papel"], "debito": a["debito"], "credito": a["credito"],
                           "tercero": a.get("tercero", tercero or ""), "valor": a["valor"], "nota": a.get("nota", ""), "estado": estado})
            partes.append(f"D {a['debito']} / C {a['credito']} por {_pesos_texto(a['valor'])}")
        self.asientos.extend(nuevos)
        self.hallazgos.append({"id_hallazgo": id_, "nit": _nit_texto(self.empresa), "empresa": self.empresa.get("razon_social") or "PENDIENTE",
                               "ref_papel": m["ref_papel"], "cuenta": cuenta, "tercero": tercero or "", "descripcion": descripcion, "valor": valor,
                               "norma": norma or "[POR VERIFICAR]", "prioridad": prioridad, "asiento_propuesto": "; ".join(partes),
                               "estado": estado, "responsable": responsable, "fecha_limite": fecha_limite or "[NO DISPONIBLE]"})
        return id_

    def control(self, nombre, esperado=None, obtenido=None, tolerancia=1, nota="", na_motivo=None):
        """Un control con resultado se evalua con formula; sin resultado es N/A y exige el motivo (nunca un OK vacuo)."""
        self._controles.append(normalizar_control(nombre, esperado, obtenido, tolerancia, nota, na_motivo))

    # ----------------------------------------------------------- escritura
    def _estilos(self):
        return estilos()

    def _titulo(self, ws, titulo):
        escribir_titulo(ws, self.m["ref_papel"], titulo, self.empresa, self.corte, self.periodo, self.materialidad)

    def _tabla(self, ws, enc, filas, formatos=None, param=()):
        escribir_tabla(ws, enc, filas, formatos, param, self.FILA_ENCABEZADO)

    def _hoja_lectura(self, wb):
        s, ws, L = self._estilos(), wb.create_sheet("Lectura"), self._lectura
        self._titulo(ws, "Lectura de insumos, parámetros y supuestos")
        fila = self.FILA_ENCABEZADO

        def seccion(titulo, enc):
            nonlocal fila
            for j, e in enumerate([titulo] + enc[1:], 1):
                c = ws.cell(fila, j, e)
                c.font, c.fill = s["enc_font"], s["enc_fill"]
            fila += 1

        seccion("Archivos leídos", ["Archivos leídos", "Detalle de la lectura", ""])
        for d, det in L["archivos"] or [("(ninguno)", "")]:
            ws.cell(fila, 1, d).font = s["normal"]
            ws.cell(fila, 2, det).font = s["normal"]
            fila += 1
        fila += 1
        seccion("Parámetro", ["Parámetro", "Valor", "Fuente"])
        for nombre, valor, fuente in L["parametros"] or [("(ninguno)", "", "")]:
            ws.cell(fila, 1, nombre).font = s["normal"]
            c = ws.cell(fila, 2, "[NO DISPONIBLE]" if valor in (None, "") and fuente else valor)
            c.font, c.fill = s["azul"], s["amarillo"]
            ws.cell(fila, 3, fuente).font = s["normal"]
            fila += 1
        fila += 1
        seccion("Supuestos y datos no disponibles", ["Supuestos y datos no disponibles", "", ""])
        sin_definir = sum(1 for h in self.hallazgos if h["prioridad"] == SIN_DEFINIR)
        supuestos = list(L["supuestos"])
        if sin_definir:
            supuestos.append(f"Materialidad PENDIENTE: la prioridad de {sin_definir} hallazgo(s) quedó «{SIN_DEFINIR}». "
                             "Corra P1 y vuelva a correr este módulo para clasificarlos.")
        for t in supuestos or ["(ninguno)"]:
            ws.cell(fila, 1, t).font = s["normal"]
            fila += 1
        fila += 1
        seccion("Normas citadas", ["Normas citadas", "Estado de la cita", ""])
        for cita, verificada in L["normas"] or [("(ninguna)", True)]:
            ws.cell(fila, 1, cita).font = s["normal"]
            ws.cell(fila, 2, "verificada" if verificada else "[POR VERIFICAR]").font = s["normal"]
            fila += 1
        ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 48, 52, 44

    def _hoja_hallazgos(self, wb):
        ws = wb.create_sheet(self.m["hoja_hallazgos"])
        cols = self.reg["columnas_hallazgo"]
        self._titulo(ws, f"Hallazgos: {self.m['nombre']}")
        self._tabla(ws, cols, [[h[c] for c in cols] for h in self.hallazgos], formatos={"valor": "pesos"})
        return ws

    def _hoja_ajustes(self, wb):
        ws = wb.create_sheet("Ajustes_propuestos")
        cols = self.reg["columnas_asiento"]
        self._titulo(ws, "Asientos propuestos (estado PROPUESTO; la IA propone, el contador decide y firma)")
        filas = [[a["id"], a["ref"], a["debito"], a["credito"], a["tercero"], a["valor"], a["nota"], a["estado"]] for a in self.asientos]
        self._tabla(ws, cols, filas, formatos={"Valor": "pesos"})
        ini, fin = self.FILA_ENCABEZADO + 1, max(self.FILA_ENCABEZADO + 1, self.FILA_ENCABEZADO + len(filas))
        s, td = self._estilos(), fin + 2
        for k, (et, f) in enumerate([("Total débitos", f'=SUMIF(C{ini}:C{fin},"<>",F{ini}:F{fin})'),
                                     ("Total créditos", f'=SUMIF(D{ini}:D{fin},"<>",F{ini}:F{fin})'),
                                     ("Diferencia", f"=F{td}-F{td + 1}")]):
            ws.cell(td + k, 1, et).font = s["negrita"]
            c = ws.cell(td + k, 6, f)
            c.font, c.number_format = s["negrita"], FORMATOS["pesos"]
        self._fila_diferencia = td + 2
        return ws

    def _hoja_control(self, wb):
        ws = wb.create_sheet("Control")
        self._titulo(ws, "Control y autocontrol")
        controles = list(self._controles)
        if self.m["hoja_hallazgos"]:
            ini, fin = self.FILA_ENCABEZADO + 1, self.FILA_ENCABEZADO + max(1, len(self.hallazgos))
            controles.append({"nombre": "Hallazgos registrados = filas de la hoja " + self.m["hoja_hallazgos"], "esperado": len(self.hallazgos),
                              "obtenido": f"=COUNTA('{self.m['hoja_hallazgos']}'!A{ini}:A{fin})" if self.hallazgos else 0, "tolerancia": 0, "nota": "", "na": False})
            if "Ajustes_propuestos" in self.m["hojas"]:
                controles.append({"nombre": "Débitos menos créditos en Ajustes_propuestos", "esperado": 0,
                                  "obtenido": f"=Ajustes_propuestos!F{self._fila_diferencia}", "tolerancia": 0.5, "nota": "Debe ser cero", "na": False})
        escribir_controles(ws, controles, self.FILA_ENCABEZADO)

    def guardar(self, ruta, validar=True, recalcular=False):
        from openpyxl import Workbook
        m = self.m
        faltan = []
        for nombre in m["hojas_minimas"]:
            if nombre == "Lectura" and self._lectura is None:
                faltan.append(nombre)
            elif nombre not in ("Lectura", m["hoja_hallazgos"], "Ajustes_propuestos", "Control") and nombre not in self._hojas:
                faltan.append(nombre)
        if faltan:
            raise ValueError(f"Faltan hojas obligatorias para {m['id']}: {', '.join(faltan)}")
        wb = Workbook()
        wb.remove(wb.active)
        for nombre in m["hojas"]:
            if nombre == "Lectura" and self._lectura is not None:
                self._hoja_lectura(wb)
            elif nombre == m["hoja_hallazgos"]:
                self._hoja_hallazgos(wb)
            elif nombre == "Ajustes_propuestos":
                self._hoja_ajustes(wb)
            elif nombre == "Control":
                self._hoja_control(wb)
            elif nombre in self._hojas:
                h = self._hojas[nombre]
                ws = wb.create_sheet(nombre)
                self._titulo(ws, h["nota"] or nombre.replace("_", " "))
                self._tabla(ws, h["enc"], h["filas"], h["formatos"], h["param"])
        for nombre, h in self._hojas.items():
            if nombre not in wb.sheetnames:
                ws = wb.create_sheet(nombre)
                self._titulo(ws, h["nota"] or nombre.replace("_", " "))
                self._tabla(ws, h["enc"], h["filas"], h["formatos"], h["param"])
        return _guardar_con_validacion(ruta, wb.save, m["id"], validar, recalcular)


class InformeWord:
    """Informe de ocho secciones del metodo; termina siempre con el aviso de IA."""

    def __init__(self, modulo, empresa, corte, titulo=None, registro=None):
        reg = registro or cargar_registro()
        self.m = next((x for x in reg["modulos"] if x["id"] == modulo), None)
        if self.m is None:
            raise ValueError(f"Módulo desconocido: {modulo}")
        self.empresa, self.corte = dict(empresa), corte
        self.titulo = titulo or f"Informe {self.m['ref_papel']}: {self.m['nombre']}"
        self._sec = {n: {"parrafos": [], "tablas": []} for n in range(1, 9)}
        self._anexos = []

    def seccion(self, numero, parrafos=(), tabla=None):
        if numero not in self._sec:
            raise ValueError("Las secciones van de 1 a 8")
        self._sec[numero]["parrafos"].extend(parrafos)
        if tabla:
            self._sec[numero]["tablas"].append(tabla)

    def tabla_hallazgos(self, hallazgos):
        filas = [[h["id_hallazgo"], h["descripcion"], _pesos_texto(h["valor"]), h["norma"], h["prioridad"], h["estado"]] for h in hallazgos]
        self._sec[4]["tablas"].append((["ID", "Descripción", "Valor", "Norma", "Prioridad", "Estado"], filas))

    def plan_accion(self, filas):
        self._sec[7]["tablas"].append((["Qué", "Cargo", "Fecha"], [[q, c, f or "[NO DISPONIBLE]"] for q, c, f in filas]))

    def anexo(self, titulo, parrafos=(), tabla=None):
        self._anexos.append((titulo, list(parrafos), tabla))

    @staticmethod
    def _tabla_word(doc, enc, filas):
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        t = doc.add_table(rows=1, cols=len(enc))
        t.style = "Table Grid"
        for j, e in enumerate(enc):
            celda = t.rows[0].cells[j]
            celda.text = ""
            run = celda.paragraphs[0].add_run(str(e))
            run.bold = True
            sh = OxmlElement("w:shd")
            sh.set(qn("w:val"), "clear")
            sh.set(qn("w:fill"), "D9E2F3")
            celda._tc.get_or_add_tcPr().append(sh)
        for fila in filas:
            cel = t.add_row().cells
            for j, v in enumerate(fila):
                cel[j].text = "" if v is None else str(v)
        doc.add_paragraph()

    def guardar(self, ruta, validar=True):
        import docx
        from docx.shared import Pt
        vacias = [n for n, s in self._sec.items() if not s["parrafos"] and not s["tablas"]]
        if vacias:
            raise ValueError(f"Secciones sin contenido: {vacias}. El informe lleva las ocho secciones.")
        d = docx.Document()
        for nombre in ("Normal", "Heading 1", "Heading 2", "Title"):
            st = d.styles[nombre]
            st.font.name = FUENTE
            st.element.rPr.rFonts.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia", FUENTE)
        d.styles["Normal"].font.size = Pt(10.5)
        d.add_heading(self.titulo, level=0)
        d.add_paragraph(f"{self.empresa.get('razon_social') or 'RAZÓN SOCIAL PENDIENTE'} · NIT {_nit_texto(self.empresa)} · Corte: {self.corte}")
        for n, titulo in enumerate(SECCIONES_INFORME, 1):
            d.add_heading(f"{n}. {titulo}", level=1)
            for p in self._sec[n]["parrafos"]:
                d.add_paragraph(p)
            for enc, filas in self._sec[n]["tablas"]:
                self._tabla_word(d, enc, filas)
        for titulo, parrafos, tabla in self._anexos:
            d.add_heading(titulo, level=1)
            for p in parrafos:
                d.add_paragraph(p)
            if tabla:
                self._tabla_word(d, *tabla)
        cierre = d.add_paragraph()
        r = cierre.add_run(DISCLAIMER)
        r.italic = True
        return _guardar_con_validacion(ruta, d.save, self.m["id"], validar)
