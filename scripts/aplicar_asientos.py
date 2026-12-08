# -*- coding: utf-8 -*-
"""Aplica los asientos PROPUESTO de la matriz consolidada sobre el balance de prueba y arma el balance ajustado PRELIMINAR.

El balance ajustado alimenta el cuadre de las notas (M9) y el papel de revisión final. Es una propuesta: la IA propone, el contador decide y firma.

Reglas (no se adivina nada):
  - Solo se aplican los asientos en estado PROPUESTO. Los PRESUNTA y los demás estados no se tocan.
  - Cada asiento se aplica por cuenta y por tercero. Si el tercero no figura en la cuenta se crea una fila nueva y se avisa.
    Si el asiento no trae tercero y la cuenta tiene un solo tercero, se aplica a esa fila; si tiene varios, se crea una fila sin tercero y se avisa.
  - Una cuenta marcada «cuenta por crear» se agrega como fila nueva. Una cuenta que no existe y no está marcada se agrega y se avisa.
  - Un asiento sin código de cuenta, con una cuenta de nivel superior (con subcuentas) o con valor no válido no se aplica.
    Si una línea de un hallazgo no se puede aplicar, no se aplica ninguna línea de ese hallazgo.
  - El balance de origen y la matriz no se modifican. Si el balance de origen ya trae ajustes, se parte del saldo antes de ajustes y se avisa.

Uso:
  python aplicar_asientos.py <balance.xlsx> <matriz_consolidada.xlsx> [--salida RUTA.xlsx] [--excluir ID [ID ...]] [--hoja HOJA] [--json]

Salida por defecto: <carpeta de la matriz>/Balance_Ajustado_PRELIMINAR_<EMPRESA>.xlsx con las hojas
  Origen, Balance (15 columnas que leen lector_balance.py y cuadre_notas.py), Asientos_aplicados y Control.
Códigos de salida: 0 todo aplicado; 1 hay asientos PROPUESTO que no se pudieron aplicar (el archivo se escribe igual); 2 no se pudo leer algún insumo.
"""
import argparse
import json
import math
import re
import shutil
import sys
import tempfile
from collections import defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # con python -I la carpeta del script no entra sola al path

import consolidar_matriz as C
import lector_balance as LB
import plantillas as P
import verificar_entregable as V

COLUMNAS_BALANCE = ["Nivel", "Transaccional", "Código cuenta contable", "Nombre cuenta contable", "Identificación tercero", "Nombre tercero",
                    "Saldo inicial", "Movimiento débito", "Movimiento crédito", "Saldo final antes de ajustes", "Ajustes débito",
                    "Ajustes crédito", "Ajustes aplicados (id origen)", "Saldo final ajustado", "Observación"]
COLUMNAS_ASIENTO = ["id_hallazgo", "ref_papel", "Débito", "Crédito", "Tercero", "Valor", "Nota", "Estado"]
APLICADO, OMITIDO = "APLICADO", "OMITIDO"
CLASES_RESULTADO = ("4", "5", "6", "7")
FONDO_NUEVA = "FCE4D6"
FILA_INI = P.FILA_ENCABEZADO + 1
COL_AJUSTADO = 14
VALORES_EN_PESOS_DE_ORIGEN = ("Total de valores aplicados", "Efecto en el resultado del ejercicio")
RECALCULO_OK = "Valores recalculados con LibreOffice; las fórmulas siguen vivas."
RE_POR_CREAR = re.compile(r"\(?\s*cuenta\s+por\s+crear\s*\)?", re.IGNORECASE)
RE_CODIGO = re.compile(r"^\s*(\d+(?:[.\-]\d+)*)")


def _p(nivel, codigo, mensaje, donde=""):
    return {"nivel": nivel, "codigo": codigo, "mensaje": mensaje, "donde": donde}


def _clave_id(v):
    return str(v or "").strip().upper()


# ------------------------------------------------------------------ lectura de los datos del asiento
def _valor(v):
    """Valor del asiento: número finito mayor que cero (acepta texto con formato colombiano). None si no sirve."""
    if v is None or isinstance(v, bool):
        return None
    x = LB.a_numero(v)
    if x is None or not math.isfinite(x) or x <= 0:
        return None
    return float(x)


def _cuenta(texto):
    """'13300501 Anticipos (cuenta por crear)' -> código, nombre y si viene marcada por crear. None si no trae código."""
    t = str(texto or "")
    por_crear = bool(RE_POR_CREAR.search(t))
    t = RE_POR_CREAR.sub(" ", t)
    m = RE_CODIGO.match(t)
    if not m:
        return None
    nombre = re.sub(r"\s+", " ", t[m.end():]).strip(" -:()\t")
    return {"codigo": re.sub(r"\D", "", m.group(1)), "nombre": nombre, "por_crear": por_crear}


def _clave_nombre(t):
    return re.sub(r"[^a-z0-9]", "", LB.norm(t))


def _nit_de(t):
    """'800.000.021-5' -> '800000021' (sin dígito de verificación). None si el texto no es solo un NIT."""
    s = str(t or "").strip()
    if not re.fullmatch(r"\d[\d.\s]*(?:-\s*\d)?", s):
        return None
    return re.sub(r"\D", "", s.split("-")[0]) or None


def _mismo_tercero(fila, texto):
    k = _clave_nombre(texto)
    if k and k == _clave_nombre(fila["tercero"]):
        return True
    n = _nit_de(texto)
    return bool(n) and n == _nit_de(fila["nit"])


def _planear(a, codigos, prefijos):
    """Valida un asiento sin tocar el balance. Devuelve valor, cuentas y la lista de errores (código, mensaje)."""
    errores = []
    valor = _valor(a.get("Valor"))
    if valor is None:
        errores.append(("VALOR_INVALIDO", f"El valor {a.get('Valor')!r} no es un número mayor que cero."))
    cuentas = {}
    for lado, clave in (("débito", "Débito"), ("crédito", "Crédito")):
        c = _cuenta(a.get(clave))
        if c is None:
            errores.append(("CUENTA_SIN_CODIGO", f"La cuenta del {lado} no trae código ({a.get(clave)!r}); asígnelo en el papel de trabajo."))
        elif c["codigo"] not in codigos and c["codigo"] in prefijos:
            errores.append(("CUENTA_NO_TRANSACCIONAL", f"La cuenta {c['codigo']} del {lado} es de un nivel superior (tiene subcuentas en el balance); "
                            "el asiento debe indicar la subcuenta."))
        cuentas[lado] = c
    return {"valor": valor, "deb": cuentas["débito"], "cre": cuentas["crédito"], "errores": errores}


# ------------------------------------------------------------------ filas del balance
def _fila_de(r, campo):
    return {"codigo": r["codigo"], "nombre_cuenta": r.get("nombre_cuenta", ""), "nit": r.get("nit", ""), "tercero": r.get("tercero", ""),
            "nivel": r.get("nivel", ""), "saldo_inicial": r.get("saldo_inicial", 0.0), "debito": r.get("debito", 0.0), "credito": r.get("credito", 0.0),
            "saldo_antes": r.get(campo, 0.0), "ajuste_debito": 0.0, "ajuste_credito": 0.0, "ids": [], "nueva": False, "observacion": "",
            "fila_origen": r.get("fila_excel")}


def _insertar(filas, nueva):
    """Después de la última fila de la misma cuenta; si la cuenta es nueva, antes de la primera fila con un código mayor."""
    ultima = max((i for i, f in enumerate(filas) if f["codigo"] == nueva["codigo"]), default=None)
    if ultima is None:
        pos = next((i for i, f in enumerate(filas) if f["codigo"] > nueva["codigo"]), len(filas))
    else:
        pos = ultima + 1
    filas.insert(pos, nueva)


def _destino(filas, originales, cuenta, tercero, id_, problemas):
    """Fila del balance que recibe una línea del asiento; si no existe, la crea y deja constancia."""
    codigo = cuenta["codigo"]
    del_codigo = [f for f in filas if f["codigo"] == codigo]
    if cuenta["por_crear"] and del_codigo:
        problemas.append(_p("AVISO", "CUENTA_POR_CREAR_YA_EXISTE",
                            f"El asiento {id_} marca la cuenta {codigo} como por crear, pero ya existe en el balance; se usó la existente.", id_))
    if tercero:
        for f in del_codigo:
            if _mismo_tercero(f, tercero):
                return f
    else:
        propias = originales.get(codigo, [])
        if len(propias) > 1:
            problemas.append(_p("AVISO", "TERCERO_NO_IDENTIFICADO",
                                f"El asiento {id_} no indica el tercero y la cuenta {codigo} tiene {len(propias)} terceros; "
                                "se registró en una fila sin tercero. Asigne el tercero.", id_))
        if len(propias) == 1:
            return propias[0]
        for f in del_codigo:
            if f["nueva"] and not f["tercero"] and not f["nit"]:
                return f
    if del_codigo:
        nombre, nivel = del_codigo[0]["nombre_cuenta"], del_codigo[0]["nivel"]
        if tercero:
            problemas.append(_p("AVISO", "TERCERO_NUEVO",
                                f"El tercero {tercero} no figura en la cuenta {codigo}; el asiento {id_} creó una fila nueva. "
                                "Verifique que no sea otra forma de escribir un tercero que ya existe.", id_))
            observacion = f"Tercero nuevo en la cuenta, creado por {id_}."
        else:
            observacion = f"Fila sin tercero creada por {id_}: la cuenta tiene varios terceros y el asiento no indica cuál. Asigne el tercero."
    else:
        nombre, nivel = cuenta["nombre"], ""
        if cuenta["por_crear"]:
            observacion = f"Cuenta por crear propuesta en {id_}: créela en el catálogo de cuentas de la empresa antes de contabilizar."
        else:
            problemas.append(_p("AVISO", "CUENTA_NO_ENCONTRADA",
                                f"La cuenta {codigo} no existe en el balance; el asiento {id_} creó una fila nueva. Verifique el código.", id_))
            observacion = f"Cuenta que no existía en el balance de origen, creada por {id_}. Verifique el código."
    nit = _nit_de(tercero)
    nueva = {"codigo": codigo, "nombre_cuenta": nombre, "nit": nit or "", "tercero": "" if nit else str(tercero or "").strip(), "nivel": nivel,
             "saldo_inicial": 0.0, "debito": 0.0, "credito": 0.0, "saldo_antes": 0.0, "ajuste_debito": 0.0, "ajuste_credito": 0.0,
             "ids": [], "nueva": True, "observacion": observacion, "fila_origen": None}
    _insertar(filas, nueva)
    return nueva


def _omitido(a, id_, motivo):
    return {"id_hallazgo": id_, "motivo": motivo, "asiento": dict(a)}


# ------------------------------------------------------------------ aplicar
def aplicar(balance, asientos, excluir=None, hoja=None):
    """Aplica los asientos PROPUESTO al balance (sin modificar el archivo) y devuelve filas, aplicados, omitidos, problemas y totales."""
    try:
        b = LB.leer_balance(str(balance), hoja)
    except LB.BalanceError:
        raise
    except Exception as e:
        raise LB.BalanceError(f"No se pudo leer el balance ({type(e).__name__}): {e}") from e
    campo = b.campo_saldo
    filas = [_fila_de(r, campo) for r in b.filas]
    originales = defaultdict(list)
    for f in filas:
        originales[f["codigo"]].append(f)
    codigos = set(originales)
    prefijos = {c[:k] for c in codigos for k in range(1, len(c))}
    problemas = []
    if "saldo_final" in b.columnas and "saldo_final_ajustado" in b.columnas and \
            any(abs(r.get("saldo_final_ajustado", 0.0) - r.get("saldo_final", 0.0)) > LB.TOL for r in b.filas):
        problemas.append(_p("AVISO", "BALANCE_CON_AJUSTES_PREVIOS",
                            "El balance de origen ya trae ajustes en «Saldo final ajustado». Este archivo parte del saldo ANTES de ajustes, "
                            "así que esos ajustes previos no se conservan."))

    excluir_k = {_clave_id(x) for x in (excluir or []) if _clave_id(x)}
    for x in sorted(excluir_k - {_clave_id(a.get("id_hallazgo")) for a in asientos}):
        problemas.append(_p("AVISO", "EXCLUIR_NO_ENCONTRADO", f"El id {x} que se pidió excluir no está en los asientos de la matriz; revise cómo lo escribió.", x))

    omitidos, grupos, esperados = [], {}, 0
    for a in asientos:
        id_ = str(a.get("id_hallazgo") or "").strip()
        estado = str(a.get("Estado") or "").strip().upper()
        if _clave_id(id_) in excluir_k:
            omitidos.append(_omitido(a, id_, "excluido por el contador"))
        elif estado != "PROPUESTO":
            omitidos.append(_omitido(a, id_, f"estado {estado or 'vacío'}: solo se aplican los PROPUESTO"))
        else:
            esperados += 1
            if id_:
                grupos.setdefault(_clave_id(id_), []).append(a)
            else:
                problemas.append(_p("ERROR", "ID_VACIO", "Un asiento PROPUESTO no trae id de hallazgo; no se aplica porque no se podría rastrear."))
                omitidos.append(_omitido(a, id_, "ID_VACIO: el asiento no trae id de hallazgo"))

    aplicados = []
    for grupo in grupos.values():
        id_ = str(grupo[0]["id_hallazgo"]).strip()
        planes = [_planear(a, codigos, prefijos) for a in grupo]
        if any(p["errores"] for p in planes):
            for a, plan in zip(grupo, planes):
                for codigo, mensaje in plan["errores"]:
                    problemas.append(_p("ERROR", codigo, mensaje, id_))
                motivo = "; ".join(f"{c}: {m}" for c, m in plan["errores"]) or "otra línea del mismo hallazgo no se pudo aplicar, por eso no se aplicó esta"
                omitidos.append(_omitido(a, id_, motivo))
            continue
        for a, plan in zip(grupo, planes):
            tercero = str(a.get("Tercero") or "").strip()
            deb = _destino(filas, originales, plan["deb"], tercero, id_, problemas)
            cre = _destino(filas, originales, plan["cre"], tercero, id_, problemas)
            deb["ajuste_debito"] += plan["valor"]
            cre["ajuste_credito"] += plan["valor"]
            for f in (deb, cre):
                if id_ not in f["ids"]:
                    f["ids"].append(id_)
            aplicados.append({**a, "Valor": plan["valor"]})
    if not aplicados:
        problemas.append(_p("AVISO", "SIN_ASIENTOS_APLICADOS", "No se aplicó ningún asiento: el balance ajustado queda igual al balance de origen."))
    for f in filas:
        f["ajuste_debito"], f["ajuste_credito"] = round(f["ajuste_debito"], 2), round(f["ajuste_credito"], 2)
    return {"balance": Path(balance).name, "hoja": b.hoja, "convencion": b.convencion, "metodo_transaccional": b.metodo_transaccional,
            "notas": list(b.notas), "filas": filas, "aplicados": aplicados, "omitidos": omitidos, "problemas": problemas, "esperados": esperados,
            "total_aplicado": round(sum(a["Valor"] for a in aplicados), 2),
            "efecto_resultado": round(sum(f["ajuste_credito"] - f["ajuste_debito"] for f in filas if f["codigo"][:1] in CLASES_RESULTADO), 2)}


# ------------------------------------------------------------------ la matriz
def leer_asientos_de_matriz(ruta):
    """Filas de la hoja Asientos_propuestos de la matriz consolidada (8 columnas del método). Rechaza una matriz con otro encabezado."""
    import openpyxl
    try:
        wbf, wbv = openpyxl.load_workbook(ruta), openpyxl.load_workbook(ruta, data_only=True)
    except Exception as e:
        raise ValueError(f"No se pudo leer la matriz ({type(e).__name__}): {e}") from e
    if "Asientos_propuestos" not in wbv.sheetnames:
        raise ValueError(f"La matriz {Path(ruta).name} no tiene la hoja Asientos_propuestos; genérela con consolidar_matriz.py")
    problemas = []
    filas = C.leer_tabla(wbf["Asientos_propuestos"], wbv["Asientos_propuestos"], P.cargar_registro()["columnas_asiento"], Path(ruta).name,
                         "Asientos_propuestos", "COLUMNAS_ASIENTO", problemas)
    if filas is None or any(p["nivel"] == "ERROR" for p in problemas):
        raise ValueError(" ".join(p["mensaje"] for p in problemas) or "No se pudieron leer los asientos de la matriz.")
    return filas


def leer_encabezado_matriz(ruta):
    """Empresa (razón social, NIT y dígito de verificación) y corte, tal como los dejó consolidar_matriz.py en el título de la hoja."""
    import openpyxl
    wb = openpyxl.load_workbook(ruta, data_only=True)
    ws = wb["Asientos_propuestos"] if "Asientos_propuestos" in wb.sheetnames else wb.worksheets[0]
    a2, a3 = str(ws["A2"].value or ""), str(ws["A3"].value or "")
    emp = {"razon_social": None, "nit": None, "dv": None}
    m = re.match(r"^(.*?)\s·\sNIT\s(.*)$", a2)
    if m:
        razon = m.group(1).strip()
        emp["razon_social"] = None if razon.upper().startswith("RAZÓN SOCIAL PENDIENTE") else razon or None
        con_dv = re.fullmatch(r"([\d.]+)-(\d)", m.group(2).strip())
        if con_dv:
            emp["nit"], emp["dv"] = re.sub(r"\D", "", con_dv.group(1)), con_dv.group(2)
        elif re.fullmatch(r"[\d.]+", m.group(2).strip()):
            emp["nit"] = re.sub(r"\D", "", m.group(2))
    mc = re.search(r"Corte:\s*(\[[^\]]+\]|[^\s·]+)", a3)
    return emp, (mc.group(1) if mc else "[NO DISPONIBLE]")


def nombre_balance_ajustado(empresa):
    return f"Balance_Ajustado_PRELIMINAR_{P.empresa_corta(empresa)}.xlsx"


# ------------------------------------------------------------------ escritura
def _celda(v):
    """Valor seguro para una celda: números finitos tal cual, el resto como texto."""
    if v is None or (isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v)) or isinstance(v, str):
        return v
    return str(v)


def _como_texto(ws, columnas, fila_ini, fila_fin):
    """Un dato que empieza por «=» es texto de la empresa, no una fórmula: se guarda como texto."""
    for r in range(fila_ini, fila_fin + 1):
        for j in columnas:
            c = ws.cell(r, j)
            if isinstance(c.value, str) and c.value.startswith("="):
                c.data_type = "s"


def _hoja_origen(wb, res, empresa, corte, origen, recalculo):
    ws = wb.create_sheet("Origen")
    P.escribir_titulo(ws, "BALANCE AJUSTADO PRELIMINAR", "(origen y alcance)", empresa, corte)
    filas = [["Estado del archivo", "PRELIMINAR: propuesta para revisión del contador. No es el balance definitivo ni ordena contabilizar nada."],
             ["Balance de origen", origen.get("Balance") or res.get("balance") or "(no indicado)"],
             ["Matriz de hallazgos", origen.get("Matriz") or "(no indicada)"],
             ["Asientos PROPUESTO aplicados", len(res["aplicados"])],
             ["Asientos no aplicados", len(res["omitidos"])],
             ["Total de valores aplicados", res["total_aplicado"]],
             ["Efecto en el resultado del ejercicio", res["efecto_resultado"]],
             ["Cómo leer el efecto", "Negativo: baja la utilidad (más gasto o costo, o menos ingreso). Positivo: la sube."],
             ["Filas nuevas creadas por los asientos", sum(1 for f in res["filas"] if f["nueva"])],
             ["Signos de este archivo", "Débito positivo, crédito negativo." + (" El balance de origen venía con saldos por naturaleza y se convirtió."
                                                                               if res["convencion"] == "por_naturaleza" else "")],
             ["Cuentas transaccionales", res["metodo_transaccional"] or "(no indicado)"],
             ["Recálculo", recalculo]]
    filas += [["Nota del lector del balance", n] for n in res["notas"]]
    filas += [[f"{p['nivel']} {p['codigo']}", f"{p['mensaje']} ({p['donde']})" if p["donde"] else p["mensaje"]] for p in res["problemas"]]
    P.escribir_tabla(ws, ["Dato", "Detalle"], [[_celda(x) for x in f] for f in filas])
    for r in range(FILA_INI, FILA_INI + len(filas)):
        if ws.cell(r, 1).value in VALORES_EN_PESOS_DE_ORIGEN:  # los conteos de asientos y filas no son pesos
            ws.cell(r, 2).number_format = P.FORMATOS["pesos"]
    _como_texto(ws, (1, 2), FILA_INI, FILA_INI + len(filas) - 1)


def _hoja_balance(wb, res, empresa, corte, formulas):
    from openpyxl.styles import PatternFill
    s = P.estilos()
    ws = wb.create_sheet("Balance")
    P.escribir_titulo(ws, "BALANCE AJUSTADO PRELIMINAR", "(balance por tercero con los asientos PROPUESTO aplicados)", empresa, corte)
    filas = res["filas"]
    fin = FILA_INI + len(filas) - 1
    datos = []
    for i, f in enumerate(filas):
        r = FILA_INI + i
        ajustado = f"=J{r}+K{r}-L{r}" if formulas else round(f["saldo_antes"] + f["ajuste_debito"] - f["ajuste_credito"], 2)
        datos.append([f["nivel"] or None, "Sí", f["codigo"], f["nombre_cuenta"] or None, f["nit"] or None, f["tercero"] or None, f["saldo_inicial"], f["debito"],
                      f["credito"], f["saldo_antes"], f["ajuste_debito"], f["ajuste_credito"], ", ".join(f["ids"]) or None, ajustado, f["observacion"] or None])
    datos.append([None, None, None, "TOTAL", None, None] + [f"=SUM({c}{FILA_INI}:{c}{fin})" for c in "GHIJKL"] + [None, f"=SUM(N{FILA_INI}:N{fin})", None])
    pesos = {c: "pesos" for c in ("Saldo inicial", "Movimiento débito", "Movimiento crédito", "Saldo final antes de ajustes", "Ajustes débito",
                                  "Ajustes crédito", "Saldo final ajustado")}
    P.escribir_tabla(ws, COLUMNAS_BALANCE, datos, formatos=pesos)
    for i, f in enumerate(filas):
        r = FILA_INI + i
        for j in range(7, 13):
            ws.cell(r, j).font = s["azul"]
        if f["nueva"]:
            for j in range(1, len(COLUMNAS_BALANCE) + 1):
                ws.cell(r, j).fill = PatternFill("solid", fgColor=FONDO_NUEVA)
    for j in range(1, len(COLUMNAS_BALANCE) + 1):
        ws.cell(fin + 1, j).font = s["negrita"]
    _como_texto(ws, (1, 3, 4, 5, 6, 13, 15), FILA_INI, fin)
    return fin


def _hoja_asientos(wb, res, empresa, corte):
    ws = wb.create_sheet("Asientos_aplicados")
    P.escribir_titulo(ws, "BALANCE AJUSTADO PRELIMINAR", "(asientos recibidos de la matriz y qué pasó con cada uno)", empresa, corte)
    filas = [[_celda(a.get(k)) for k in COLUMNAS_ASIENTO] + [APLICADO, None] for a in res["aplicados"]]
    filas += [[_celda(o["asiento"].get(k)) for k in COLUMNAS_ASIENTO] + [OMITIDO, o["motivo"]] for o in res["omitidos"]]
    if not filas:
        filas.append(["(ninguno)"] + [None] * 9)
    fin = FILA_INI + len(filas) - 1
    filas.append(["Total aplicado", None, None, None, None, f'=SUMIFS(F{FILA_INI}:F{fin},I{FILA_INI}:I{fin},"{APLICADO}")', None, None, None, None])
    P.escribir_tabla(ws, COLUMNAS_ASIENTO + ["Resultado", "Motivo"], filas, formatos={"Valor": "pesos"})
    _como_texto(ws, tuple(range(1, 11)), FILA_INI, fin)
    return fin


def _hoja_control(wb, res, empresa, corte, fin_b, fin_a):
    ws = wb.create_sheet("Control")
    P.escribir_titulo(ws, "BALANCE AJUSTADO PRELIMINAR", "(controles)", empresa, corte)

    def b(col):
        return f"Balance!{col}{FILA_INI}:{col}{fin_b}"

    def a(col):
        return f"Asientos_aplicados!{col}{FILA_INI}:{col}{fin_a}"

    def clases_1_a_7(col):
        return f'=SUMPRODUCT((LEFT({b("C")},1)<="7")*({b(col)}))'

    controles = [
        P.normalizar_control("Suma de saldos finales antes de ajustes (clases 1 a 7) = 0", 0, clases_1_a_7("J"), 1, "El balance de origen debe cuadrar."),
        P.normalizar_control("Ajustes débito = ajustes crédito", f"=SUM({b('K')})", f"=SUM({b('L')})", 1,
                             "Cada asiento aplicado suma lo mismo al débito y al crédito."),
        P.normalizar_control("Suma de saldos finales ajustados (clases 1 a 7) = 0", 0, clases_1_a_7("N"), 1, "El balance ajustado debe seguir cuadrando."),
        P.normalizar_control("Cada fila: saldo antes + ajustes débito - ajustes crédito = saldo ajustado", 0,
                             f"=SUMPRODUCT(ABS({b('J')}+{b('K')}-{b('L')}-{b('N')}))", 1, "Es el control 4 del lector de balances."),
        P.normalizar_control("Ajustes débito = total de asientos aplicados", f'=SUMIFS({a("F")},{a("I")},"{APLICADO}")', f"=SUM({b('K')})", 1,
                             "Todo asiento aplicado llegó al balance."),
        P.normalizar_control("Asientos PROPUESTO aplicados = esperados", res["esperados"], f'=COUNTIFS({a("I")},"{APLICADO}")', 0,
                             "Un asiento PROPUESTO que no se pudo aplicar deja el balance incompleto: vea la hoja Origen."),
    ]
    P.escribir_controles(ws, controles)


def _construir(res, destino, empresa, corte, origen, formulas, recalculo):
    import openpyxl
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    _hoja_origen(wb, res, empresa, corte, origen, recalculo)
    fin_b = _hoja_balance(wb, res, empresa, corte, formulas)
    fin_a = _hoja_asientos(wb, res, empresa, corte)
    _hoja_control(wb, res, empresa, corte, fin_b, fin_a)
    wb.save(destino)


def _tiene_valores(ruta, n):
    import openpyxl
    ws = openpyxl.load_workbook(ruta, data_only=True)["Balance"]
    return all(ws.cell(r, COL_AJUSTADO).value is not None for r in range(FILA_INI, FILA_INI + n))


def escribir_balance_ajustado(res, ruta, empresa, corte, origen=None):
    """Escribe el balance ajustado PRELIMINAR. El archivo se arma aparte y solo reemplaza al final: nunca queda a medias.

    Con LibreOffice las fórmulas quedan vivas y con sus valores calculados. Sin él (o si no deja los valores) el saldo final ajustado
    se escribe como valor para que lo lean el lector y el cuadre de notas, y la hoja Origen lo dice.
    """
    ruta, origen = Path(ruta), origen or {}
    ruta.parent.mkdir(parents=True, exist_ok=True)
    tmp = Path(tempfile.mkdtemp(prefix="balaj_"))
    try:
        borrador = tmp / ruta.name
        _construir(res, borrador, empresa, corte, origen, True, RECALCULO_OK)
        try:
            ok, msg = V.recalcular_xlsx(borrador)
        except Exception as e:
            ok, msg = False, f"No se pudo recalcular ({type(e).__name__})."
        if ok and not _tiene_valores(borrador, len(res["filas"])):
            ok, msg = False, "LibreOffice no dejó los valores calculados."
        if not ok:
            _construir(res, borrador, empresa, corte, origen, False,
                       f"Sin recálculo: {msg} El saldo final ajustado quedó como valor y las demás fórmulas se calcularán al abrir el archivo en Excel.")
        shutil.move(str(borrador), str(ruta))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return ruta


# ------------------------------------------------------------------ línea de comandos
def _pesos(v):
    n = round(v)  # el signo sale del valor ya redondeado: -0,4 se lee $0 y no -$0
    return ("-" if n < 0 else "") + "$" + f"{abs(n):,.0f}".replace(",", ".")


def resumen_texto(res, ruta, empresa):
    por_estado = [o for o in res["omitidos"] if o["motivo"].startswith("estado ")]
    otros = [o for o in res["omitidos"] if not o["motivo"].startswith("estado ")]
    out = [f"Balance ajustado PRELIMINAR de {empresa.get('razon_social') or 'razón social pendiente'} (NIT {P._nit_texto(empresa)}).",
           f"Asientos aplicados: {len(res['aplicados'])} por {_pesos(res['total_aplicado'])}. No aplicados: {len(res['omitidos'])}"
           f" ({len(por_estado)} sin estado PROPUESTO).",
           f"Efecto en el resultado del ejercicio: {_pesos(res['efecto_resultado'])} (negativo: baja la utilidad)."]
    out += [f"  No aplicado {o['id_hallazgo'] or '(sin id)'}: {o['motivo']}" for o in otros]
    out += [f"  {p['nivel']} {p['codigo']}: {p['mensaje']}" for p in sorted(res["problemas"], key=lambda p: p["nivel"] != "ERROR")]
    out.append(f"Archivo: {ruta}")
    return "\n".join(out)


def _ids(valores):
    return [x for v in valores for x in re.split(r"[,\s]+", v) if x]


def main(argv=None):
    ap = argparse.ArgumentParser(description="Aplica los asientos PROPUESTO de la matriz consolidada al balance y arma el balance ajustado PRELIMINAR.")
    ap.add_argument("balance", help="Balance de prueba por tercero (xlsx, xls o csv)")
    ap.add_argument("matriz", help="Matriz_Hallazgos_Consolidada_<EMPRESA>.xlsx (la deja consolidar_matriz.py)")
    ap.add_argument("--salida", help="Ruta del Excel de salida (por defecto, junto a la matriz)")
    ap.add_argument("--excluir", nargs="*", default=[], help="Ids de hallazgo que el contador no acepta (separados por espacio o coma)")
    ap.add_argument("--hoja", help="Hoja del balance, si no es la primera con encabezados de balance")
    ap.add_argument("--json", action="store_true", help="Imprime el resumen en JSON")
    a = ap.parse_args(argv)
    balance, matriz = Path(a.balance), Path(a.matriz)
    for ruta, que in ((balance, "balance"), (matriz, "matriz")):
        if not ruta.is_file():
            print(f"ERROR: no existe el archivo de {que}: {ruta}", file=sys.stderr)
            return 2
    salida = Path(a.salida) if a.salida else None
    if salida and salida.resolve() in (balance.resolve(), matriz.resolve()):
        print("ERROR: la salida no puede ser el balance ni la matriz de origen: los originales no se tocan.", file=sys.stderr)
        return 2
    try:
        asientos = leer_asientos_de_matriz(matriz)
        empresa, corte = leer_encabezado_matriz(matriz)
        res = aplicar(balance, asientos, excluir=_ids(a.excluir), hoja=a.hoja)
    except (ValueError, LB.BalanceError) as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 2
    salida = salida or matriz.parent / nombre_balance_ajustado(empresa)
    escribir_balance_ajustado(res, salida, empresa, corte, origen={"Balance": balance.name, "Matriz": matriz.name})
    if a.json:
        print(json.dumps({"archivo": str(salida), "aplicados": [x["id_hallazgo"] for x in res["aplicados"]],
                          "omitidos": [{"id_hallazgo": o["id_hallazgo"], "motivo": o["motivo"]} for o in res["omitidos"]],
                          "total_aplicado": res["total_aplicado"], "efecto_resultado": res["efecto_resultado"],
                          "filas_nuevas": sum(1 for f in res["filas"] if f["nueva"]), "problemas": res["problemas"]}, ensure_ascii=False, indent=1))
    else:
        print(resumen_texto(res, salida, empresa))
    return 1 if any(p["nivel"] == "ERROR" for p in res["problemas"]) else 0


if __name__ == "__main__":
    for _flujo in (sys.stdout, sys.stderr):  # en Windows la consola usa cp1252 y un «→» o un «−» detendría el script; python -I ignora PYTHONUTF8
        _flujo.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
