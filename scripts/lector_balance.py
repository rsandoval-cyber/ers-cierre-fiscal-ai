#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
lector_balance.py · Lector común de balances de prueba por tercero (Colombia, PUC).

Todo agente del pipeline que necesite leer un balance usa este módulo en vez de escribir
su propio lector. Hace, de forma determinística y repetible, lo que los prompts del curso
piden en su sección "1 · Lectura del archivo":

  - encuentra la fila de encabezados y mapea las columnas por sinónimos;
  - deja solo las filas TRANSACCIONALES (las del nivel más detallado), porque los niveles
    superiores (clase, grupo, cuenta, subcuenta) ya contienen a los inferiores y sumarlos
    duplica las cifras;
  - excluye títulos, encabezados y totales y dice cuántos y por qué;
  - verifica los controles: suma de saldos finales = 0, débitos = créditos, y en cada fila
    saldo inicial + débitos - créditos = saldo final;
  - calcula las bases de materialidad del P1 (activo, ingresos netos, resultado antes de
    impuestos).

Convención de signos interna: débito positivo, crédito negativo. Si el archivo trae los
saldos "por naturaleza" (todo positivo), el lector lo detecta y los convierte.

Uso desde la línea de comandos:
    python scripts/lector_balance.py balance.xlsx
    python scripts/lector_balance.py balance.xlsx --json
    python scripts/lector_balance.py balance.xlsx --bases
    python scripts/lector_balance.py balance.xlsx --usar-ajustado   (columna 'Saldo final ajustado')

Uso desde otro script:
    from lector_balance import leer_balance
    b = leer_balance("balance.xlsx")
    b.saldo("1305")          # saldo final de las cuentas que empiezan por 1305
    b.bases_materialidad()   # dict con activo, ingresos, resultado antes de impuestos, etc.

No inventa nada: si no encuentra el encabezado o las columnas mínimas, lo dice y se detiene.
"""
import contextlib
import csv
import io
import json
import os
import re
import sys
import unicodedata
from collections import Counter, defaultdict

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.stderr.write("Falta openpyxl: pip install openpyxl\n")
    raise

TOL = 1.0  # tolerancia en pesos para los controles de cuadre

# Sinónimos de encabezados (ya normalizados: minúsculas, sin tildes, sin signos).
SINONIMOS = {
    "nivel": ["nivel"],
    "transaccional": ["transaccional"],
    "codigo": [
        "codigo cuenta contable", "codigo cuenta", "codigo de cuenta", "codigo contable",
        "cod cuenta", "codigo", "cuenta contable", "cuenta", "cta",
    ],
    "nombre_cuenta": [
        "nombre cuenta contable", "nombre cuenta", "nombre de la cuenta", "nombre cta",
        "descripcion cuenta", "descripcion de la cuenta", "nombre", "descripcion",
    ],
    "nit": [
        "identificacion", "nit", "nit tercero", "id tercero", "numero documento",
        "documento tercero", "cedula nit", "nit cc", "identificacion tercero",
    ],
    "tercero": ["nombre tercero", "nombre del tercero", "razon social", "tercero"],
    "saldo_inicial": ["saldo inicial", "saldo anterior", "saldo inicial periodo"],
    "debito": ["movimiento debito", "movimiento debitos", "debito", "debitos", "mov debito"],
    "credito": ["movimiento credito", "movimiento creditos", "credito", "creditos", "mov credito"],
    "saldo_final": ["saldo final", "saldo actual", "saldo"],
    "saldo_final_antes": ["saldo final antes de ajustes", "saldo antes de ajustes", "saldo final previo"],
    "ajuste_debito": ["ajustes debito", "ajuste debito"],
    "ajuste_credito": ["ajustes credito", "ajuste credito"],
    "ajustes_ids": ["ajustes aplicados id origen", "ajustes aplicados", "id origen"],
    "saldo_final_ajustado": ["saldo final ajustado", "saldo ajustado"],
}

SI = {"si", "s", "x", "true", "1", "yes", "verdadero"}
CLASES_DEBITO = set("15678")   # naturaleza débito: activo, gastos, costos, cuentas de orden deudoras
CLASES_CREDITO = set("2349")   # naturaleza crédito: pasivo, patrimonio, ingresos, cuentas de orden acreedoras


def norm(s):
    """Minúsculas, sin tildes, sin signos, espacios colapsados."""
    if s is None:
        return ""
    s = str(s)
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = s.lower()
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return s.strip()


def a_numero(v):
    """Convierte a float tolerando textos con separadores, paréntesis y signo al final."""
    if v is None or v == "":
        return 0.0
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("$", "").replace(" ", "")
    if not s:
        return 0.0
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    if s.endswith("-"):
        neg, s = True, s[:-1]
    if s.startswith("-"):
        neg, s = (not neg), s[1:]
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):      # 1.234.567,89
            s = s.replace(".", "").replace(",", ".")
        else:                                  # 1,234,567.89
            s = s.replace(",", "")
    elif "," in s:
        if re.fullmatch(r"\d+,\d{1,2}", s):    # 1234,5
            s = s.replace(",", ".")
        else:                                  # 1,234,567
            s = s.replace(",", "")
    elif s.count(".") > 1:                     # 1.234.567
        s = s.replace(".", "")
    elif re.fullmatch(r"[1-9]\d{0,2}\.\d{3}", s):  # 1.500 en un balance en pesos = mil quinientos
        s = s.replace(".", "")
    try:
        x = float(s)
    except ValueError:
        return None
    return -x if neg else x


def codigo_limpio(v):
    """Devuelve el código de cuenta solo con dígitos, o None si la celda no es un código."""
    if v is None:
        return None
    if isinstance(v, float) and v == int(v):
        v = int(v)
    s = str(v).strip()
    if not s:
        return None
    s2 = re.sub(r"[\s\.\-]", "", s)
    if re.fullmatch(r"\d+", s2):
        return s2
    return None


class BalanceError(Exception):
    pass


class Balance:
    def __init__(self):
        self.ruta = None
        self.hoja = None
        self.fila_encabezado = None
        self.columnas = {}          # campo -> (indice_columna_base_1, texto_encabezado)
        self.convencion = "con_signo"
        self.filas = []             # transaccionales
        self.excluidas = Counter()
        self.niveles_excluidos = Counter()
        self.controles = {}
        self.notas = []
        self.metodo_transaccional = None
        self.campo_saldo = "saldo_final"
        self.saldo_final_calculado = False   # True si se calculó como débito - crédito (no viene en el archivo)
        self.encabezados_hoja = []  # filas de título antes del encabezado (nombre empresa, NIT, período)

    # ------------------------------------------------------------------ consultas
    def _campo(self, campo=None):
        return campo or self.campo_saldo

    def filas_de(self, *prefijos):
        """Filas transaccionales cuyo código empieza por alguno de los prefijos."""
        if not prefijos:
            return list(self.filas)
        return [f for f in self.filas if any(f["codigo"].startswith(p) for p in prefijos)]

    def saldo(self, *prefijos, campo=None):
        c = self._campo(campo)
        return sum(f.get(c, 0.0) or 0.0 for f in self.filas_de(*prefijos))

    def movimiento(self, *prefijos):
        fs = self.filas_de(*prefijos)
        return sum(f["debito"] for f in fs), sum(f["credito"] for f in fs)

    def por_cuenta(self, *prefijos, campo=None):
        """{codigo: saldo} sumando los terceros de cada cuenta."""
        c = self._campo(campo)
        out = defaultdict(float)
        for f in self.filas_de(*prefijos):
            out[f["codigo"]] += f.get(c, 0.0) or 0.0
        return dict(out)

    def por_tercero(self, *prefijos, campo=None):
        """{(codigo, nit, tercero): saldo}."""
        c = self._campo(campo)
        out = defaultdict(float)
        for f in self.filas_de(*prefijos):
            out[(f["codigo"], f["nit"], f["tercero"])] += f.get(c, 0.0) or 0.0
        return dict(out)

    def nombre_cuenta(self, codigo):
        for f in self.filas:
            if f["codigo"] == codigo and f["nombre_cuenta"]:
                return f["nombre_cuenta"]
        return None

    # ------------------------------------------------------------------ materialidad (P1)
    def bases_materialidad(self, campo=None):
        """Bases del P1. Resultado antes de impuestos = ingresos - costos y gastos, sin el gasto de renta (grupo 54)."""
        c = self._campo(campo)
        activo = self.saldo("1", campo=c)
        ingresos_totales = -self.saldo("4", campo=c)
        ingresos_ordinarios = -self.saldo("41", campo=c)          # operacionales, netos de devoluciones (4175)
        gasto_renta = self.saldo("54", campo=c)
        costos_gastos_con_renta = self.saldo("5", "6", "7", campo=c)
        costos_gastos_sin_renta = costos_gastos_con_renta - gasto_renta
        resultado_antes_impuestos = ingresos_totales - costos_gastos_sin_renta
        d = {
            "activo_total": round(activo, 2),
            "ingresos_ordinarios_netos": round(ingresos_ordinarios, 2),
            "ingresos_totales_clase_4": round(ingresos_totales, 2),
            "costos_y_gastos_sin_renta": round(costos_gastos_sin_renta, 2),
            "gasto_renta_grupo_54": round(gasto_renta, 2),
            "resultado_antes_de_impuestos": round(resultado_antes_impuestos, 2),
        }
        d["materialidad_5pct_resultado"] = round(0.05 * resultado_antes_impuestos, 0)
        d["materialidad_0_5pct_ingresos"] = round(0.005 * ingresos_ordinarios, 0)
        d["materialidad_1pct_ingresos"] = round(0.01 * ingresos_ordinarios, 0)
        d["materialidad_0_5pct_activo"] = round(0.005 * activo, 0)
        d["materialidad_1pct_activo"] = round(0.01 * activo, 0)
        return d

    # ------------------------------------------------------------------ lectura legible
    def resumen_texto(self):
        L = []
        L.append(f"Archivo: {self.ruta} · hoja «{self.hoja}» · encabezado en la fila {self.fila_encabezado}.")
        cols = ", ".join(f"{k}={v[1]!r}" for k, v in self.columnas.items())
        L.append(f"Columnas tomadas: {cols}.")
        if self.convencion == "con_signo":
            L.append("Signo: una sola columna con signo (débito positivo, crédito negativo).")
        else:
            L.append("Signo: los saldos vienen por naturaleza (todos positivos); se convirtieron a débito positivo y crédito negativo según la clase del PUC.")
        L.append(f"Filas transaccionales usadas: {len(self.filas)} (criterio: {self.metodo_transaccional}).")
        if self.niveles_excluidos:
            det = ", ".join(f"{n} {k}" for k, n in self.niveles_excluidos.items())
            L.append(f"Excluidas por ser niveles superiores (ya contenidas en las transaccionales): {det}.")
        otros = {k: v for k, v in self.excluidas.items() if k != "nivel_superior"}
        if otros:
            L.append("Excluidas por ser títulos, encabezados, totales o filas vacías: " + ", ".join(f"{v} {k}" for k, v in otros.items()) + ".")
        c = self.controles
        L.append(f"Control 1 · suma de saldos finales transaccionales (clases 1 a 7) = {c['suma_saldo_final']:,.0f} → {'OK' if c['suma_saldo_final_ok'] else 'REVISAR'}.")
        L.append(f"Control 2 · débitos {c['suma_debitos']:,.0f} vs créditos {c['suma_creditos']:,.0f} → {'OK' if c['debitos_igual_creditos_ok'] else 'REVISAR'}.")
        L.append(f"Control 3 · saldo inicial + débitos − créditos = saldo final (antes de ajustes): " +
                 (f"{c['filas_descuadradas']} fila(s) que no concilian → {'OK' if c['c3_estado'] == 'OK' else 'REVISAR'}" if c['c3_estado'] != 'N/A'
                  else f"no se pudo evaluar ({c['c3_motivo_na']}) → N/A"))
        if c["c4_estado"] != "N/A" or self.campo_saldo == "saldo_final_ajustado":
            L.append(f"Control 4 · saldo antes de ajustes + ajustes débito − ajustes crédito = saldo ajustado: " +
                     (f"{c['filas_ajuste_descuadradas']} fila(s) que no concilian → {'OK' if c['c4_estado'] == 'OK' else 'REVISAR'}" if c['c4_estado'] != 'N/A'
                      else f"no se pudo evaluar ({c['c4_motivo_na']}) → N/A"))
        for n in self.notas:
            L.append("Nota: " + n)
        return "\n".join(L)

    def a_dict(self, incluir_filas=False):
        d = {
            "ruta": self.ruta, "hoja": self.hoja, "fila_encabezado": self.fila_encabezado,
            "columnas": {k: v[1] for k, v in self.columnas.items()},
            "convencion": self.convencion, "metodo_transaccional": self.metodo_transaccional,
            "n_filas_transaccionales": len(self.filas),
            "excluidas": dict(self.excluidas), "niveles_excluidos": dict(self.niveles_excluidos),
            "controles": self.controles, "notas": self.notas,
            "bases_materialidad": self.bases_materialidad(),
        }
        if incluir_filas:
            d["filas"] = self.filas
        return d


# ---------------------------------------------------------------------- lectura de archivo
def _texto_del_archivo(ruta):
    """Lee un CSV o TXT. Si no es UTF-8, que es lo normal en los ERP de Windows (ANSI, cp1252), lo decodifica como cp1252."""
    with open(ruta, "rb") as fh:
        datos = fh.read()
    try:
        return datos.decode("utf-8-sig")
    except UnicodeDecodeError:
        return datos.decode("cp1252", errors="replace")


def _filas_o_error(ruta, hoja=None):
    """Como `_filas_crudas`, pero todo lo que impida abrir o entender el archivo sale como BalanceError: cada script lo informa en una línea y no con un traceback."""
    nombre = os.path.basename(ruta)
    try:
        yield from _filas_crudas(ruta, hoja)
    except BalanceError:
        raise
    except FileNotFoundError:
        raise BalanceError(f"No existe el archivo «{nombre}». Revisa la ruta y el nombre.") from None
    except IsADirectoryError:
        raise BalanceError(f"«{nombre}» es una carpeta, no un archivo de balance.") from None
    except Exception as e:
        raise BalanceError(f"No pude abrir «{nombre}» ({type(e).__name__}). Puede estar dañado, protegido con contraseña, abierto en otro programa o no ser un balance: "
                           "ábrelo en Excel, guárdalo de nuevo como .xlsx e inténtalo otra vez.") from e


def _filas_crudas(ruta, hoja=None):
    low = ruta.lower()
    if low.endswith((".xlsx", ".xlsm")):
        wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
        try:  # un libro en modo lectura no se libera solo: en Windows su archivo quedaría abierto y no se podría borrar ni mover
            nombres = wb.sheetnames
            candidatas = [hoja] if hoja else nombres
            for nombre in candidatas:
                if nombre not in nombres:
                    raise BalanceError(f"No existe la hoja «{nombre}». Hojas: {nombres}")
                rows = [list(r) for r in wb[nombre].iter_rows(values_only=True)]
                yield nombre, rows
        finally:
            wb.close()
    elif low.endswith((".csv", ".txt")):
        texto = _texto_del_archivo(ruta)
        try:
            dialect = csv.Sniffer().sniff(texto[:4096], delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel
        yield "csv", [list(r) for r in csv.reader(io.StringIO(texto, newline=""), dialect)]
    else:
        raise BalanceError("Formato no soportado: usa .xlsx, .xlsm o .csv (un .xls viejo se convierte antes a .xlsx).")


def _mapear_encabezados(fila):
    """Devuelve {campo: (indice_base_1, texto)} para una fila candidata a encabezado."""
    normas = [norm(c) for c in fila]
    mapa = {}
    usados = set()
    for campo, sins in SINONIMOS.items():
        for sin in sins:                       # prioridad por orden de sinónimo: exacto primero
            for i, n in enumerate(normas):
                if i in usados or not n:
                    continue
                if n == sin:
                    mapa[campo] = (i + 1, str(fila[i]).strip())
                    usados.add(i)
                    break
            if campo in mapa:
                break
    return mapa


def _es_encabezado(mapa):
    tiene_codigo = "codigo" in mapa
    tiene_saldo = "saldo_final" in mapa or "saldo_final_ajustado" in mapa or ("debito" in mapa and "credito" in mapa)
    return tiene_codigo and tiene_saldo


def leer_balance(ruta, hoja=None, usar_ajustado=False):
    ruta = os.fspath(ruta)  # acepta str o Path; el resultado lleva siempre texto (se serializa a JSON)
    b = Balance()
    b.ruta = ruta
    ultimo_error = None
    rows = None
    with contextlib.closing(_filas_o_error(ruta, hoja)) as hojas:  # al salir, por «break» o por error, el archivo queda cerrado
        for nombre_hoja, filas_hoja in hojas:
            enc_idx, mapa = None, None
            for i, fila in enumerate(filas_hoja[:40]):
                m = _mapear_encabezados(fila)
                if _es_encabezado(m):
                    enc_idx, mapa = i, m
                    break
            if enc_idx is None:
                ultimo_error = f"No encontré encabezados de balance en la hoja «{nombre_hoja}»."
                continue
            rows = filas_hoja
            b.hoja = nombre_hoja
            b.fila_encabezado = enc_idx + 1
            b.columnas = mapa
            b.encabezados_hoja = [" ".join(str(c) for c in r if c not in (None, "")) for r in filas_hoja[:enc_idx]
                                  if any(c not in (None, "") for c in r)]
            break
    if rows is None:
        raise BalanceError((ultimo_error or "No encontré encabezados.") +
                           " Revisa que el archivo sea un balance de prueba con columnas de código y saldo final.")

    # «Saldo final antes de ajustes» hace de «Saldo final» cuando el archivo no trae otro
    if "saldo_final" not in b.columnas and "saldo_final_antes" in b.columnas:
        b.columnas["saldo_final"] = b.columnas["saldo_final_antes"]
    tiene_previo = "saldo_final" in b.columnas
    tiene_ajustado = "saldo_final_ajustado" in b.columnas

    if usar_ajustado and tiene_ajustado:
        b.campo_saldo = "saldo_final_ajustado"
    elif not tiene_previo and tiene_ajustado:
        b.campo_saldo = "saldo_final_ajustado"
        b.notas.append("El archivo solo trae «Saldo final ajustado»: se usa como saldo final.")
    elif usar_ajustado and not tiene_ajustado:
        b.notas.append("Se pidió el saldo ajustado pero el archivo no lo trae: se usa el saldo final sin ajustes.")
    if tiene_previo and tiene_ajustado and b.campo_saldo == "saldo_final":
        b.notas.append("El archivo trae saldo ajustado: este cálculo usa el saldo ANTES de ajustes (use --usar-ajustado para las notas).")

    def celda(fila, campo):
        if campo not in b.columnas:
            return None
        i = b.columnas[campo][0] - 1          # el mapa guarda columnas base 1
        return fila[i] if i < len(fila) else None

    # --- recorrer filas de datos
    todas = []
    for k, fila in enumerate(rows[b.fila_encabezado:], start=b.fila_encabezado + 1):
        cod = codigo_limpio(celda(fila, "codigo"))
        if cod is None:
            if any(c not in (None, "") for c in fila):
                b.excluidas["título, encabezado o total (código no numérico)"] += 1
            else:
                b.excluidas["fila vacía"] += 1
            continue
        txt = lambda campo: (str(celda(fila, campo)).strip() if celda(fila, campo) not in (None, "") else "")
        reg = {"fila_excel": k, "codigo": cod, "nombre_cuenta": txt("nombre_cuenta"), "nit": txt("nit"),
               "tercero": txt("tercero"), "nivel": txt("nivel"), "ajustes_ids": txt("ajustes_ids"),
               "_trans": celda(fila, "transaccional")}
        for campo in ("saldo_inicial", "debito", "credito", "saldo_final", "saldo_final_ajustado",
                      "ajuste_debito", "ajuste_credito"):
            if campo in b.columnas:
                n = a_numero(celda(fila, campo))
                reg[campo] = 0.0 if n is None else n
        todas.append(reg)

    if not todas:
        raise BalanceError("El archivo no trae filas con código de cuenta numérico.")

    # saldo final calculado si el archivo solo trae débitos y créditos finales
    if not tiene_previo and not tiene_ajustado:
        for r in todas:
            r["saldo_final"] = r.get("debito", 0.0) - r.get("credito", 0.0)
        b.saldo_final_calculado = True
        b.notas.append("El archivo no trae saldo final: se calculó como débito − crédito.")

    # --- cuáles son transaccionales
    if "transaccional" in b.columnas:
        b.metodo_transaccional = "columna «Transaccional» = Sí"
        trans = [r for r in todas if norm(r["_trans"]) in SI]
    elif "nivel" in b.columnas and any(r["nivel"] for r in todas):
        nivel_hoja = max(todas, key=lambda r: len(r["codigo"]))["nivel"]
        b.metodo_transaccional = f"columna «Nivel» = {nivel_hoja} (el nivel de los códigos más largos)"
        trans = [r for r in todas if norm(r["nivel"]) == norm(nivel_hoja)]
    else:
        existentes = {r["codigo"] for r in todas}
        padres = {c[:j] for c in existentes for j in range(1, len(c)) if c[:j] in existentes}
        b.metodo_transaccional = "sin columna de nivel: se descarta todo código que sea el comienzo de otro código del archivo"
        trans = [r for r in todas if r["codigo"] not in padres]
    ids_trans = {id(r) for r in trans}
    for r in todas:
        if id(r) not in ids_trans:
            b.excluidas["nivel_superior"] += 1
            b.niveles_excluidos[r["nivel"] or f"código de {len(r['codigo'])} dígitos"] += 1

    # --- convención de signos (se decide con las clases 1 a 7)
    campo = b.campo_saldo
    cl17 = [r for r in trans if r["codigo"][0] in "1234567"]
    s_signado = sum(r.get(campo, 0.0) for r in cl17)
    s_naturaleza = sum(r.get(campo, 0.0) * (1 if r["codigo"][0] in "1567" else -1) for r in cl17)
    if abs(s_signado) <= TOL * 5 or abs(s_signado) <= abs(s_naturaleza):
        b.convencion = "con_signo"
    else:
        b.convencion = "por_naturaleza"
        for r in trans:
            sgn = 1 if r["codigo"][0] in "15678" else -1
            for cc in ("saldo_inicial", "saldo_final", "saldo_final_ajustado"):
                if cc in r:
                    r[cc] = r[cc] * sgn
        b.notas.append("Los saldos venían por naturaleza; se convirtieron a débito (+) / crédito (−) según la clase del PUC. "
                       "Las cuentas de naturaleza contraria (deterioro, depreciación acumulada) pueden requerir revisión manual.")
    for r in trans:
        r.pop("_trans", None)
    b.filas = trans

    # --- controles
    c17 = [r for r in b.filas if r["codigo"][0] in "1234567"]
    suma_sf = sum(r.get(campo, 0.0) for r in c17)
    suma_d = sum(r.get("debito", 0.0) for r in c17)
    suma_c = sum(r.get("credito", 0.0) for r in c17)

    # Control 3: saldo inicial + débitos − créditos = saldo final (antes de ajustes). Solo se evalúa si el archivo
    # trae esas columnas de verdad; si no, queda N/A (nunca un OK en vacío).
    desc3, c3, motivo3 = [], "N/A", ""
    if b.saldo_final_calculado:
        motivo3 = "el saldo final se calculó a partir de los movimientos, no viene en el archivo"
    elif not tiene_previo:
        motivo3 = "el archivo no trae el saldo final antes de ajustes"
    elif not all(k in b.columnas for k in ("saldo_inicial", "debito", "credito")):
        motivo3 = "faltan saldo inicial o movimientos en el archivo"
    elif b.convencion == "por_naturaleza":
        motivo3 = "los saldos venían por naturaleza; la fila no se puede recomponer con los movimientos"
    else:
        c3 = "OK"
        for r in b.filas:
            esp = r.get("saldo_inicial", 0.0) + r.get("debito", 0.0) - r.get("credito", 0.0)
            if abs(esp - r.get("saldo_final", 0.0)) > TOL:
                desc3.append({"fila_excel": r["fila_excel"], "codigo": r["codigo"], "esperado": esp,
                              "saldo_final": r.get("saldo_final", 0.0)})
        if desc3:
            c3 = "REVISAR"

    # Control 4: saldo final antes de ajustes + ajustes débito − ajustes crédito = saldo final ajustado.
    desc4, c4, motivo4 = [], "N/A", ""
    if not (tiene_previo and tiene_ajustado and "ajuste_debito" in b.columnas and "ajuste_credito" in b.columnas):
        motivo4 = "el archivo no trae las columnas de ajustes (saldo antes, ajustes débito y crédito, saldo ajustado)"
    else:
        c4 = "OK"
        for r in b.filas:
            esp = r.get("saldo_final", 0.0) + r.get("ajuste_debito", 0.0) - r.get("ajuste_credito", 0.0)
            if abs(esp - r.get("saldo_final_ajustado", 0.0)) > TOL:
                desc4.append({"fila_excel": r["fila_excel"], "codigo": r["codigo"], "esperado": esp,
                              "saldo_final_ajustado": r.get("saldo_final_ajustado", 0.0)})
        if desc4:
            c4 = "REVISAR"

    b.controles = {
        "suma_saldo_final": round(suma_sf, 2),
        "suma_saldo_final_ok": abs(suma_sf) <= TOL,
        "suma_debitos": round(suma_d, 2),
        "suma_creditos": round(suma_c, 2),
        "debitos_igual_creditos_ok": abs(suma_d - suma_c) <= TOL,
        "c3_estado": c3, "c3_motivo_na": motivo3, "filas_descuadradas": len(desc3),
        "detalle_filas_descuadradas": desc3[:25],
        "c4_estado": c4, "c4_motivo_na": motivo4, "filas_ajuste_descuadradas": len(desc4),
        "detalle_filas_ajuste_descuadradas": desc4[:25],
        "clases_8_9_presentes": any(r["codigo"][0] in "89" for r in b.filas),
        "saldo_final_campo_usado": campo,
    }
    return b


# ---------------------------------------------------------------------- CLI
def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description="Lee un balance de prueba por tercero y verifica sus controles.")
    ap.add_argument("archivo")
    ap.add_argument("--hoja", default=None)
    ap.add_argument("--json", action="store_true", help="salida en JSON")
    ap.add_argument("--bases", action="store_true", help="muestra las bases de materialidad del P1")
    ap.add_argument("--usar-ajustado", action="store_true", help="usa la columna 'Saldo final ajustado'")
    ap.add_argument("--filas", action="store_true", help="incluye las filas transaccionales en el JSON")
    a = ap.parse_args(argv)
    try:
        b = leer_balance(a.archivo, a.hoja, a.usar_ajustado)
    except BalanceError as e:
        print(f"ERROR de lectura: {e}")
        return 2
    if a.json:
        print(json.dumps(b.a_dict(incluir_filas=a.filas), ensure_ascii=False, indent=2, default=str))
    else:
        print(b.resumen_texto())
        if a.bases:
            print("\nBases de materialidad (P1):")
            for k, v in b.bases_materialidad().items():
                print(f"  {k}: {v:,.0f}")
    c = b.controles
    ok = (c["suma_saldo_final_ok"] and c["debitos_igual_creditos_ok"]
          and c["c3_estado"] != "REVISAR" and c["c4_estado"] != "REVISAR")
    return 0 if ok else 1


if __name__ == "__main__":
    for _flujo in (sys.stdout, sys.stderr):  # en Windows la consola usa cp1252 y un «→» o un «−» detendría el script; python -I ignora PYTHONUTF8
        _flujo.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
