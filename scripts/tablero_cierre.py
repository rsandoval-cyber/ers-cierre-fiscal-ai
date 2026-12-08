#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tablero_cierre.py · Módulo 8: tablero de cierre (tareas por cuenta, cronograma y dashboard). Sin IA: reglas y fechas hábiles.

Qué hace, siempre igual con los mismos datos:
  1. Lee el balance de prueba (lector_balance.py) y arma una tarea por cuenta de las clases 1 a 3 y una por grupo de las clases 4 a 7.
  2. Asigna a cada tarea su regla (tarea, agentes, cargo sugerido y plazo de 1 a 20) con reglas_tablero.json: primero las reglas por nombre
     de la cuenta y, si ninguna aplica, el prefijo de código más largo. El archivo se puede editar; se valida al cargarlo.
  3. Calcula la ventana del cierre en días hábiles de Colombia (sin sábados, domingos ni festivos de la Ley 51 de 1983) y reparte las tareas:
     día de inicio = techo(plazo x N / 40) y día límite = techo(plazo x N / 20), con N los días hábiles de la ventana.
  4. Clasifica por prioridad frente a la materialidad (Alta si llega a ella, Media si llega al 5%, Baja por debajo) y mide la situación
     frente a «hoy» (Vencida, Vence pronto en los próximos 3 días hábiles, Al día, Hecha).
  5. Escribe el Excel (Tareas, Cronograma y Resumen, con fórmulas vivas) y un dashboard HTML de un solo archivo, sin conexión a internet.

El equipo diligencia el Excel (responsable, fechas, estado, hecho el, nota). Al volver a correr el módulo, ese Excel se toma como avance:
se conservan responsables, estados, notas y las fechas que alguien cambió a mano; las demás fechas se recalculan con la ventana vigente.
Los calendarios de festivos salen de la ley y deben confirmarse cada año: se marcan [POR VERIFICAR] en el resumen del Excel.

Uso:
    python scripts/tablero_cierre.py <carpeta de la empresa> --corte 2026-12-31 --materialidad 25000000
    python scripts/tablero_cierre.py <carpeta> --balance Balance.xlsx --anio 2026 --hoy 2027-01-15 --json
    python scripts/tablero_cierre.py <carpeta> --sin-avance          (empieza de cero, sin tomar el Excel anterior)
    python scripts/tablero_cierre.py <carpeta> --semanas 6           (cierre a seis semanas del inicio, de 1 a 12; por defecto 4; no se combina con --cierre)

Códigos de salida: 0 todo bien; 2 error de uso o de lectura (el mensaje dice qué hacer). Si algo no cumple las reglas del método no queda
ningún archivo nuevo ni se pisa el anterior.
"""
import argparse
import datetime as dt
import json
import re
import sys
import unicodedata
import warnings
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # con python -I la carpeta del script no entra sola al path

import estado_empresa as E
import lector_balance as LB
import plantillas as P
import verificar_entregable as V

RAIZ = Path(__file__).resolve().parent.parent
MODULO = "M8"
REGLAS_POR_DEFECTO = RAIZ / "reglas_tablero.json"
PLANTILLA_HTML = RAIZ / "plantillas" / "dashboard_cierre.html"

ESTADOS = ("Pendiente", "En curso", "Hecho")
SITUACIONES = ("Vencida", "Vence pronto", "Al día", "Hecha")
PRIORIDADES = ("Alta", "Media", "Baja")
SIN_PRIORIDAD = "Sin definir"
SIN_AGENTE = "Sin agente"
SIN_RESPONSABLE = "(sin responsable)"
SUGERIDO = " (sugerido)"
UMBRAL_SOBRECARGA = 5
DIAS_VENTANA_CORTA = 10
SEMANAS_POR_DEFECTO = 4  # el cierre dura cuatro semanas si nadie indica otra cosa (igual que el cronograma de P1)
MAX_SEMANAS = 12  # el mismo tope que el parámetro semanas_cierre de parametros_cierre.py
FESTIVO_EXTRA = "Festivo adicional (indicado por el usuario)"
COLUMNAS = ["Grupo", "Nombre del grupo", "Cuenta", "Nombre de la cuenta", "Saldo", "Prioridad", "Tarea", "Agente", "Cargo sugerido",
            "Responsable", "Fecha inicio", "Fecha límite", "Días hábiles", "Estado", "Situación", "Hecho el", "Nota"]
ENTRADAS = ("Responsable", "Fecha inicio", "Fecha límite", "Estado", "Hecho el", "Nota")   # las celdas que diligencia el equipo
DIAS_SEMANA = ["lun", "mar", "mié", "jue", "vie", "sáb", "dom"]
MESES = {"enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6, "julio": 7, "agosto": 8, "septiembre": 9,
         "setiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12}


def hoy_del_sistema():
    return dt.date.today()


def _plural(n, uno, varios):
    return f"{n} {uno if n == 1 else varios}"


def _norm(s):
    s = unicodedata.normalize("NFKD", str(s if s is not None else "")).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", s.casefold()).strip()


def _num(x):
    """Enteros sin decimales; el resto con dos."""
    if isinstance(x, bool) or not isinstance(x, (int, float)):
        return x
    return int(x) if x == int(x) else round(x, 2)


def _fecha_texto(texto):
    t = str(texto).strip()
    for formato in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return dt.datetime.strptime(t, formato).date()
        except ValueError:
            continue
    return None


def _a_fecha(v, nombre="fecha"):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str) and _fecha_texto(v):
        return _fecha_texto(v)
    raise ValueError(f"La {nombre} no es una fecha válida: {v!r}")


def _fecha(d):
    return d.strftime("%d/%m/%Y")


def limpio(valor):
    """Deja un texto digitable en el Excel sin lo que el verificador rechaza: caracteres de control, la raya larga y marcadores o llaves
    que parecen de plantilla sin serlo. Los marcadores oficiales ([POR VERIFICAR], [NO DISPONIBLE], ...) se respetan."""
    if not isinstance(valor, str):
        return valor
    t = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", valor).replace(V.RAYA, "-")
    t = V.RE_MARCADOR.sub(lambda m: m.group(0) if m.group(0).strip("[]") in V.MARCADORES_OFICIALES else "(" + m.group(0)[1:-1] + ")", t)
    return V.RE_LLAVES.sub(lambda m: "(" + m.group(0)[1:-1] + ")", t)


# ====================================================================== calendario de Colombia
def pascua(anio):
    """Domingo de Pascua (calendario gregoriano, método de Meeus, Jones y Butcher)."""
    a = anio % 19
    b, c = divmod(anio, 100)
    d, e = divmod(b, 4)
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = divmod(c, 4)
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mes, dia = divmod(h + l - 7 * m + 114, 31)
    return dt.date(anio, mes, dia + 1)


def _lunes_siguiente(d):
    """Ley Emiliani: el festivo que no cae en lunes pasa al lunes siguiente; si ya es lunes, se queda."""
    return d + dt.timedelta(days=(7 - d.weekday()) % 7)


def festivos(anio):
    """{fecha: nombre} de los festivos de Colombia del año (Ley 51 de 1983). Dos festivos el mismo día quedan juntos en un solo nombre."""
    if anio < 1984:
        raise ValueError(f"Los festivos se calculan desde 1984 (Ley 51 de 1983); el año {anio} no es válido para el tablero")
    p = pascua(anio)
    dias = {}

    def poner(d, nombre):
        dias[d] = f"{dias[d]} y {nombre}" if d in dias else nombre

    for mes, dia, nombre in ((1, 1, "Año Nuevo"), (5, 1, "Día del Trabajo"), (7, 20, "Día de la Independencia"), (8, 7, "Batalla de Boyacá"),
                             (12, 8, "Inmaculada Concepción"), (12, 25, "Navidad")):
        poner(dt.date(anio, mes, dia), nombre)
    poner(p - dt.timedelta(days=3), "Jueves Santo")
    poner(p - dt.timedelta(days=2), "Viernes Santo")
    for mes, dia, nombre in ((1, 6, "Día de los Reyes Magos"), (3, 19, "Día de San José"), (6, 29, "San Pedro y San Pablo"),
                             (8, 15, "Asunción de la Virgen"), (10, 12, "Día de la Raza"), (11, 1, "Todos los Santos"),
                             (11, 11, "Independencia de Cartagena")):
        poner(_lunes_siguiente(dt.date(anio, mes, dia)), nombre)
    for dias_despues, nombre in ((43, "Ascensión del Señor"), (64, "Corpus Christi"), (71, "Sagrado Corazón de Jesús")):
        poner(p + dt.timedelta(days=dias_despues), nombre)
    return dict(sorted(dias.items()))


def calendario(anios, extra=(), quitar=()):
    """Festivos de varios años, más los que el usuario agrega y sin los que quita."""
    cal = {}
    for a in sorted(set(anios)):
        cal.update(festivos(a))
    for d in extra:
        cal.setdefault(_a_fecha(d), FESTIVO_EXTRA)
    for d in quitar:
        cal.pop(_a_fecha(d), None)
    return cal


def es_habil(d, fest):
    return d.weekday() < 5 and d not in fest


def dias_habiles(inicio, fin, fest):
    """Días hábiles entre dos fechas, ambas incluidas."""
    out, d = [], inicio
    while d <= fin:
        if es_habil(d, fest):
            out.append(d)
        d += dt.timedelta(days=1)
    return out


def siguiente_habil(d, fest):
    """Primer día hábil después de la fecha (estrictamente posterior)."""
    d += dt.timedelta(days=1)
    while not es_habil(d, fest):
        d += dt.timedelta(days=1)
    return d


def habil_anterior(d, fest):
    """La misma fecha si es hábil; si no, el día hábil anterior."""
    while not es_habil(d, fest):
        d -= dt.timedelta(days=1)
    return d


def sumar_habiles(d, n, fest):
    """La fecha n días hábiles después (n = 0 devuelve la misma fecha, como WORKDAY de Excel)."""
    for _ in range(n):
        d = siguiente_habil(d, fest)
    return d


def _semanas_validas(semanas):
    if isinstance(semanas, bool) or not isinstance(semanas, int) or not 1 <= semanas <= MAX_SEMANAS:
        raise ValueError(f"Las semanas del cierre deben ser un número entero de 1 a {MAX_SEMANAS} (recibí {semanas!r})")


def cierre_por_semanas(inicio, semanas, fest):
    """Cierre a las N semanas del inicio: el viernes de la semana N si el inicio es lunes (7N - 3 días calendario después),
    o el día hábil anterior si esa fecha no es hábil."""
    _semanas_validas(semanas)
    return habil_anterior(inicio + dt.timedelta(days=7 * semanas - 3), fest)


def cierre_por_defecto(inicio, fest):
    """Cierre por defecto: cuatro semanas desde el inicio (25 días calendario), o el día hábil anterior si no es hábil."""
    return cierre_por_semanas(inicio, SEMANAS_POR_DEFECTO, fest)


def ventana_por_defecto(corte, fest):
    """(inicio, cierre): empieza el primer día hábil después del corte y termina 25 días calendario después, en día hábil."""
    inicio = siguiente_habil(corte, fest)
    return inicio, cierre_por_defecto(inicio, fest)


# ====================================================================== programación de las fechas
def _plazo_valido(plazo):
    if isinstance(plazo, bool) or not isinstance(plazo, int) or not 1 <= plazo <= 20:
        raise ValueError(f"El plazo debe ser un número entero de 1 a 20 (recibí {plazo!r})")


def dia_inicio(plazo, n):
    """Día hábil de la ventana en que empieza una tarea: techo(plazo x N / 40), entre 1 y N."""
    _plazo_valido(plazo)
    return min(n, max(1, -(-plazo * n // 40)))


def dia_limite(plazo, n):
    """Día hábil de la ventana en que vence una tarea: techo(plazo x N / 20), entre 1 y N."""
    _plazo_valido(plazo)
    return min(n, max(1, -(-plazo * n // 20)))


def programar(plazo, dias):
    """(fecha de inicio, fecha límite, días hábiles de la tarea) para un plazo dentro de la lista de días hábiles de la ventana."""
    n = len(dias)
    if n == 0:
        raise ValueError("La ventana del cierre no tiene días hábiles")
    i, l = dia_inicio(plazo, n), dia_limite(plazo, n)
    return dias[i - 1], dias[l - 1], l - i + 1


# ====================================================================== reglas
def _validar_regla(r, donde, claves):
    if not isinstance(r, dict):
        raise ValueError(f"{donde}: cada regla debe ser un objeto con prefijo, tarea, agentes, cargo y plazo")
    pref = r.get("prefijo")
    if not isinstance(pref, str) or not re.fullmatch(r"\d{1,8}", pref):
        raise ValueError(f"{donde}: el prefijo debe ser un código numérico (por ejemplo 1305), recibí {pref!r}")
    for campo in claves:
        if not isinstance(r.get(campo), str) or not r[campo].strip():
            raise ValueError(f"{donde} (prefijo {pref}): falta {campo} o está vacío")
    for campo in ("tarea", "cargo"):
        if not isinstance(r.get(campo), str) or not r[campo].strip():
            raise ValueError(f"{donde} (prefijo {pref}): falta {campo} o está vacío")
    agentes = r.get("agentes")
    if not isinstance(agentes, list) or not all(isinstance(a, str) for a in agentes):
        raise ValueError(f"{donde} (prefijo {pref}): agentes debe ser una lista de módulos, por ejemplo [\"P2\", \"P5\"] o [] si no hay")
    conocidos = {m["id"] for m in P.cargar_registro()["modulos"]}
    for a in agentes:
        if a not in conocidos:
            raise ValueError(f"{donde} (prefijo {pref}): el agente {a!r} no existe; los módulos válidos son {', '.join(sorted(conocidos))}")
    plazo = r.get("plazo")
    if isinstance(plazo, bool) or not isinstance(plazo, int) or not 1 <= plazo <= 20:
        raise ValueError(f"{donde} (prefijo {pref}): el plazo debe ser un número entero de 1 a 20, recibí {plazo!r}")


def _validar_reglas(d):
    if not isinstance(d, dict):
        raise ValueError("El archivo de reglas debe ser un objeto JSON con reglas_nombre, reglas_codigo y grupos")
    for seccion in ("reglas_nombre", "reglas_codigo", "grupos"):
        if seccion not in d:
            raise ValueError(f"Al archivo de reglas le falta la sección «{seccion}»")
    if not isinstance(d["reglas_nombre"], list) or not isinstance(d["reglas_codigo"], list):
        raise ValueError("reglas_nombre y reglas_codigo deben ser listas de reglas")
    if not isinstance(d["grupos"], dict):
        raise ValueError("grupos debe ser un objeto {\"11\": \"Disponible\", ...}")
    for k, v in d["grupos"].items():
        if not re.fullmatch(r"\d{2}", str(k)) or not isinstance(v, str) or not v.strip():
            raise ValueError(f"En grupos, el grupo {k!r} debe ser un código de dos dígitos con su nombre")
    vistos = set()
    for i, r in enumerate(d["reglas_codigo"], 1):
        _validar_regla(r, f"Regla de código número {i}", ())
        if r["prefijo"] in vistos:
            raise ValueError(f"Regla de código número {i}: el prefijo {r['prefijo']} está repetido")
        vistos.add(r["prefijo"])
    vistos = set()
    for i, r in enumerate(d["reglas_nombre"], 1):
        _validar_regla(r, f"Regla por nombre número {i}", ("contiene",))
        clave = (r["prefijo"], _norm(r["contiene"]))
        if clave in vistos:
            raise ValueError(f"Regla por nombre número {i}: la combinación {r['prefijo']} + «{r['contiene']}» está repetida")
        vistos.add(clave)


def cargar_reglas(ruta=None):
    """Lee y valida reglas_tablero.json (o el archivo indicado). Un error de edición se explica antes de armar nada."""
    ruta = Path(ruta) if ruta else REGLAS_POR_DEFECTO
    try:
        datos = json.loads(ruta.read_text(encoding="utf-8"))
    except (OSError, ValueError) as e:
        raise ValueError(f"No pude leer el archivo de reglas del tablero ({ruta.name}): {type(e).__name__}. "
                         "Revise que exista y que sea un JSON válido.") from e
    _validar_reglas(datos)
    return datos


def resolver_regla(codigo, nombre, reglas):
    """La regla de una cuenta: primero las reglas por nombre (el código debe empezar por su prefijo y el nombre contener el texto, sin
    importar tildes ni mayúsculas), y si ninguna aplica, la regla de código con el prefijo más largo. Devuelve None si no hay ninguna."""
    codigo, n = str(codigo), _norm(nombre)
    mejor = None
    for r in reglas["reglas_nombre"]:
        if codigo.startswith(r["prefijo"]) and _norm(r["contiene"]) in n and (mejor is None or len(r["prefijo"]) > len(mejor["prefijo"])):
            mejor = r
    if mejor is not None:
        return {"tarea": mejor["tarea"], "agentes": list(mejor["agentes"]), "cargo": mejor["cargo"], "plazo": mejor["plazo"],
                "regla": f"nombre {mejor['prefijo']} {mejor['contiene']}"}
    for r in reglas["reglas_codigo"]:
        if codigo.startswith(r["prefijo"]) and (mejor is None or len(r["prefijo"]) > len(mejor["prefijo"])):
            mejor = r
    if mejor is None:
        return None
    return {"tarea": mejor["tarea"], "agentes": list(mejor["agentes"]), "cargo": mejor["cargo"], "plazo": mejor["plazo"],
            "regla": f"codigo {mejor['prefijo']}"}


def prioridad(saldo, materialidad):
    if not materialidad:
        return SIN_PRIORIDAD
    return P.prioridad_por_materialidad(saldo, materialidad)


def situacion(estado, limite, hoy, d3):
    """Hecha si el estado es Hecho; si no, Vencida (límite anterior a hoy), Vence pronto (hasta el tercer día hábil después de hoy) o Al día."""
    if estado == "Hecho":
        return "Hecha"
    if limite < hoy:
        return "Vencida"
    if limite <= d3:
        return "Vence pronto"
    return "Al día"


def responsable_efectivo(f):
    return f["responsable"] if f["responsable"] else f["cargo"] + SUGERIDO


# ====================================================================== lectura de un tablero anterior (avance)
def _celda_fecha(v):
    """(fecha, invalido): una fecha, o el texto que no se pudo leer como fecha."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, None
    if isinstance(v, (dt.datetime, dt.date)):
        return _a_fecha(v), None
    if isinstance(v, str) and _fecha_texto(v):
        return _fecha_texto(v), None
    return None, str(v)


def _texto_celda(v):
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return str(v).strip()


def leer_avance(ruta):
    """Lee un tablero generado antes: ventana, festivos y lo que el equipo diligenció en cada fila (responsable, fechas, estado, hecho el, nota)."""
    import openpyxl
    ruta = Path(ruta)
    if not ruta.is_file():
        raise ValueError(f"No encontré el archivo de avance: {ruta}")
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(ruta)
    except Exception as e:
        raise ValueError(f"No pude abrir el archivo de avance {ruta.name} ({type(e).__name__}). Debe ser un Tablero de cierre generado por este programa.") from e
    no_es = f"{ruta.name} no es un Tablero de cierre generado por este programa"
    if "Tareas" not in wb.sheetnames or "Resumen" not in wb.sheetnames:
        raise ValueError(f"{no_es} (faltan las hojas Tareas y Resumen). Use --sin-avance para empezar de cero.")
    ws = wb["Tareas"]
    cols = {ws.cell(P.FILA_ENCABEZADO, j).value: j for j in range(1, ws.max_column + 1)}
    faltan = [c for c in ("Cuenta", *ENTRADAS) if c not in cols]
    if faltan:
        raise ValueError(f"{no_es} (en Tareas faltan las columnas {', '.join(faltan)}). Use --sin-avance para empezar de cero.")
    rs = wb["Resumen"]
    fechas = {}
    for i in range(1, rs.max_row + 1):
        etiqueta = rs.cell(i, 1).value
        if etiqueta in ("Inicio del cierre", "Fecha de cierre"):
            fechas[etiqueta] = _celda_fecha(rs.cell(i, 2).value)[0]
    if not fechas.get("Inicio del cierre") or not fechas.get("Fecha de cierre"):
        raise ValueError(f"{no_es} (no encontré el inicio y la fecha de cierre en la hoja Resumen). Use --sin-avance para empezar de cero.")
    fest = {_a_fecha(rs.cell(i, 10).value) for i in range(7, rs.max_row + 1) if isinstance(rs.cell(i, 10).value, (dt.datetime, dt.date))}
    filas = {}
    for i in range(P.FILA_ENCABEZADO + 1, ws.max_row + 1):
        cuenta = _texto_celda(ws.cell(i, cols["Cuenta"]).value)
        if not cuenta:
            continue
        inicio, inicio_mal = _celda_fecha(ws.cell(i, cols["Fecha inicio"]).value)
        limite, limite_mal = _celda_fecha(ws.cell(i, cols["Fecha límite"]).value)
        hecho, hecho_mal = _celda_fecha(ws.cell(i, cols["Hecho el"]).value)
        filas[cuenta] = {"responsable": _texto_celda(ws.cell(i, cols["Responsable"]).value), "estado": _texto_celda(ws.cell(i, cols["Estado"]).value),
                         "nota": _texto_celda(ws.cell(i, cols["Nota"]).value), "inicio": inicio, "inicio_invalido": inicio_mal,
                         "limite": limite, "limite_invalido": limite_mal, "hecho_el": hecho, "hecho_invalido": hecho_mal}
    return {"inicio": fechas["Inicio del cierre"], "cierre": fechas["Fecha de cierre"], "festivos": fest, "filas": filas, "archivo": ruta.name}


# ====================================================================== armado de las tareas
def _aviso(avisos, codigo, mensaje):
    avisos.append({"codigo": codigo, "mensaje": mensaje})


def _corte_desde_titulo(lineas):
    """La fecha de corte que dice el título del balance (la más reciente que aparezca), o None."""
    texto = " ".join(str(x) for x in lineas)
    halladas = []
    for d, m, a in re.findall(r"(?<!\d)(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})(?!\d)", texto):
        try:
            halladas.append(dt.date(int(a), int(m), int(d)))
        except ValueError:
            pass
    for a, m, d in re.findall(r"(?<!\d)(\d{4})-(\d{2})-(\d{2})(?!\d)", texto):
        try:
            halladas.append(dt.date(int(a), int(m), int(d)))
        except ValueError:
            pass
    for d, mes, a in re.findall(r"(?<!\d)(\d{1,2}) de ([a-záéíóú]+) de[l]? (\d{4})", texto.lower()):
        if _norm(mes) in {_norm(k) for k in MESES}:
            numero = next(v for k, v in MESES.items() if _norm(k) == _norm(mes))
            try:
                halladas.append(dt.date(int(a), numero, int(d)))
            except ValueError:
                pass
    halladas = [d for d in halladas if 1990 <= d.year <= 2100]
    return max(halladas) if halladas else None


def _leer_balance(balance, usar_ajustado):
    try:
        return LB.leer_balance(str(balance), usar_ajustado=usar_ajustado)
    except LB.BalanceError as e:
        raise ValueError(f"No pude leer el balance de prueba: {e}") from e
    except Exception as e:
        raise ValueError(f"No pude leer el balance de prueba ({type(e).__name__}): {e}") from e


def _filas_base(bal, reglas, avisos):
    """Una fila por cuenta (clases 1 a 3) y una por grupo de dos dígitos (clases 4 a 7), con su regla. Lo que no tiene saldo o regla se avisa."""
    por_cuenta = {c: round(s, 2) for c, s in bal.por_cuenta().items()}
    nombres = {}
    for f in bal.filas:
        if f["nombre_cuenta"] and f["codigo"] not in nombres:
            nombres[f["codigo"]] = f["nombre_cuenta"]
    fuera = sorted(c for c in por_cuenta if c[0] not in "1234567")
    if fuera:
        lista = ", ".join(fuera[:10]) + (f" y {len(fuera) - 10} más" if len(fuera) > 10 else "")
        _aviso(avisos, "CUENTAS_FUERA_DEL_TABLERO",
               f"{_plural(len(fuera), 'cuenta de orden (clases 8 y 9) queda', 'cuentas de orden (clases 8 y 9) quedan')} fuera del tablero: {lista}")
    base, grupos47 = [], {}
    for codigo in sorted(c for c in por_cuenta if c[0] in "1234567"):
        saldo = por_cuenta[codigo]
        if codigo[0] in "123":
            if abs(saldo) >= 0.005:
                base.append({"cuenta": codigo, "nombre_cuenta": nombres.get(codigo) or f"Cuenta {codigo}", "saldo": saldo})
        else:
            g = grupos47.setdefault(codigo[:2], {"saldo": 0.0, "cuentas": 0})
            g["saldo"] += saldo
            g["cuentas"] += 1 if abs(saldo) >= 0.005 else 0
    nombre_grupo = lambda g: reglas["grupos"].get(g) or f"Grupo {g}"
    for g, v in grupos47.items():
        if v["cuentas"]:
            base.append({"cuenta": g, "nombre_cuenta": f"{nombre_grupo(g)} ({_plural(v['cuentas'], 'cuenta', 'cuentas')})", "saldo": round(v["saldo"], 2)})
    filas, sin_regla, sin_nombre = [], [], set()
    for b in sorted(base, key=lambda x: x["cuenta"]):
        g = b["cuenta"][:2]
        if g not in reglas["grupos"]:
            sin_nombre.add(g)
        r = resolver_regla(b["cuenta"], b["nombre_cuenta"], reglas)
        if r is None:
            sin_regla.append(b["cuenta"])
            continue
        filas.append({"cuenta": b["cuenta"], "clase": b["cuenta"][0], "grupo": g, "nombre_grupo": limpio(nombre_grupo(g)),
                      "nombre_cuenta": limpio(b["nombre_cuenta"]), "saldo": _num(b["saldo"]), "tarea": limpio(r["tarea"]), "agentes": r["agentes"],
                      "cargo": limpio(r["cargo"]), "plazo": r["plazo"], "regla": limpio(r["regla"])})
    if sin_nombre:
        _aviso(avisos, "GRUPO_SIN_NOMBRE", f"Los grupos {', '.join(sorted(sin_nombre))} no tienen nombre en reglas_tablero.json (sección grupos): "
                                           "se muestran como «Grupo NN». Agregue su nombre para que el tablero sea más claro.")
    if sin_regla:
        _aviso(avisos, "SIN_REGLA", f"No hay regla para {_plural(len(sin_regla), 'cuenta o grupo', 'cuentas o grupos')} ({', '.join(sin_regla[:15])}): "
                                    "no tienen tarea en el tablero. Agregue su regla en reglas_tablero.json y vuelva a generarlo.")
    return filas


def _aplicar_avance(filas, avance, hoy, dias, fest, inicio_v, cierre_v, avisos):
    """Pasa a las filas lo que el equipo diligenció en el tablero anterior. Una fecha es manual si no coincide con la que correspondía
    con la ventana anterior; las manuales se conservan y las demás se recalcularon ya con la ventana nueva."""
    viejos = dias_habiles(avance["inicio"], avance["cierre"], avance["festivos"])
    cuentas = set()
    n_resp = n_estado = n_manual = 0
    for f in filas:
        a = avance["filas"].get(f["cuenta"])
        if a is None:
            continue
        cuentas.add(f["cuenta"])
        donde = f["cuenta"]
        f["responsable"] = limpio(a["responsable"]).strip()
        f["nota"] = limpio(a["nota"]).strip()
        n_resp += 1 if f["responsable"] else 0
        estado = {"": "Pendiente", "pendiente": "Pendiente", "en curso": "En curso", "hecho": "Hecho"}.get(_norm(a["estado"]))
        if estado is None:
            _aviso(avisos, "ESTADO_INVALIDO", f"La cuenta {donde} tiene el estado «{limpio(a['estado'])}», que no es Pendiente, En curso ni Hecho: quedó Pendiente.")
            estado = "Pendiente"
        f["estado"] = estado
        n_estado += 0 if estado == "Pendiente" else 1
        if estado == "Hecho":
            if a["hecho_el"]:
                f["hecho_el"] = a["hecho_el"]
            else:
                f["hecho_el"] = hoy
                if a["hecho_invalido"]:
                    _aviso(avisos, "FECHA_INVALIDA", f"La cuenta {donde} tiene «Hecho el» con «{limpio(a['hecho_invalido'])}», que no es una fecha.")
                _aviso(avisos, "HECHO_SIN_FECHA", f"La cuenta {donde} está en Hecho sin fecha en «Hecho el»: se tomó la de hoy ({_fecha(hoy)}).")
        elif a["hecho_el"]:
            _aviso(avisos, "HECHO_EL_IGNORADO", f"La cuenta {donde} tiene fecha en «Hecho el» pero su estado es {estado}: se ignoró esa fecha.")
        for campo, rotulo in (("inicio", "Fecha inicio"), ("limite", "Fecha límite")):
            if a[campo + "_invalido"]:
                _aviso(avisos, "FECHA_INVALIDA", f"La cuenta {donde} tiene en «{rotulo}» el texto «{limpio(a[campo + '_invalido'])}», que no es una fecha: se dejó la calculada.")
        ini_viejo, lim_viejo, _ = programar(f["plazo"], viejos) if viejos else (None, None, 0)
        cambio_ini = bool(a["inicio"]) and a["inicio"] != ini_viejo
        cambio_lim = bool(a["limite"]) and a["limite"] != lim_viejo
        if not (cambio_ini or cambio_lim):
            continue
        # basta que una de las dos fechas la haya cambiado una persona para que la fila quede fija: se conservan las dos del Excel
        ini, lim = a["inicio"] or f["inicio"], a["limite"] or f["limite"]
        if lim < ini:
            _aviso(avisos, "FECHA_LIMITE_ANTERIOR", f"La cuenta {donde} quedó con la fecha límite ({_fecha(lim)}) anterior a la de inicio ({_fecha(ini)}): "
                                                    "se dejaron las fechas calculadas.")
            continue
        for fecha, rotulo in ((ini, "inicio"), (lim, "límite")):
            if not es_habil(fecha, fest):
                _aviso(avisos, "FECHA_NO_HABIL", f"La fecha {rotulo} de la cuenta {donde} ({_fecha(fecha)}) no es un día hábil.")
        if ini < inicio_v or lim > cierre_v:
            f["fuera_ventana"] = True
            _aviso(avisos, "FECHA_FUERA_DE_VENTANA", f"Las fechas de la cuenta {donde} ({_fecha(ini)} a {_fecha(lim)}) quedan fuera de la ventana del cierre "
                                                     f"({_fecha(inicio_v)} a {_fecha(cierre_v)}).")
        f["inicio"], f["limite"], f["fecha_manual"] = ini, lim, True
        f["dias_habiles"] = len(dias_habiles(ini, lim, fest))
        n_manual += 1
    perdidas = sorted(set(avance["filas"]) - cuentas)
    if perdidas:
        _aviso(avisos, "AVANCE_SIN_CUENTA", f"El tablero anterior tenía {_plural(len(perdidas), 'cuenta que ya no está', 'cuentas que ya no están')} en el balance "
                                            f"({', '.join(perdidas[:15])}): su avance no se trasladó.")
    _aviso(avisos, "AVANCE_TOMADO", f"Se tomó el avance del tablero anterior ({avance['archivo']}): {_plural(n_resp, 'tarea con responsable', 'tareas con responsable')}, "
                                    f"{_plural(n_estado, 'con estado distinto de Pendiente', 'con estado distinto de Pendiente')} y "
                                    f"{_plural(n_manual, 'con fechas cambiadas a mano', 'con fechas cambiadas a mano')}.")


def construir(balance, empresa, *, corte=None, materialidad=None, hoy=None, ahora=None, inicio=None, cierre=None, semanas=None, festivos_extra=(),
              quitar_festivos=(), avance=None, usar_ajustado=False, reglas=None):
    """Arma el tablero en memoria (no escribe nada): tareas, fechas, prioridades, situación y avisos."""
    if materialidad is not None and (isinstance(materialidad, bool) or not isinstance(materialidad, (int, float)) or materialidad < 0):
        raise ValueError("La materialidad debe ser un número mayor que cero (o no indicarse)")
    if reglas is None:
        reglas = cargar_reglas()
    else:
        _validar_reglas(reglas)
    avisos = []
    bal = _leer_balance(balance, usar_ajustado)
    if corte is None:
        corte = _corte_desde_titulo(bal.encabezados_hoja)
        if corte is None:
            raise ValueError("No pude determinar la fecha de corte del balance: indíquela con --corte AAAA-MM-DD (o --anio AAAA)")
        _aviso(avisos, "CORTE_DEL_TITULO", f"La fecha de corte ({_fecha(corte)}) se tomó del título del balance; confirme que sea la correcta.")
    corte = _a_fecha(corte, "fecha de corte")
    hoy = _a_fecha(hoy, "fecha de hoy") if hoy else hoy_del_sistema()
    ahora = ahora or dt.datetime.now()
    inicio = _a_fecha(inicio, "fecha de inicio") if inicio else None
    cierre = _a_fecha(cierre, "fecha de cierre") if cierre else None
    if semanas is not None and cierre is not None:
        raise ValueError("Indique la fecha de cierre o las semanas del cierre, no las dos")
    ant = leer_avance(avance) if avance else None

    anios = {corte.year, hoy.year}
    for d in (inicio, cierre):
        anios |= {d.year} if d else set()
    if ant:
        anios |= {ant["inicio"].year, ant["cierre"].year}
        for a in ant["filas"].values():
            anios |= {d.year for d in (a["inicio"], a["limite"], a["hecho_el"]) if d}
    fest = calendario(range(min(anios), max(anios) + 2), festivos_extra, quitar_festivos)
    if inicio is None:
        inicio = siguiente_habil(corte, fest)
    if cierre is None:
        cierre = cierre_por_defecto(inicio, fest) if semanas is None else cierre_por_semanas(inicio, semanas, fest)
    if cierre <= inicio:
        raise ValueError(f"La fecha de cierre ({_fecha(cierre)}) debe ser posterior a la de inicio ({_fecha(inicio)})")
    dias = dias_habiles(inicio, cierre, fest)
    if not dias:
        raise ValueError(f"La ventana del cierre ({_fecha(inicio)} a {_fecha(cierre)}) no tiene días hábiles")
    if len(dias) < DIAS_VENTANA_CORTA:
        _aviso(avisos, "VENTANA_CORTA", f"La ventana del cierre tiene solo {_plural(len(dias), 'día hábil', 'días hábiles')} (menos de {DIAS_VENTANA_CORTA}): "
                                        "las tareas largas quedan muy comprimidas.")
    if not materialidad:
        _aviso(avisos, "SIN_MATERIALIDAD", "No se indicó la materialidad: las tareas quedan con prioridad «Sin definir». Corra el P1 y vuelva a generar el tablero con --materialidad.")
    c = bal.controles
    control = {"cuadra": bool(c["suma_saldo_final_ok"]), "diferencia": _num(c["suma_saldo_final"])}
    if not control["cuadra"]:
        _aviso(avisos, "BALANCE_NO_CUADRA", f"El balance de prueba no cuadra: la suma de los saldos de las clases 1 a 7 da $ {P._pesos_texto(c['suma_saldo_final'])} (debe ser cero).")
    for nota in bal.notas:
        _aviso(avisos, "BALANCE_NOTA", limpio(nota))

    filas = _filas_base(bal, reglas, avisos)
    if not filas:
        raise ValueError("El balance no tiene cuentas con saldo en las clases 1 a 7 que tengan regla: no hay tareas que programar")
    d3 = sumar_habiles(hoy, 3, fest)
    for f in filas:
        f["prioridad"] = prioridad(f["saldo"], materialidad)
        f["inicio"], f["limite"], f["dias_habiles"] = programar(f["plazo"], dias)
        f.update({"responsable": "", "estado": "Pendiente", "hecho_el": None, "nota": "", "fecha_manual": False, "fuera_ventana": False})
    if ant:
        _aplicar_avance(filas, ant, hoy, dias, fest, dias[0], cierre, avisos)
    for f in filas:
        f["situacion"] = situacion(f["estado"], f["limite"], hoy, d3)
    anios_ventana = range(inicio.year, cierre.year + 1)
    return {"empresa": dict(empresa), "corte": corte, "hoy": hoy, "ahora": ahora, "materialidad": materialidad, "inicio": inicio, "cierre": cierre,
            "dias": dias, "n_dias": len(dias), "d3": d3, "festivos": {d: n for d, n in fest.items() if d.year in anios_ventana}, "filas": filas,
            "avisos": avisos, "control": control, "balance": Path(str(balance)).name, "campo_saldo": bal.campo_saldo}


# ====================================================================== medidas del tablero
def indicadores(res):
    filas, hoy, d3 = res["filas"], res["hoy"], res["d3"]
    sit = [situacion(f["estado"], f["limite"], hoy, d3) for f in filas]
    total = len(filas)
    hechas = sum(1 for f in filas if f["estado"] == "Hecho")
    abiertas_altas = [f for f in filas if f["prioridad"] == "Alta" and f["estado"] != "Hecho"]
    return {"total": total, "hechas": hechas, "en_curso": sum(1 for f in filas if f["estado"] == "En curso"),
            "pendientes": sum(1 for f in filas if f["estado"] == "Pendiente"), "vencidas": sit.count("Vencida"),
            "vencen_pronto": sit.count("Vence pronto"), "al_dia": sit.count("Al día"),
            "alta_sin_responsable": sum(1 for f in abiertas_altas if not f["responsable"]),
            "avance": hechas / total if total else 0.0, "dias_restantes": sum(1 for d in res["dias"] if d >= hoy),
            "saldo_alta": _num(round(sum(abs(f["saldo"]) for f in abiertas_altas), 2))}


def carga_por_dia(res):
    """Tareas abiertas (no hechas) que están en curso según sus fechas, en cada día hábil de la ventana."""
    abiertas = [f for f in res["filas"] if f["estado"] != "Hecho"]
    return [sum(1 for f in abiertas if f["inicio"] <= d <= f["limite"]) for d in res["dias"]]


def curva_s(res):
    """Tareas acumuladas que deberían estar terminadas (plan, por fecha límite) y las que ya lo están (real, por «Hecho el»)."""
    dias, filas = res["dias"], res["filas"]
    return {"dias": dias, "plan": [sum(1 for f in filas if f["limite"] <= d) for d in dias],
            "real": [sum(1 for f in filas if f["estado"] == "Hecho" and f["hecho_el"] and f["hecho_el"] <= d) for d in dias]}


def sobrecarga(res, umbral=UMBRAL_SOBRECARGA):
    """{responsable: [días]} con los días en que una misma persona (o cargo sugerido) tiene umbral o más tareas abiertas a la vez."""
    por = {}
    for f in res["filas"]:
        if f["estado"] != "Hecho":
            por.setdefault(responsable_efectivo(f), []).append(f)
    salida = {}
    for quien, tareas in por.items():
        dias = [d for d in res["dias"] if sum(1 for f in tareas if f["inicio"] <= d <= f["limite"]) >= umbral]
        if dias:
            salida[quien] = dias
    return salida


# ====================================================================== Excel
COLOR_ENTRADA, COLOR_AMBAR = "FFF2CC", "FFC000"
COLOR_BARRA = {"Hecha": "A9D08E", "Vencida": "FF7C80", "En curso": "9DC3E6", "Pendiente": "D9D9D9"}
R_HOY, R_CORTE, R_INICIO, R_CIERRE, R_MAT, R_D3, R_NVENT, R_REST, R_CUADRE = 7, 8, 9, 10, 11, 12, 13, 14, 15
FILA_FESTIVOS, FILAS_FESTIVO_LIBRES = 8, 12
LETRA_PRIORIDAD = {"Alta": "A", "Media": "M", "Baja": "B"}


def _agentes_texto(f):
    return " · ".join(f["agentes"]) if f["agentes"] else SIN_AGENTE


def _titulo_hoja(ws, res, titulo):
    emp = dict(res["empresa"], razon_social=limpio(res["empresa"].get("razon_social") or ""))
    P.escribir_titulo(ws, "TABLERO", titulo, emp, _fecha(res["corte"]), materialidad=res["materialidad"])
    mat = f"$ {P._pesos_texto(res['materialidad'])}" if res["materialidad"] else "[NO DISPONIBLE]"
    ws["A3"] = (f"Corte {_fecha(res['corte'])} · Ventana {_fecha(res['inicio'])} a {_fecha(res['cierre'])} ({res['n_dias']} días hábiles) · "
                f"Materialidad {mat} · Hoy {_fecha(res['hoy'])} · Generado {res['ahora']:%d/%m/%Y %H:%M}")


def _hoja_tareas(wb, res, rango_festivos):
    from openpyxl.styles import PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    ws = wb.create_sheet("Tareas")
    s = P.estilos()
    _titulo_hoja(ws, res, "de cierre: tareas por cuenta, responsables y fechas")
    ws["A5"] = ("Diligencie las celdas en amarillo claro: Responsable, Fecha inicio, Fecha límite, Estado, Hecho el y Nota. No agregue ni mueva columnas: "
                "para comentarios use Nota. Las fechas en ámbar quedan fuera de la ventana. Para actualizar, vuelva a correr el módulo M8 con este archivo como avance.")
    ws["A5"].font = s["normal"]
    filas = []
    for i, f in enumerate(res["filas"], P.FILA_ENCABEZADO + 1):
        filas.append([f["grupo"], f["nombre_grupo"], f["cuenta"], f["nombre_cuenta"], f["saldo"], f["prioridad"], f["tarea"], _agentes_texto(f), f["cargo"],
                      f["responsable"] or None, f["inicio"], f["limite"], f"=NETWORKDAYS(K{i},L{i},{rango_festivos})", f["estado"],
                      f'=IF(N{i}="Hecho","Hecha",IF(L{i}<Resumen!$B${R_HOY},"Vencida",IF(L{i}<=Resumen!$B${R_D3},"Vence pronto","Al día")))',
                      f["hecho_el"], f["nota"] or None])
    P.escribir_tabla(ws, COLUMNAS, filas, formatos={"Saldo": "pesos", "Fecha inicio": "dd/mm/yyyy", "Fecha límite": "dd/mm/yyyy",
                                                    "Hecho el": "dd/mm/yyyy", "Días hábiles": "entero"})
    ultima = P.FILA_ENCABEZADO + len(filas)
    entrada, ambar = PatternFill("solid", fgColor=COLOR_ENTRADA), PatternFill("solid", fgColor=COLOR_AMBAR)
    for i, f in enumerate(res["filas"], P.FILA_ENCABEZADO + 1):
        for nombre in ENTRADAS:
            ws.cell(i, COLUMNAS.index(nombre) + 1).fill = entrada
        if f["fuera_ventana"]:
            if f["inicio"] < res["dias"][0] or f["inicio"] > res["cierre"]:
                ws.cell(i, COLUMNAS.index("Fecha inicio") + 1).fill = ambar
            if f["limite"] > res["cierre"] or f["limite"] < res["dias"][0]:
                ws.cell(i, COLUMNAS.index("Fecha límite") + 1).fill = ambar
    lista = DataValidation(type="list", formula1='"' + ",".join(ESTADOS) + '"', allow_blank=True)
    lista.add(f"N{P.FILA_ENCABEZADO + 1}:N{ultima}")
    ws.add_data_validation(lista)
    ws.auto_filter.ref = f"A{P.FILA_ENCABEZADO}:Q{ultima}"
    for letra, ancho in zip("ABCDEFGHIJKLMNOPQ", (8, 26, 14, 34, 16, 11, 52, 12, 24, 18, 13, 13, 10, 12, 13, 13, 36)):
        ws.column_dimensions[letra].width = ancho
    return ultima


def _hoja_cronograma(wb, res):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    ws = wb.create_sheet("Cronograma")
    s = P.estilos()
    _titulo_hoja(ws, res, "Cronograma del cierre (una columna por día hábil)")
    ws["A5"] = ("Gris: pendiente · Azul: en curso · Verde: hecha · Rojo: vencida · Columna ámbar: hoy · La letra de la barra es la prioridad (A, M, B). "
                "Responsable en gris: cargo sugerido, sin persona asignada.")
    ws["A5"].font = s["normal"]
    dias = res["dias"]
    enc = ["Cuenta", "Tarea", "Responsable", "Inicio", "Límite"] + [
        f"{d:%d/%m}\n{DIAS_SEMANA[d.weekday()]}" + ("\nCierre" if k == len(dias) - 1 else "") for k, d in enumerate(dias)]
    filas = [[f["cuenta"], f["tarea"], f["responsable"] or f["cargo"], f["inicio"], f["limite"]] + [None] * len(dias) for f in res["filas"]]
    P.escribir_tabla(ws, enc, filas, formatos={"Inicio": "dd/mm/yyyy", "Límite": "dd/mm/yyyy"})
    gris = Font(name=P.FUENTE, size=10, color="808080")
    centro = Alignment(horizontal="center", vertical="center")
    for k, d in enumerate(dias):
        letra = get_column_letter(6 + k)
        ws.column_dimensions[letra].width = 6.5
        if d == res["hoy"]:
            ws.cell(P.FILA_ENCABEZADO, 6 + k).fill = PatternFill("solid", fgColor=COLOR_AMBAR)
            ws.cell(P.FILA_ENCABEZADO, 6 + k).font = Font(name=P.FUENTE, size=10, bold=True, color="000000")
    ws.row_dimensions[P.FILA_ENCABEZADO].height = 44
    for letra, ancho in zip("ABCDE", (14, 50, 22, 12, 12)):
        ws.column_dimensions[letra].width = ancho
    for i, f in enumerate(res["filas"], P.FILA_ENCABEZADO + 1):
        if not f["responsable"]:
            ws.cell(i, 3).font = gris
        color = COLOR_BARRA["Hecha"] if f["estado"] == "Hecho" else COLOR_BARRA["Vencida"] if f["situacion"] == "Vencida" else \
            COLOR_BARRA["En curso"] if f["estado"] == "En curso" else COLOR_BARRA["Pendiente"]
        primera = True
        for k, d in enumerate(dias):
            if f["inicio"] <= d <= f["limite"]:
                c = ws.cell(i, 6 + k)
                c.fill, c.alignment = PatternFill("solid", fgColor=color), centro
                if primera:
                    c.value, c.font = LETRA_PRIORIDAD.get(f["prioridad"], "-"), Font(name=P.FUENTE, size=9, bold=True)
                    primera = False
    ws.freeze_panes = "F7"


def _nombres_responsables(res):
    vistos = {}
    for f in res["filas"]:
        if f["responsable"]:
            vistos.setdefault(f["responsable"].casefold(), f["responsable"])
    return [vistos[k] for k in sorted(vistos)]


def _hoja_resumen(wb, res, ultima, rango_festivos):
    from openpyxl.styles import PatternFill
    ws = wb.create_sheet("Resumen")
    s = P.estilos()
    _titulo_hoja(ws, res, "Resumen: parámetros, tareas por situación, prioridad, responsable y cargo, controles y avisos")
    ws["A5"] = "La celda amarilla (Hoy) se puede cambiar para ver el tablero en otra fecha. Las tablas se calculan con fórmulas desde la hoja Tareas."
    ws["A5"].font = s["normal"]
    rng = lambda col: f"Tareas!${col}$7:${col}${ultima}"
    pesos, fecha = P.FORMATOS["pesos"], "dd/mm/yyyy"

    def encabezado(fila, titulos, col=1):
        for j, t in enumerate(titulos, col):
            c = ws.cell(fila, j, t)
            c.font, c.fill = s["enc_font"], s["enc_fill"]

    def seccion(fila, texto):
        ws.cell(fila, 1, texto).font = s["titulo"]

    def put(fila, col, valor, fmt=None, negrita=False):
        c = ws.cell(fila, col, valor)
        c.font = s["negrita"] if negrita else s["normal"]
        if fmt:
            c.number_format = fmt
        return c

    encabezado(6, ["Parámetro", "Valor"])
    parametros =[(R_HOY, "Hoy", res["hoy"], fecha), (R_CORTE, "Corte", res["corte"], fecha), (R_INICIO, "Inicio del cierre", res["inicio"], fecha),
                  (R_CIERRE, "Fecha de cierre", res["cierre"], fecha),
                  (R_MAT, "Materialidad", res["materialidad"] if res["materialidad"] else "[NO DISPONIBLE]", pesos),
                  (R_D3, "Tercer día hábil después de hoy", f"=WORKDAY(B{R_HOY},3,{rango_festivos})", fecha),
                  (R_NVENT, "Días hábiles de la ventana", f"=NETWORKDAYS(B{R_INICIO},B{R_CIERRE},{rango_festivos})", "0"),
                  (R_REST, "Días hábiles restantes", f"=IF(B{R_HOY}>B{R_CIERRE},0,NETWORKDAYS(MAX(B{R_HOY},B{R_INICIO}),B{R_CIERRE},{rango_festivos}))", "0"),
                  (R_CUADRE, "Control de cuadre del balance",
                   "El balance cuadra" if res["control"]["cuadra"] else f"El balance no cuadra: diferencia de $ {P._pesos_texto(res['control']['diferencia'])}", None)]
    for fila, etiqueta, valor, fmt in parametros:
        put(fila, 1, etiqueta)
        put(fila, 2, valor, fmt)
    ws.cell(R_HOY, 2).fill = PatternFill("solid", fgColor=COLOR_ENTRADA)

    # festivos
    fest = sorted(res["festivos"])
    ws.cell(6, 10, "Festivos considerados").font = s["titulo"]
    encabezado(7, ["Fecha", "Festivo"], 10)
    for k, d in enumerate(fest):
        put(FILA_FESTIVOS + k, 10, d, fecha)
        put(FILA_FESTIVOS + k, 11, res["festivos"][d])
    nota_fila = FILA_FESTIVOS + len(fest) + FILAS_FESTIVO_LIBRES
    put(nota_fila, 10, "Calendario según la Ley 51 de 1983 y la Ley Emiliani: [POR VERIFICAR] cada año. Puede escribir fechas adicionales en las filas libres de esta columna.")

    n_filas = len(res["filas"])
    f0 = 17
    # situación
    seccion(f0, "Tareas por situación")
    encabezado(f0 + 1, ["Situación", "Tareas"])
    for k, nombre in enumerate(SITUACIONES):
        r = f0 + 2 + k
        put(r, 1, nombre)
        put(r, 2, f"=COUNTIFS({rng('O')},$A{r})", "0")
    fila_total_sit = f0 + 2 + len(SITUACIONES)
    put(fila_total_sit, 1, "Total", negrita=True)
    put(fila_total_sit, 2, f"=SUM(B{f0 + 2}:B{fila_total_sit - 1})", "0", True)
    # prioridad
    p0 = fila_total_sit + 2
    seccion(p0, "Tareas por prioridad")
    encabezado(p0 + 1, ["Prioridad", "Tareas"])
    for k, nombre in enumerate(PRIORIDADES + (SIN_PRIORIDAD,)):
        r = p0 + 2 + k
        put(r, 1, nombre)
        put(r, 2, f"=COUNTIFS({rng('F')},$A{r})", "0")
    fila_total_pri = p0 + 2 + len(PRIORIDADES) + 1
    put(fila_total_pri, 1, "Total", negrita=True)
    put(fila_total_pri, 2, f"=SUM(B{p0 + 2}:B{fila_total_pri - 1})", "0", True)
    # responsable
    q0 = fila_total_pri + 2
    seccion(q0, "Tareas por responsable")
    encabezado(q0 + 1, ["Responsable", "Tareas", "Pendientes", "En curso", "Hechas", "Vencidas", "% avance"])
    nombres = _nombres_responsables(res)
    r = q0 + 2
    for nombre in nombres + [SIN_RESPONSABLE]:
        put(r, 1, nombre)
        crit = f'{rng("J")},""' if nombre == SIN_RESPONSABLE else f"{rng('J')},$A{r}"
        put(r, 2, f"=COUNTIFS({crit})", "0")
        # el criterio de celda vacía va siempre al final: LibreOffice cuenta 0 si va primero y la columna mezcla vacías con nombres
        for col, (campo, valor) in zip((3, 4, 5, 6), (("N", "Pendiente"), ("N", "En curso"), ("N", "Hecho"), ("O", "Vencida"))):
            put(r, col, f'=COUNTIFS({rng(campo)},"{valor}",{crit})', "0")
        put(r, 7, f"=IF(B{r}=0,0,E{r}/B{r})", "0%")
        r += 1
    fila_total_resp = r
    put(r, 1, "Total", negrita=True)
    for col in (2, 3, 4, 5, 6):
        letra = "BCDEF"[col - 2]
        put(r, col, f"=SUM({letra}{q0 + 2}:{letra}{r - 1})", "0", True)
    put(r, 7, f"=IF(B{r}=0,0,E{r}/B{r})", "0%", True)
    # cargo
    c0 = r + 2
    seccion(c0, "Tareas por cargo sugerido")
    encabezado(c0 + 1, ["Cargo sugerido", "Tareas"])
    cargos = sorted({f["cargo"] for f in res["filas"]})
    for k, nombre in enumerate(cargos):
        rr = c0 + 2 + k
        put(rr, 1, nombre)
        put(rr, 2, f"=COUNTIFS({rng('I')},$A{rr})", "0")
    fila_total_car = c0 + 2 + len(cargos)
    put(fila_total_car, 1, "Total", negrita=True)
    put(fila_total_car, 2, f"=SUM(B{c0 + 2}:B{fila_total_car - 1})", "0", True)
    # controles
    k0 = fila_total_car + 2
    seccion(k0, "Controles")
    encabezado(k0 + 1, ["Control", "Esperado", "Obtenido", "Diferencia", "Estado"])
    total_tareas = f"=COUNTA({rng('C')})"
    controles = [("Tareas por responsable suman el total de tareas", total_tareas, f"=B{fila_total_resp}"),
                 ("Tareas por situación suman el total de tareas", total_tareas, f"=B{fila_total_sit}"),
                 ("Tareas por prioridad suman el total de tareas", total_tareas, f"=B{fila_total_pri}"),
                 ("Tareas por cargo sugerido suman el total de tareas", total_tareas, f"=B{fila_total_car}"),
                 ("Tareas del tablero = cuentas y grupos del balance con tarea", n_filas, total_tareas)]
    for k, (nombre, esperado, obtenido) in enumerate(controles):
        rr = k0 + 2 + k
        put(rr, 1, nombre)
        put(rr, 2, esperado, "0")
        put(rr, 3, obtenido, "0")
        put(rr, 4, f"=C{rr}-B{rr}", "0")
        put(rr, 5, f'=IF(D{rr}=0,"OK","REVISAR")')
    rr = k0 + 2 + len(controles)
    put(rr, 1, "Suma de saldos finales del balance (clases 1 a 7) = 0")
    put(rr, 2, 0, pesos)
    put(rr, 3, res["control"]["diferencia"], pesos)
    put(rr, 4, f"=C{rr}-B{rr}", pesos)
    put(rr, 5, f'=IF(ABS(D{rr})<={LB.TOL},"OK","REVISAR")')
    # avisos
    a0 = rr + 2
    seccion(a0, "Avisos del armado")
    encabezado(a0 + 1, ["Aviso", "Qué pasó"])
    if res["avisos"]:
        for k, a in enumerate(res["avisos"]):
            put(a0 + 2 + k, 1, a["codigo"])
            put(a0 + 2 + k, 2, a["mensaje"])
    else:
        put(a0 + 2, 1, "Sin avisos")
    for letra, ancho in zip("ABCDEFGHIJK", (52, 16, 14, 14, 12, 12, 12, 4, 4, 14, 44)):
        ws.column_dimensions[letra].width = ancho


def _libro(res):
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    n_fest = len(res["festivos"])
    rango = f"Resumen!$J${FILA_FESTIVOS}:$J${FILA_FESTIVOS + n_fest + FILAS_FESTIVO_LIBRES - 1}"
    ultima = _hoja_tareas(wb, res, rango)
    _hoja_cronograma(wb, res)
    _hoja_resumen(wb, res, ultima, rango.replace("Resumen!", ""))
    return wb


def _ruta_salida(ruta, extension, que):
    ruta = Path(ruta)
    if ruta.is_dir():
        raise ValueError(f"La ruta de salida de {que} es una carpeta ({ruta}): indique el nombre del archivo {extension}")
    if ruta.suffix.lower() != extension:
        raise ValueError(f"El archivo de {que} debe terminar en {extension} (recibí {ruta.name})")
    return ruta


def escribir_excel(res, ruta):
    """Escribe el Excel con la validación del método y el recálculo de las fórmulas. Si no cumple, no queda nada nuevo ni se pisa el anterior."""
    ruta = _ruta_salida(ruta, ".xlsx", "el Excel")
    return P._guardar_con_validacion(ruta, lambda destino: _libro(res).save(destino), MODULO, validar=True, recalcular=True)


# ====================================================================== dashboard HTML
def _iso(d):
    return d.isoformat() if d else None


def datos_para_html(res):
    """Todo lo que el dashboard necesita, en tipos que van a JSON (las fechas como AAAA-MM-DD)."""
    emp = res["empresa"]
    filas = []
    for f in res["filas"]:
        filas.append({"cuenta": f["cuenta"], "clase": f["clase"], "grupo": f["grupo"], "nombre_grupo": f["nombre_grupo"],
                      "nombre_cuenta": f["nombre_cuenta"], "saldo": f["saldo"], "prioridad": f["prioridad"], "tarea": f["tarea"],
                      "agentes": f["agentes"], "cargo": f["cargo"], "plazo": f["plazo"], "responsable": f["responsable"], "inicio": _iso(f["inicio"]),
                      "limite": _iso(f["limite"]), "dias_habiles": f["dias_habiles"], "estado": f["estado"], "hecho_el": _iso(f["hecho_el"]),
                      "nota": f["nota"], "fecha_manual": f["fecha_manual"], "fuera_ventana": f["fuera_ventana"], "regla": f["regla"]})
    return {"empresa": {"razon_social": limpio(emp.get("razon_social") or ""), "nit": P._nit_texto(emp)}, "corte": _iso(res["corte"]),
            "inicio": _iso(res["inicio"]), "cierre": _iso(res["cierre"]), "hoy": _iso(res["hoy"]), "d3": _iso(res["d3"]),
            "generado": res["ahora"].strftime("%Y-%m-%d %H:%M"), "materialidad": res["materialidad"], "n_dias": res["n_dias"],
            "dias": [_iso(d) for d in res["dias"]], "festivos": [_iso(d) for d in sorted(res["festivos"])], "control": res["control"],
            "avisos": [{"codigo": a["codigo"], "mensaje": a["mensaje"]} for a in res["avisos"]], "umbral_sobrecarga": UMBRAL_SOBRECARGA, "filas": filas}


def _json_incrustable(datos):
    """JSON que puede ir dentro de una etiqueta script sin cerrarla ni abrir comentarios: los caracteres delicados van como escape \\uXXXX."""
    texto = json.dumps(datos, ensure_ascii=False, separators=(",", ":"))
    for c, e in (("<", "\\u003c"), (">", "\\u003e"), ("&", "\\u0026"), (" ", "\\u2028"), (" ", "\\u2029")):
        texto = texto.replace(c, e)
    return texto


def _html_texto(s):
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def _armar_html(res):
    try:
        plantilla = PLANTILLA_HTML.read_text(encoding="utf-8")
    except OSError as e:
        raise ValueError(f"No encontré la plantilla del dashboard ({PLANTILLA_HTML.name}): {type(e).__name__}") from e
    emp = res["empresa"]
    valores = {"TITULO": _html_texto(f"Tablero de cierre · {limpio(emp.get('razon_social') or '')}"),
               "EMPRESA": _html_texto(limpio(emp.get("razon_social") or "RAZÓN SOCIAL PENDIENTE")), "NIT": _html_texto(P._nit_texto(emp)),
               "FOTO": _html_texto(f"Foto del {res['ahora']:%d/%m/%Y %H:%M} · Hoy {_fecha(res['hoy'])} · Solo lectura"),
               "DATOS": _json_incrustable(datos_para_html(res))}
    return re.sub(r"@@([A-Z]+)@@", lambda m: valores[m.group(1)], plantilla)


def escribir_html(res, ruta):
    """Escribe el dashboard (un solo archivo, sin internet) con la misma validación del método."""
    ruta = _ruta_salida(ruta, ".html", "el dashboard")
    html = _armar_html(res)
    return P._guardar_con_validacion(ruta, lambda destino: Path(destino).write_text(html, encoding="utf-8"), MODULO, validar=True, recalcular=False)


# ====================================================================== línea de comandos
def _fecha_cli(valor, opcion):
    d = _fecha_texto(valor)
    if d is None:
        raise ValueError(f"La fecha de {opcion} no es válida (use AAAA-MM-DD o DD/MM/AAAA): {valor!r}")
    return d


def _fechas_cli(valor, opcion):
    return [_fecha_cli(t, opcion) for t in str(valor or "").split(",") if t.strip()]


def _semanas_cli(valor):
    if valor is None:
        return None
    texto = str(valor).strip()
    if not re.fullmatch(r"\d{1,2}", texto) or not 1 <= int(texto) <= MAX_SEMANAS:
        raise ValueError(f"--semanas debe ser un número entero de 1 a {MAX_SEMANAS} (recibí {valor!r})")
    return int(texto)


def _materialidad_cli(valor):
    if valor is None:
        return None
    t = str(valor).strip().replace("$", "").replace(" ", "")
    if re.fullmatch(r"\d{1,3}([.,]\d{3})+", t):
        t = re.sub(r"[.,]", "", t)
    try:
        v = float(t)
    except ValueError:
        raise ValueError(f"La materialidad debe ser un número, por ejemplo 25000000 (recibí {valor!r})") from None
    if not v > 0 or v in (float("inf"),):
        raise ValueError(f"La materialidad debe ser un número mayor que cero (recibí {valor!r})")
    return _num(v)


def _buscar_balance(carpeta, empresa):
    """Ruta del balance de prueba de la empresa según el inventario de la recepción (_recepcion/inventario.json junto a la carpeta), o None."""
    inv_ruta = Path(carpeta).resolve().parent / "_recepcion" / "inventario.json"
    try:
        inv = json.loads(inv_ruta.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None, []
    if not isinstance(inv, dict):
        return None, []
    claves = {str(empresa.get(k)) for k in ("id", "nit") if empresa.get(k)}
    orden = {"alta": 0, "media": 1, "baja": 2}
    candidatos = []
    for a in inv.get("archivos", []):
        if not isinstance(a, dict) or str(a.get("empresa_nit")) not in claves:
            continue
        if "balance_prueba_terceros" not in ({a.get("tipo")} | set(a.get("tipos") or [])):
            continue
        for ruta in (a.get("ruta_abs"), str(Path(inv.get("carpeta") or "") / a["ruta_rel"]) if a.get("ruta_rel") else None):
            if ruta and Path(ruta).is_file():
                candidatos.append((orden.get(a.get("confianza"), 3), -(a.get("anio") or 0), -(a.get("bytes") or 0), Path(ruta)))
                break
    if not candidatos:
        return None, []
    candidatos.sort(key=lambda x: x[:3])
    avisos = []
    if len(candidatos) > 1:
        avisos.append(f"La recepción identificó {len(candidatos)} balances de prueba de la empresa: se usó {candidatos[0][3].name}. "
                      "Si no es el correcto, indíquelo con --balance.")
    return candidatos[0][3], avisos


def _texto_resumen(res, ind, excel, html, avisos):
    emp = res["empresa"]
    n = ind["total"]
    por_prio = {p: sum(1 for f in res["filas"] if f["prioridad"] == p) for p in PRIORIDADES + (SIN_PRIORIDAD,)}
    prio = ", ".join(f"{v} {k}" for k, v in por_prio.items() if k != SIN_PRIORIDAD or v)
    v, vp, ad, h = ind["vencidas"], ind["vencen_pronto"], ind["al_dia"], ind["hechas"]
    lineas = [f"{limpio(emp.get('razon_social') or 'RAZÓN SOCIAL PENDIENTE')} (NIT {P._nit_texto(emp)}): tablero de cierre al {_fecha(res['corte'])}",
              f"{_plural(n, 'tarea', 'tareas')} ({prio})",
              f"Ventana: {_fecha(res['inicio'])} a {_fecha(res['cierre'])} ({_plural(res['n_dias'], 'día hábil', 'días hábiles')})",
              f"Situación al {_fecha(res['hoy'])}: {_plural(v, 'vencida', 'vencidas')}, {vp} {'vence pronto' if vp == 1 else 'vencen pronto'}, "
              f"{ad} al día, {_plural(h, 'hecha', 'hechas')}",
              f"Excel: {excel}", f"Dashboard: {html}"]
    if avisos:
        lineas.append(f"Avisos ({len(avisos)}):")
        lineas += [f"  - {a}" for a in avisos]
    return "\n".join(lineas)


def _ejecutar(a):
    carpeta = Path(a.carpeta)
    estado = E.cargar_estado(carpeta)
    empresa = estado["empresa"]
    extra_avisos = []
    hoy = _fecha_cli(a.hoy, "--hoy") if a.hoy else None
    inicio = _fecha_cli(a.inicio, "--inicio") if a.inicio else None
    cierre = _fecha_cli(a.cierre, "--cierre") if a.cierre else None
    semanas = _semanas_cli(a.semanas)
    festivos_extra, quitar = _fechas_cli(a.festivos_extra, "--festivos-extra"), _fechas_cli(a.quitar_festivos, "--quitar-festivos")
    materialidad = _materialidad_cli(a.materialidad)
    corte = _fecha_cli(a.corte, "--corte") if a.corte else None
    if corte is None and a.anio:
        if not re.fullmatch(r"\d{4}", str(a.anio)):
            raise ValueError(f"El año de --anio debe tener cuatro dígitos (recibí {a.anio!r})")
        corte = dt.date(int(a.anio), 12, 31)
    balance = Path(a.balance) if a.balance else None
    if balance is None:
        balance, extra = _buscar_balance(carpeta, empresa)
        extra_avisos += extra
    if balance is None:
        raise ValueError("No encontré el balance de prueba de la empresa. Indique su ruta con --balance (o corra antes la recepción para que lo identifique).")
    if not balance.is_file():
        raise ValueError(f"No existe el balance de prueba: {balance}. Revise la ruta de --balance.")
    reg = P.cargar_registro()
    ruta_excel = Path(a.salida_excel) if a.salida_excel else carpeta / P.nombre_entregable(MODULO, "excel", empresa, registro=reg)
    ruta_html = Path(a.salida_html) if a.salida_html else carpeta / P.nombre_entregable(MODULO, "word", empresa, registro=reg)
    avance = None
    if not a.sin_avance:
        avance = Path(a.avance) if a.avance else (ruta_excel if ruta_excel.is_file() else None)
    res = construir(balance, empresa, corte=corte, materialidad=materialidad, hoy=hoy, inicio=inicio, cierre=cierre, semanas=semanas, festivos_extra=festivos_extra,
                    quitar_festivos=quitar, avance=avance, usar_ajustado=a.ajustado, reglas=cargar_reglas(a.reglas) if a.reglas else None)
    ruta_excel = _ruta_salida(ruta_excel, ".xlsx", "el Excel")
    ruta_html = _ruta_salida(ruta_html, ".html", "el dashboard")
    escribir_excel(res, ruta_excel)
    escribir_html(res, ruta_html)
    ind = indicadores(res)
    avisos = extra_avisos + [x["mensaje"] for x in res["avisos"]]
    if a.json:
        por_prio = {p: sum(1 for f in res["filas"] if f["prioridad"] == p) for p in PRIORIDADES + (SIN_PRIORIDAD,)}
        print(json.dumps({"empresa": {"nit": P._nit_texto(empresa), "razon_social": limpio(empresa.get("razon_social") or "")}, "corte": _iso(res["corte"]),
                          "hoy": _iso(res["hoy"]), "balance": res["balance"],
                          "ventana": {"inicio": _iso(res["inicio"]), "cierre": _iso(res["cierre"]), "dias_habiles": res["n_dias"]},
                          "prioridades": por_prio, "indicadores": ind, "excel": str(ruta_excel), "dashboard": str(ruta_html), "avisos": avisos},
                         ensure_ascii=False, indent=1))
    else:
        print(_texto_resumen(res, ind, ruta_excel, ruta_html, avisos))
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description="Módulo 8: tablero de cierre (tareas por cuenta, cronograma y dashboard) a partir del balance de prueba.")
    ap.add_argument("carpeta", help="Carpeta de la empresa (la que tiene estado.json)")
    ap.add_argument("--balance", help="Balance de prueba por tercero; si no se indica, se toma el que identificó la recepción")
    ap.add_argument("--corte", help="Fecha de corte AAAA-MM-DD; si no se indica, se toma del título del balance")
    ap.add_argument("--anio", help="Año fiscal (equivale a --corte AAAA-12-31)")
    ap.add_argument("--materialidad", help="Materialidad en pesos (del P1); sin ella las tareas quedan con prioridad Sin definir")
    ap.add_argument("--hoy", help="Fecha de hoy AAAA-MM-DD (por defecto, la del sistema)")
    ap.add_argument("--inicio", help="Primer día del cierre (por defecto, el primer día hábil después del corte)")
    ap.add_argument("--cierre", help="Fecha de cierre (por defecto, 25 días calendario después del inicio, en día hábil)")
    ap.add_argument("--semanas", help="Duración del cierre en semanas, de 1 a 12, contadas desde el inicio (por defecto 4); no se combina con --cierre")
    ap.add_argument("--festivos-extra", help="Fechas adicionales no hábiles, separadas por coma")
    ap.add_argument("--quitar-festivos", help="Fechas que la ley marca festivas pero que la empresa trabaja, separadas por coma")
    ap.add_argument("--avance", help="Tablero anterior del que se toma el avance (por defecto, el Excel que ya esté en la carpeta de la empresa)")
    ap.add_argument("--sin-avance", action="store_true", help="No tomar el avance de un tablero anterior")
    ap.add_argument("--reglas", help="Archivo de reglas distinto de reglas_tablero.json")
    ap.add_argument("--ajustado", action="store_true", help="Usar la columna «Saldo final ajustado» del balance")
    ap.add_argument("--salida-excel", help="Ruta del Excel (por defecto, en la carpeta de la empresa)")
    ap.add_argument("--salida-html", help="Ruta del dashboard HTML (por defecto, en la carpeta de la empresa)")
    ap.add_argument("--json", action="store_true", help="Salida en JSON")
    a = ap.parse_args(argv)
    try:
        return _ejecutar(a)
    except (ValueError, E.EstadoError) as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    for _flujo in (sys.stdout, sys.stderr):  # en Windows la consola usa cp1252 y un «→» o un «−» detendría el script; python -I ignora PYTHONUTF8
        _flujo.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
