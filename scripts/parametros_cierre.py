# -*- coding: utf-8 -*-
"""Parámetros que comparten los módulos del cierre de una empresa, cada uno con su fuente.

El P1 calcula la materialidad y los demás módulos la necesitan para clasificar sus hallazgos (Alta, Media, Baja). Este script la guarda
en la carpeta de la empresa (parametros_cierre.json) junto con la fecha de corte, el grupo NIIF, la UVT y la tarifa de renta, y siempre
dice de dónde salió cada valor. Nada se inventa: lo que nadie ha registrado queda PENDIENTE, y solo la fecha de corte, el grupo NIIF y
el redondeo tienen un defecto del método, que se declara como tal.

Uso:
  python parametros_cierre.py <carpeta_empresa> --set materialidad=1500000 --set base_materialidad="resultado antes de impuestos, 5 %"
                              --fuente "PT-P1" [--modulo P1]
  python parametros_cierre.py <carpeta_empresa> --mostrar [--anio 2026] [--json]
  python parametros_cierre.py <carpeta_empresa> --quitar uvt

Los valores van sin formato (1500000, no 1.500.000). Las fechas se dan como AAAA-MM-DD o DD/MM/AAAA. La tarifa se da como fracción
(0.35) o con el signo de porcentaje (35%).
Códigos de salida: 0 bien; 2 error de uso o de datos (no se cambió nada).
"""
import argparse
import datetime as dt
import json
import os
import re
import sys
import tempfile
from pathlib import Path

ARCHIVO = "parametros_cierre.json"
RAYA = chr(0x2014)  # la raya larga no se entrega en ningún texto: se cambia por un guion
RE_NUMERO = re.compile(r"\d+(\.\d+)?")
RE_ENTERO = re.compile(r"\d+")
RE_FECHA_ISO = re.compile(r"(\d{4})-(\d{2})-(\d{2})")
RE_FECHA_DMA = re.compile(r"(\d{1,2})/(\d{1,2})/(\d{4})")
DEF_METODO = "DEFECTO DEL MÉTODO"


class ParametroError(Exception):
    """Error de uso o de datos: el mensaje es para el contador, dice qué pasó y qué hacer."""


def sin_raya(s):
    return s.replace(RAYA, "-") if isinstance(s, str) else s


# ------------------------------------------------------------------ validación de cada parámetro
def _numero(texto):
    return float(texto) if "." in texto else int(texto)


def _positivo(nombre, texto):
    if not RE_NUMERO.fullmatch(texto) or _numero(texto) <= 0:
        raise ParametroError(f"{nombre}: '{texto}' no es un número positivo. Escríbalo sin separadores de miles ni símbolos (ejemplo: 1500000).")
    return _numero(texto)


def _entero_en(nombre, texto, minimo, maximo=None):
    if not RE_ENTERO.fullmatch(texto) or int(texto) < minimo or (maximo is not None and int(texto) > maximo):
        rango = f"entre {minimo} y {maximo}" if maximo is not None else f"mayor o igual a {minimo}"
        raise ParametroError(f"{nombre}: '{texto}' no es un número entero {rango}.")
    return int(texto)


def _texto(nombre, texto):
    if not texto:
        raise ParametroError(f"{nombre}: el texto no puede ir vacío.")
    return sin_raya(texto)


def _fecha(nombre, texto):
    m = RE_FECHA_ISO.fullmatch(texto)
    partes = (int(m[1]), int(m[2]), int(m[3])) if m else None
    if partes is None:
        m = RE_FECHA_DMA.fullmatch(texto)
        partes = (int(m[3]), int(m[2]), int(m[1])) if m else None
    try:
        if partes is None:
            raise ValueError
        return dt.date(*partes).isoformat()
    except ValueError:
        raise ParametroError(f"{nombre}: '{texto}' no es una fecha válida. Use AAAA-MM-DD o DD/MM/AAAA.") from None


def _grupo(nombre, texto):
    if texto not in ("1", "2", "3"):
        raise ParametroError(f"{nombre}: '{texto}' no es un grupo NIIF. Use 1, 2 o 3.")
    return texto


def _tarifa(nombre, texto):
    por_ciento = texto.endswith("%")
    base = texto[:-1] if por_ciento else texto
    valor = None
    if RE_NUMERO.fullmatch(base):
        valor = round(float(base) / 100, 6) if por_ciento else float(base)
    if valor is None or not 0 < valor <= 1:
        raise ParametroError(f"{nombre}: '{texto}' no es una tarifa válida. Escríbala como fracción mayor que 0 y hasta 1 (0.35) o como porcentaje (35%).")
    return valor


# nombre: (descripción, validador). La descripción es lo que ve el contador y lo que lee el agente.
CATALOGO = {
    "materialidad": ("Materialidad adoptada en el P1, en pesos. Con ella se prioriza todo el cierre (Alta, Media, Baja).", _positivo),
    "base_materialidad": ("Base y porcentaje con los que el P1 calculó la materialidad (resultado antes de impuestos, ingresos o activo).", _texto),
    "corte": ("Fecha de corte del cierre (AAAA-MM-DD).", _fecha),
    "grupo_niif": ("Grupo NIIF de la empresa: 1, 2 o 3.", _grupo),
    "uvt": ("Valor de la UVT del año gravable, en pesos [POR VERIFICAR] contra la resolución de la DIAN del año.", _positivo),
    "tarifa_renta": ("Tarifa del impuesto de renta como fracción (0.35 es 35 %) [POR VERIFICAR] contra el art. 240 E.T. vigente para el año.", _tarifa),
    "redondeo": ("Redondeo de las cifras fiscales, en pesos (P11 y P12).", lambda n, t: _entero_en(n, t, 1)),
    "inicio_cierre": ("Fecha en que empieza el cierre (AAAA-MM-DD).", _fecha),
    "semanas_cierre": ("Semanas disponibles para el cierre (de 1 a 12).", lambda n, t: _entero_en(n, t, 1, 12)),
}


def _validar(pares):
    desconocidos = [n for n in pares if n not in CATALOGO]
    if desconocidos:
        raise ParametroError(f"Parámetro desconocido: {', '.join(desconocidos)}. Los que existen son: {', '.join(CATALOGO)}.")
    return {n: CATALOGO[n][1](n, str(v).strip()) for n, v in pares.items()}


# ------------------------------------------------------------------ lectura y escritura
def _carpeta(carpeta):
    carpeta = Path(carpeta)
    if not carpeta.is_dir():
        raise ParametroError(f"No existe la carpeta de la empresa: {carpeta}")
    return carpeta


def _cargar(carpeta):
    ruta = _carpeta(carpeta) / ARCHIVO
    if not ruta.is_file():
        return {}
    try:
        datos = json.loads(ruta.read_text(encoding="utf-8"))
    except (OSError, ValueError) as e:
        raise ParametroError(f"{ARCHIVO} no se puede leer como JSON ({e}). No se modificó nada; corríjalo o bórrelo y vuelva a registrar los parámetros.") from None
    guardados = datos.get("parametros") if isinstance(datos, dict) else None
    if not isinstance(guardados, dict) or not all(isinstance(e, dict) and "valor" in e for e in guardados.values()):
        raise ParametroError(f"{ARCHIVO} tiene una estructura que no reconozco (se esperaba la llave parametros). No se modificó nada.")
    return guardados


def _escribir(carpeta, guardados):
    destino = Path(carpeta) / ARCHIVO
    texto = sin_raya(json.dumps({"parametros": guardados}, ensure_ascii=False, indent=1))
    fd, tmp = tempfile.mkstemp(prefix=".parametros_", suffix=".tmp", dir=str(carpeta))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(texto)
        os.replace(tmp, destino)
    except BaseException:
        Path(tmp).unlink(missing_ok=True)
        raise


def leer(carpeta):
    """Solo lo que alguien registró: {nombre: {valor, fuente, modulo, fecha}}."""
    return _cargar(carpeta)


def registrar(carpeta, pares, fuente, modulo=None, ahora=None):
    """Registra todos los pares o ninguno. Cada valor se valida y la fuente es obligatoria."""
    fuente = (fuente or "").strip()
    if not fuente:
        raise ParametroError("Falta la fuente del parámetro (de qué documento, papel o decisión sale el valor). Sin fuente no se registra.")
    guardados = _cargar(carpeta)
    valores = _validar(pares)
    ahora = ahora or dt.datetime.now().isoformat(timespec="seconds")
    for nombre, valor in valores.items():
        guardados[nombre] = {"valor": valor, "fuente": sin_raya(fuente), "modulo": modulo, "fecha": ahora}
    _escribir(carpeta, guardados)
    return {n: guardados[n] for n in valores}


def quitar(carpeta, nombres):
    guardados = _cargar(carpeta)
    ausentes = [n for n in nombres if n not in guardados]
    if ausentes:
        raise ParametroError(f"No estaba registrado: {', '.join(ausentes)}. No se quitó nada.")
    for n in nombres:
        del guardados[n]
    _escribir(carpeta, guardados)


def vigentes(carpeta, anio_probable=None):
    """Todos los parámetros del catálogo: lo registrado, o el defecto del método, o PENDIENTE."""
    guardados = _cargar(carpeta)
    defectos = {"grupo_niif": ("2", DEF_METODO + " (NIIF para las Pymes, Grupo 2); confirmar con la ficha de la empresa"),
                "redondeo": (1000, DEF_METODO + " (cifras fiscales al millar, P11 y P12)")}
    if anio_probable:
        defectos["corte"] = (f"{int(anio_probable)}-12-31", DEF_METODO + " (31/12 del año que se infiere de los archivos); confirmar")
    resultado = {}
    for nombre, (descripcion, _) in CATALOGO.items():
        if nombre in guardados:
            g = guardados[nombre]
            resultado[nombre] = {"valor": g["valor"], "fuente": g.get("fuente") or "PENDIENTE", "registrado": True,
                                 "modulo": g.get("modulo"), "fecha": g.get("fecha"), "descripcion": descripcion}
        else:
            valor, fuente = defectos.get(nombre, (None, "PENDIENTE"))
            resultado[nombre] = {"valor": valor, "fuente": fuente, "registrado": False, "modulo": None, "fecha": None, "descripcion": descripcion}
    return resultado


# ------------------------------------------------------------------ línea de comandos
def _texto_vigentes(v):
    filas = [f"{n} | {'PENDIENTE' if e['valor'] is None else e['valor']} | {e['fuente']}" for n, e in v.items()]
    return "Parámetros del cierre (nombre | valor | fuente)\n" + "\n".join(filas)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Parámetros compartidos del cierre de una empresa, con su fuente.")
    ap.add_argument("carpeta", help="Carpeta de la empresa dentro de _Cierre_Salidas (la que tiene estado.json)")
    ap.add_argument("--set", dest="fijar", action="append", default=[], metavar="NOMBRE=VALOR", help="Registra un parámetro (se puede repetir)")
    ap.add_argument("--fuente", help="De dónde sale el valor (obligatoria con --set)")
    ap.add_argument("--modulo", help="Módulo que registra el valor (P1, etc.)")
    ap.add_argument("--quitar", action="append", default=[], metavar="NOMBRE", help="Quita un parámetro registrado (se puede repetir)")
    ap.add_argument("--mostrar", action="store_true", help="Muestra los parámetros vigentes")
    ap.add_argument("--anio", type=int, help="Año probable, para el defecto de la fecha de corte")
    ap.add_argument("--json", action="store_true", help="Salida en JSON")
    a = ap.parse_args(argv)
    try:
        if a.fijar:
            pares = {}
            for item in a.fijar:
                nombre, igual, valor = item.partition("=")
                if not igual or not nombre.strip():
                    raise ParametroError(f"'{item}' no tiene la forma nombre=valor.")
                pares[nombre.strip()] = valor
            hechos = registrar(a.carpeta, pares, fuente=a.fuente, modulo=a.modulo)
            print(sin_raya("\n".join(f"{n} = {e['valor']} (fuente: {e['fuente']})" for n, e in hechos.items())))
        elif a.quitar:
            quitar(a.carpeta, a.quitar)
            print("Quitado: " + ", ".join(a.quitar))
        elif a.mostrar:
            v = vigentes(a.carpeta, anio_probable=a.anio)
            print(sin_raya(json.dumps(v, ensure_ascii=False, indent=1) if a.json else _texto_vigentes(v)))
        else:
            raise ParametroError("Indique qué hacer: --set NOMBRE=VALOR con --fuente, --quitar NOMBRE o --mostrar.")
    except ParametroError as e:
        print(sin_raya(str(e)), file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    for _flujo in (sys.stdout, sys.stderr):  # en Windows la consola usa cp1252 y un «→» o un «−» detendría el script; python -I ignora PYTHONUTF8
        _flujo.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
