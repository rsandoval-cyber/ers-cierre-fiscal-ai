# -*- coding: utf-8 -*-
"""Recepcion y clasificacion de la informacion (agente 00).

Lee una carpeta TAL COMO ESTE, sin tocar los originales, e identifica:
  - que archivos hay y de que tipo son (balance, cartera, nomina, politicas, etc.),
  - a que empresa pertenece cada uno (por NIT, razon social o carpeta),
  - que modulos del cierre ya tienen insumos (LISTO / PARCIAL / SIN_INSUMOS),
  - que falta, que esta duplicado y que no se pudo clasificar.

Escribe SOLO dentro de <carpeta>/_Cierre_Salidas (o donde indique --salida):
  _recepcion/inventario.json, _recepcion/Inventario_Recepcion.xlsx,
  <NIT>_<empresa>/FICHA_EMPRESA.md, ESTADO_EMPRESA.md y estado.json.

La ficha de cada empresa (FICHA_EMPRESA.md) la completan despues el agente de recepcion y el contador. Por eso, al volver a correr:
  - si no existe, se crea;
  - si existe y trae las secciones 4 (documentos asignados) y 5 (decisiones del contador), cada una una sola vez y en ese orden,
    solo se reemplaza la seccion 4 y solo si cambio; todo lo demas queda como estaba;
  - si existe y no se reconoce (otra estructura, titulos repetidos o desordenados, o no se puede leer como texto UTF-8), no se toca:
    la ficha nueva queda al lado como FICHA_EMPRESA.nueva.md y se agrega un aviso.

Uso:
  python recepcion.py <carpeta> [--salida DIR] [--json]

Codigos de salida: 0 sin alertas; 1 hay alertas por revisar; 2 error (carpeta invalida).
No inventa nada: lo que no consta en los documentos queda PENDIENTE.
"""
import argparse
import csv
import datetime as dt
import hashlib
import json
import re
import shutil
import subprocess
import sys
import unicodedata
import zipfile
from collections import Counter, defaultdict
from itertools import islice
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
MODULOS_JSON = RAIZ / "modulos.json"
CARPETA_SALIDAS = "_Cierre_Salidas"
IGNORAR_DIRS = {"_cierre_salidas", "__pycache__", ".git", "$recycle.bin", "__macosx", ".svn"}
IGNORAR_NOMBRES = {"thumbs.db", "desktop.ini", "ehthumbs.db"}
EXT_TABULAR = {".xlsx", ".xlsm", ".xls", ".csv", ".tsv"}
EXT_DOC = {".docx", ".pdf", ".txt", ".md"}
UMBRAL = 6
GENERADOS = {"matriz_hallazgos"}  # los produce el pipeline (consolidar_matriz.py), no el usuario
MESES = {"enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6, "julio": 7, "agosto": 8,
         "septiembre": 9, "setiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12}
MESES_ABR = {"ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6, "jul": 7, "ago": 8, "sep": 9, "oct": 10, "nov": 11, "dic": 12}


# ------------------------------------------------------------------ utilidades
def norm(s):
    """Minusculas, sin tildes y con espacios colapsados."""
    s = unicodedata.normalize("NFKD", str(s if s is not None else "")).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", s.lower()).strip()


def sin_raya(s):
    """El usuario pidio no usar la raya larga en lo que se le entrega."""
    return s.replace("\u2014", "-") if isinstance(s, str) else s


def slug(s, largo=40):
    s = re.sub(r"[^a-z0-9]+", "-", norm(s)).strip("-")
    return s[:largo].strip("-") or "sin-nombre"


def sha1_de(ruta):
    h = hashlib.sha1()
    with open(ruta, "rb") as f:
        for bloque in iter(lambda: f.read(1 << 20), b""):
            h.update(bloque)
    return h.hexdigest()


# ------------------------------------------------------------------ NIT
_PESOS = (3, 7, 13, 17, 19, 23, 29, 37, 41, 43, 47, 53, 59, 67, 71)
_RE_NIT_ETIQ = re.compile(r"\bn\.?\s?i\.?\s?t\.?\s*(?:no\.?|n[°º]|#)?\s*[:\-]?\s*(\d{1,3}(?:\.\d{3}){1,3}|\d{8,10})(?:\s*-\s*(\d))?(?!\d)", re.I)
_RE_NIT_PUNTOS = re.compile(r"(?<![\d.])(\d{3}\.\d{3}\.\d{3})\s*-\s*(\d)(?!\d)")
_RE_NIT_NOMBRE = re.compile(r"(?<!\d)([89]\d{8})(?:\s*-\s*(\d))?(?!\d)")


def dv_nit(nit):
    """Digito de verificacion del NIT colombiano (modulo 11, pesos DIAN)."""
    digitos = re.sub(r"\D", "", str(nit))
    s = sum(int(d) * _PESOS[i] for i, d in enumerate(reversed(digitos)))
    r = s % 11
    return r if r < 2 else 11 - r


def extraer_nits(texto):
    """Devuelve [(nit, dv|None, etiquetado)]. Un numero suelto sin la etiqueta NIT ni DV no cuenta."""
    vistos, salida = set(), []
    for m in _RE_NIT_ETIQ.finditer(texto or ""):
        nit = m.group(1).replace(".", "")
        if nit not in vistos:
            vistos.add(nit)
            salida.append((nit, m.group(2), True))
    for m in _RE_NIT_PUNTOS.finditer(texto or ""):
        nit = m.group(1).replace(".", "")
        if nit not in vistos:
            vistos.add(nit)
            salida.append((nit, m.group(2), False))
    return salida


def nit_de_nombre(nombre):
    m = _RE_NIT_NOMBRE.search(nombre or "")
    return (m.group(1), m.group(2)) if m else None


# ------------------------------------------------------------------ razon social
_SUFIJO = re.compile(r"(s\.?\s?a\.?\s?s\.?|s\.?\s?a\.?|ltda\.?|limitada|s\.?\s?en\s?c\.?|e\.?\s?u\.?|sas)\s*$", re.I)


def razones_en(lineas):
    salida = []
    for l in lineas:
        l = str(l or "").strip()
        if not l or len(l) > 140:
            continue
        cand = l.split(":")[-1].strip() if ":" in l else l
        if len(cand) < 6 or not _SUFIJO.search(cand):
            continue
        letras = [c for c in cand if c.isalpha()]
        mayus = sum(1 for c in letras if c.isupper())
        if letras and (mayus >= 0.5 * len(letras) or (cand[0].isupper() and len(cand.split()) <= 8)):
            salida.append(cand)
    return salida


def clave_razon(r):
    k = re.sub(r"[^a-z0-9 ]", " ", norm(r))
    k = re.sub(r"\b(s a s|sas|s a|sa|ltda|limitada|s en c|e u)\b", " ", k)
    return re.sub(r"\s+", " ", k).strip()


# ------------------------------------------------------------------ lectura de huellas
def _celda(v):
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.date().isoformat() if isinstance(v, dt.datetime) else v.isoformat()
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def _huella_xlsx(ruta, h, max_filas=40, max_cols=40, max_hojas=15):
    import openpyxl
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        h["hojas"] = list(wb.sheetnames)
        for nombre in h["hojas"][:max_hojas]:
            ws = wb[nombre]
            h["filas"][nombre] = [[_celda(c) for c in fila[:max_cols]]
                                  for fila in islice(ws.iter_rows(values_only=True), max_filas)]
    finally:
        wb.close()


def _huella_xls(ruta, h, max_filas=40):
    import xlrd
    libro = xlrd.open_workbook(str(ruta), on_demand=True)
    h["hojas"] = list(libro.sheet_names())
    for i, nombre in enumerate(h["hojas"][:15]):
        hoja = libro.sheet_by_index(i)
        h["filas"][nombre] = [[_celda(c) for c in hoja.row_values(r)[:40]] for r in range(min(hoja.nrows, max_filas))]


def _leer_texto(ruta, limite=60000):
    for enc in ("utf-8-sig", "latin-1"):
        try:
            with open(ruta, "r", encoding=enc) as f:
                return f.read(limite)
        except UnicodeDecodeError:
            continue
    return ""


def _huella_csv(ruta, h, max_filas=40):
    texto = _leer_texto(ruta, 200000)
    primera = texto.splitlines()[0] if texto else ""
    delim = max(";,\t|", key=lambda d: primera.count(d))
    filas = list(islice(csv.reader(texto.splitlines(), delimiter=delim), max_filas))
    h["hojas"] = ["csv"]
    h["filas"]["csv"] = [[_celda(c) for c in f[:40]] for f in filas]


def _huella_docx(ruta, h):
    import docx
    d = docx.Document(str(ruta))
    partes = [p.text for p in d.paragraphs[:300]]
    for t in d.tables[:8]:
        for fila in t.rows[:40]:
            partes.append(" | ".join(c.text for c in fila.cells))
    h["texto"] = "\n".join(partes)


class SinLectorDePdf(Exception):
    """Este equipo no tiene con qué leer un PDF: ni pdftotext ni pypdf."""


def _texto_pdf(ruta, paginas=3):
    hay_lector = False
    try:
        r = subprocess.run(["pdftotext", "-l", str(paginas), "-layout", str(ruta), "-"],
                           capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=45)
        hay_lector = True
        if r.returncode == 0 and r.stdout.strip():
            return r.stdout
    except subprocess.TimeoutExpired:
        hay_lector = True  # existe, pero tardó demasiado con este archivo
    except OSError:
        pass  # pdftotext no está instalado
    try:
        import pypdf
    except ImportError:
        if hay_lector:
            return ""
        raise SinLectorDePdf() from None
    try:
        lector = pypdf.PdfReader(str(ruta))
        return "\n".join((p.extract_text() or "") for p in lector.pages[:paginas])
    except Exception:
        return ""


def leer_huella(ruta):
    ext = ruta.suffix.lower()
    h = {"hojas": [], "filas": {}, "texto": "", "legible": True, "error": None}
    try:
        if ext in (".xlsx", ".xlsm"):
            _huella_xlsx(ruta, h)
        elif ext == ".xls":
            _huella_xls(ruta, h)
        elif ext in (".csv", ".tsv"):
            _huella_csv(ruta, h)
        elif ext in (".txt", ".md"):
            h["texto"] = _leer_texto(ruta)
        elif ext == ".docx":
            _huella_docx(ruta, h)
        elif ext == ".pdf":
            try:
                h["texto"] = _texto_pdf(ruta)
            except SinLectorDePdf:
                h["legible"], h["error"] = False, ("este equipo no tiene lector de PDF: instale pypdf (python -m pip install pypdf) o pdftotext "
                                                   "y repita la recepción")
            else:
                if not h["texto"].strip():
                    h["error"] = "PDF sin texto extraible (posible imagen escaneada)"
        else:
            h["legible"], h["error"] = False, f"formato {ext or 'sin extension'} no soportado para lectura"
    except Exception as e:  # archivo protegido, corrupto o libreria ausente
        h["legible"], h["error"] = False, f"{type(e).__name__}: {e}"[:200]
    return h


def _celdas_planas(h, max_filas=30):
    for filas in h["filas"].values():
        for fila in filas[:max_filas]:
            for c in fila:
                if c:
                    yield c


def _lineas_titulo(h, max_filas=12, max_hojas=3):
    lineas = []
    for nombre in list(h["filas"])[:max_hojas]:
        for fila in h["filas"][nombre][:max_filas]:
            lineas.extend(c for c in fila if c)
    lineas.extend((h["texto"] or "")[:4000].splitlines())
    return lineas


# ------------------------------------------------------------------ reglas de clasificacion
# Cada regla: (ambito, patron, peso). Ambitos: n=nombre del archivo, k=carpeta, c=contenido, f=rasgo calculado.
# Los patrones se aplican sobre texto normalizado (minusculas, sin tildes).
_EDADES = r"\b(1 ?- ?30|31 ?- ?60|61 ?- ?90|91 ?- ?180|181 ?- ?360|mas de 360|> ?360)\b"
REGLAS = {
    "balance_prueba_terceros": [("c", r"codigo (de )?cuenta", 3), ("c", r"saldo inicial", 3), ("c", r"debito", 2), ("c", r"credito", 2),
                                ("c", r"saldo final", 3), ("c", r"tercero", 2), ("c", r"balance de prueba", 4),
                                ("n", r"balance", 4), ("n", r"terceros", 2), ("n", r"prueba", 2),
                                ("c", r"saldo final ajustado", -8), ("n", r"ajustad", -8)],
    "balance_ajustado": [("c", r"saldo final ajustado", 6), ("c", r"ajuste", 3), ("c", r"\borigen\b", 4), ("n", r"ajustad", 8),
                         ("c", r"codigo cuenta", 2), ("c", r"saldo final", 2)],
    "estado_resultados_mensual": [("f", "meses6", 8), ("c", r"estado de resultados|perdidas y ganancias|p ?& ?g", 4),
                                  ("n", r"estado de resultados|\ber\b|resultados", 4), ("n", r"mensual", 2)],
    "estados_financieros": [("c", r"estado de situacion financiera|balance general", 6), ("c", r"estado de resultados", 3),
                            ("c", r"flujos? de efectivo|cambios en el patrimonio", 3),
                            ("n", r"estados? financieros?|eeff|situacion financiera", 7)],
    "cartera_edades": [("c", r"cartera", 4), ("c", r"edades?|vencid|dias de mora|\bmora\b", 3), ("c", _EDADES, 4), ("c", r"cliente", 2),
                       ("n", r"cartera", 6), ("n", r"cxc|cuentas por cobrar|clientes", 3), ("n", r"edades", 3)],
    "cxp_proveedores": [("c", r"proveedor", 3), ("c", r"cuentas por pagar|\bcxp\b", 4), ("c", _EDADES, 2),
                        ("n", r"proveedor|cxp|cuentas por pagar", 6)],
    "directorio_terceros": [("c", r"correo|e-?mail", 3), ("c", r"\bnit\b|identificacion", 2), ("c", r"telefono|direccion|contacto", 2),
                            ("n", r"directorio|contactos|terceros", 5)],
    "notas_credito_posteriores": [("n", r"notas? credito", 6), ("c", r"notas? credito", 4), ("c", r"posterior", 2)],
    "respuestas_circularizacion": [("n", r"respuesta|circulariz|confirmacion", 6), ("c", r"circulariz|saldo confirmado|respuesta del tercero|confirm", 4)],
    "pagos_cobros_posteriores": [("n", r"recibos? de caja|comprobantes? de egreso|pagos posteriores|cobros posteriores", 6),
                                 ("c", r"recibo de caja|comprobante de egreso", 4)],
    "inventario_valorizado": [("c", r"inventario", 3), ("c", r"referencia|\bsku\b|codigo (de )?(producto|articulo|item)", 3),
                              ("c", r"costo (unitario|promedio)|valor (unitario|total)|existencias?|cantidad", 3), ("c", r"bodega", 2),
                              ("n", r"inventario", 6), ("n", r"existencias|kardex", 4)],
    "nomina_acumulado_empleado": [("c", r"empleado|trabajador|colaborador", 3), ("c", r"salario|sueldo|devengado", 3), ("c", r"acumulado", 3),
                                  ("n", r"nomina", 4), ("n", r"acumulad", 4)],
    "nomina_libro": [("c", r"libro de nomina|nomina", 3), ("c", r"deduccion|salud|pension|fondo de solidaridad", 3),
                     ("c", r"neto a pagar|\bneto\b", 3), ("c", r"aux(ilio)? (de )?transporte", 2),
                     ("n", r"libro (de )?nomina", 6), ("n", r"nomina", 3)],
    "nomina_consolidado_prestaciones": [("c", r"cesantias", 4), ("c", r"intereses (sobre|a) (las )?cesantias", 4), ("c", r"\bprima\b", 3),
                                        ("c", r"vacaciones", 3), ("n", r"prestaciones|consolidado", 5)],
    "registro_ppye": [("c", r"activo fijo|propiedad(es)?,? planta|ppye|\bppe\b", 4), ("c", r"vida util", 4), ("c", r"depreciacion", 3),
                      ("c", r"fecha (de )?(adquisicion|compra|activacion)", 3), ("c", r"valor residual", 3),
                      ("n", r"activos? fijos?|ppye|propiedad", 6)],
    "relacion_procesos": [("c", r"proceso|demanda|litigio|reclamacion|contingencia", 3), ("c", r"pretension|cuantia", 3),
                          ("c", r"probabilidad", 3), ("c", r"abogado|apoderado", 2), ("n", r"procesos?|litigios?|contingencias?|reclamaciones", 6)],
    "hechos_posteriores_relacion": [("c", r"hechos? posteriores?", 6), ("c", r"eventos? posteriores?", 4), ("n", r"hechos? posteriores?", 7)],
    "matriz_hallazgos": [("c", r"id_hallazgo", 8), ("c", r"matriz de hallazgos|matriz_hallazgos", 6), ("n", r"matriz", 4), ("n", r"hallazgos", 4)],
    "libro_bancos": [("c", r"libro de bancos|auxiliar (de )?bancos", 5), ("c", r"cheque|consignacion|comprobante|egreso", 3),
                     ("c", r"banco", 2), ("n", r"libro (de )?bancos?|auxiliar (de )?bancos?", 7)],
    "extracto_bancario": [("c", r"extracto", 5), ("c", r"descripcion|detalle|oficina|referencia", 2), ("n", r"extracto", 7)],
    # FE base: se expande a emitidos y/o recibidos con _analizar_fe
    "fe_emitidos": [("c", r"cufe|cude", 9), ("c", r"nit emisor", 3), ("c", r"nit (receptor|adquirente)", 3), ("c", r"prefijo", 1),
                    ("c", r"folio", 1), ("c", r"\biva\b", 1), ("c", r"\bgrupo\b", 1)],
    "fe_riesgo_fiscal": [("c", r"riesgo fiscal", 6), ("c", r"cotejo", 3), ("c", r"hallazgo", 2), ("n", r"riesgo fiscal|cotejo", 6)],
    "fe_hoja_trabajo_iva": [("c", r"iva generado|iva descontable|descontable", 4), ("c", r"hoja de trabajo", 4),
                            ("n", r"hoja de trabajo|trabajo iva|papel de trabajo iva", 6)],
    "declaracion_iva_300": [("c", r"formulario 300|declaracion del impuesto (sobre las ventas|a las ventas)", 6), ("c", r"casilla", 2),
                            ("c", r"impuesto generado|iva descontable", 2), ("n", r"\b300\b|\biva\b", 4)],
    "declaracion_retefuente": [("c", r"formulario 350|retencion(es)? en la fuente", 5), ("n", r"\b350\b|retefuente|retencion", 5)],
    "declaracion_renta": [("c", r"formulario 110|declaracion de renta|impuesto sobre la renta", 5), ("n", r"\b110\b|renta", 5)],
    "declaracion_ica": [("c", r"industria y comercio|\bica\b", 5), ("n", r"\bica\b", 5)],
    "exogena": [("c", r"informacion exogena|formato 10(01|05|07|08|09)|medios magneticos", 6),
                ("n", r"exogena|medios magneticos|\b10(01|05|07|08|09)\b", 6)],
    "auxiliar_contable": [("c", r"auxiliar|libro auxiliar", 3), ("c", r"comprobante", 2), ("c", r"tercero", 2), ("c", r"debito", 1),
                          ("c", r"credito", 1), ("c", r"documento", 1), ("n", r"auxiliar|mayor", 5)],
    "auxiliar_caja_general": [("c", r"caja general|110505", 5), ("c", r"auxiliar", 2), ("n", r"caja general|\bcaja\b", 5)],
    "comprobantes_detallados": [("c", r"comprobante", 3), ("c", r"detalle|detallado", 2), ("n", r"comprobantes?|soportes?", 5)],
    # Politicas (solo documentos de texto que mencionen "politica")
    "politica_cxc_deterioro": [("c", r"cuentas por cobrar|deudores comerciales|cartera", 3), ("c", r"deterioro", 5),
                               ("n", r"deterioro|cartera|cuentas por cobrar", 4)],
    "politica_inventarios": [("c", r"inventarios?", 4), ("c", r"valor neto realizable|costo promedio|\bpeps\b", 3), ("n", r"inventarios?", 4)],
    "politica_beneficios_empleados": [("c", r"beneficios? a (los )?empleados|prestaciones sociales|cesantias", 5), ("n", r"beneficios|empleados|nomina", 4)],
    "politica_ppye": [("c", r"propiedades?,? planta y equipo|ppye|vida util", 5), ("n", r"ppye|propiedad|planta", 4)],
    "politica_provisiones": [("c", r"provisiones|pasivos contingentes|contingencias", 5), ("n", r"provision|contingen", 4)],
    "politica_hechos_posteriores": [("c", r"hechos? posteriores|negocio en marcha", 6), ("n", r"hechos|negocio en marcha", 4)],
    "politica_ingresos": [("c", r"reconocimiento de ingresos|ingresos de actividades ordinarias|politica de ingresos", 5), ("n", r"ingresos", 4)],
    "politica_efectivo_bancos": [("c", r"efectivo y equivalentes|conciliacion bancaria", 5), ("n", r"efectivo|bancos", 4)],
    "politica_cxp": [("c", r"cuentas por pagar|acreedores comerciales", 5), ("n", r"cuentas por pagar|proveedores", 4)],
    "politica_partes_relacionadas": [("c", r"partes relacionadas", 6), ("n", r"partes relacionadas", 4)],
    "manual_politicas": [("n", r"manual", 3), ("n", r"politicas", 3)],
    # Documentos de la empresa
    "ficha_empresa": [("c", r"ficha (de la )?empresa|ficha tecnica|ficha tributaria", 6), ("c", r"razon social", 2), ("c", r"representante legal", 2),
                      ("c", r"revisor fiscal", 2), ("c", r"grupo (1|2|3)\b", 3), ("c", r"fecha (prevista )?de autorizacion", 4), ("n", r"ficha", 6)],
    "certificado_existencia": [("c", r"certificado de existencia y representacion legal", 10), ("c", r"camara de comercio", 3),
                               ("n", r"certificado|existencia|camara", 5)],
    "rut": [("c", r"registro unico tributario|\brut\b", 8), ("c", r"responsabilidades|actividad economica", 2), ("n", r"\brut\b", 7)],
    "acta_asamblea": [("c", r"acta (n[o°.]? ?\d+ )?de (la )?(asamblea|junta)", 6), ("c", r"orden del dia", 3), ("c", r"quorum", 3),
                      ("n", r"acta", 5), ("n", r"asamblea", 3)],
}
TIPOS_POLITICA = [t for t in REGLAS if t.startswith("politica_")]
SOLO_DOC = set(TIPOS_POLITICA) | {"manual_politicas", "certificado_existencia", "rut", "acta_asamblea"}
SOLO_TABULAR = {"balance_prueba_terceros", "balance_ajustado", "estado_resultados_mensual", "cartera_edades", "cxp_proveedores",
                "inventario_valorizado", "nomina_acumulado_empleado", "nomina_libro", "nomina_consolidado_prestaciones",
                "registro_ppye", "libro_bancos", "extracto_bancario", "fe_emitidos", "fe_riesgo_fiscal", "fe_hoja_trabajo_iva",
                "auxiliar_contable", "auxiliar_caja_general", "comprobantes_detallados", "directorio_terceros"}


def _rasgos(h):
    meses = set()
    for c in _celdas_planas(h):
        n = norm(c)
        for nombre, num in MESES.items():
            if n == nombre or n.startswith(nombre + " ") or n.startswith(nombre + "-"):
                meses.add(num)
        if n[:3] in MESES_ABR and (len(n) == 3 or not n[3:4].isalpha()):
            meses.add(MESES_ABR[n[:3]])
    return {"meses6": len(meses) >= 6}


def puntuar(nombre, carpeta, h, kind):
    nombre_n = norm(re.sub(r"[_\-.]+", " ", Path(nombre).stem))
    carpeta_n = norm(re.sub(r"[_\-.]+", " ", carpeta))
    partes = list(h["hojas"]) + list(_celdas_planas(h)) + [(h["texto"] or "")[:30000]]
    contenido = norm(" ".join(partes))
    feats = _rasgos(h)
    puntos = {}
    for tipo, reglas in REGLAS.items():
        if (tipo in SOLO_DOC and kind != "doc") or (tipo in SOLO_TABULAR and kind != "tabular"):
            continue
        if tipo in TIPOS_POLITICA and "polit" not in contenido and "polit" not in nombre_n:
            continue
        s = 0
        for ambito, patron, peso in reglas:
            if ambito == "f":
                s += peso if feats.get(patron) else 0
                continue
            texto = {"n": nombre_n, "k": carpeta_n, "c": contenido}[ambito]
            if re.search(patron, texto):
                s += peso
        if tipo == "manual_politicas":
            s = s if s >= 6 else 0
        puntos[tipo] = s
    return puntos, contenido


def decidir(puntos, nombre):
    """Devuelve (tipo, tipos, confianza, candidatos)."""
    ranking = sorted(((t, s) for t, s in puntos.items() if s > 0), key=lambda x: -x[1])
    candidatos = [(t, s) for t, s in ranking[:3]]
    topicos = [t for t in TIPOS_POLITICA if puntos.get(t, 0) >= UMBRAL]
    if len(topicos) >= 3 or (len(topicos) >= 2 and re.search(r"manual", norm(nombre))):
        return "manual_politicas", ["manual_politicas"] + topicos, "alta" if len(topicos) >= 3 else "media", candidatos
    if not ranking or ranking[0][1] < UMBRAL:
        return "desconocido", ["desconocido"], "ninguna", candidatos
    s1 = ranking[0][1]
    s2 = ranking[1][1] if len(ranking) > 1 else 0
    margen = s1 - s2
    conf = "alta" if (s1 >= 12 and margen >= 5) else "media" if (s1 >= 8 and margen >= 3) else "baja"
    return ranking[0][0], [ranking[0][0]], conf, candidatos


# ------------------------------------------------------------------ facturacion electronica (DIAN)
def _nit_limpio(v):
    v = str(v or "").strip()
    v = v.split("-")[0] if re.match(r"^\d[\d.]*-\d$", v) else v
    d = re.sub(r"\D", "", v)
    return d if 7 <= len(d) <= 11 else ""


def _fecha_a_periodo(v):
    v = str(v or "").strip()
    m = re.match(r"^(20\d\d)[-/](\d{1,2})", v) or None
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}"
    m = re.match(r"^(\d{1,2})[-/](\d{1,2})[-/](20\d\d)", v)
    return f"{m.group(3)}-{int(m.group(2)):02d}" if m else None


def _filas_completas(ruta, max_filas=6000):
    ext = ruta.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
        try:
            for nombre in wb.sheetnames[:6]:
                yield nombre, [[_celda(c) for c in f] for f in islice(wb[nombre].iter_rows(values_only=True), max_filas)]
        finally:
            wb.close()
    elif ext in (".csv", ".tsv"):
        texto = _leer_texto(ruta, 2_000_000)
        primera = texto.splitlines()[0] if texto else ""
        delim = max(";,\t|", key=lambda d: primera.count(d))
        yield "csv", [[_celda(c) for c in f] for f in islice(csv.reader(texto.splitlines(), delimiter=delim), max_filas)]


def analizar_fe(ruta):
    """Lee el reporte de facturacion electronica: grupos, NIT de la empresa, meses y nombres."""
    info = {"grupos": Counter(), "nits": Counter(), "emisor": Counter(), "receptor": Counter(), "nombres": defaultdict(Counter),
            "meses": set(), "filas": 0}
    for _, filas in _filas_completas(ruta):
        cab = next((i for i, f in enumerate(filas[:30]) if any(re.search(r"cufe|cude", norm(c)) for c in f)), None)
        if cab is None:
            continue
        idx = {}
        for j, c in enumerate(filas[cab]):
            n = norm(c)
            if re.match(r"^grupo", n):
                idx["grupo"] = j
            elif re.search(r"nit.*emisor|emisor.*nit", n):
                idx["nit_e"] = j
            elif re.search(r"nit.*(receptor|adquirente)|(receptor|adquirente).*nit", n):
                idx["nit_r"] = j
            elif re.search(r"(nombre|razon).*emisor|emisor.*(nombre|razon)", n):
                idx["nom_e"] = j
            elif re.search(r"(nombre|razon).*(receptor|adquirente)|(receptor|adquirente).*(nombre|razon)", n):
                idx["nom_r"] = j
            elif re.search(r"fecha.*(emision|documento|factura)|^fecha$", n) and "fecha" not in idx:
                idx["fecha"] = j
        for f in filas[cab + 1:]:
            if not any(f):
                continue
            info["filas"] += 1
            g = norm(f[idx["grupo"]]).split(" ")[0] if "grupo" in idx and idx["grupo"] < len(f) else ""
            ne = _nit_limpio(f[idx["nit_e"]]) if "nit_e" in idx and idx["nit_e"] < len(f) else ""
            nr = _nit_limpio(f[idx["nit_r"]]) if "nit_r" in idx and idx["nit_r"] < len(f) else ""
            if ne:
                info["emisor"][ne] += 1
            if nr:
                info["receptor"][nr] += 1
            if g.startswith("emit"):
                info["grupos"]["emitido"] += 1
                if ne:
                    info["nits"][ne] += 1
            elif g.startswith("recib"):
                info["grupos"]["recibido"] += 1
                if nr:
                    info["nits"][nr] += 1
            else:
                for n in (ne, nr):
                    if n:
                        info["nits"][n] += 1
            for col_n, col_nom, nit in (("nom_e", "nom_e", ne), ("nom_r", "nom_r", nr)):
                if nit and col_nom in idx and idx[col_nom] < len(f) and f[idx[col_nom]]:
                    info["nombres"][nit][f[idx[col_nom]]] += 1
            if "fecha" in idx and idx["fecha"] < len(f):
                p = _fecha_a_periodo(f[idx["fecha"]])
                if p:
                    info["meses"].add(p)
        break
    return info


def tipos_fe(info, nombre):
    n = norm(nombre)
    tipos = []
    if info["grupos"].get("emitido"):
        tipos.append("fe_emitidos")
    if info["grupos"].get("recibido"):
        tipos.append("fe_recibidos")
    if tipos:
        return tipos, True
    if "emitid" in n:
        return ["fe_emitidos"], True
    if "recibid" in n:
        return ["fe_recibidos"], True
    total = info["filas"] or 1
    if info["emisor"] and info["emisor"].most_common(1)[0][1] / total >= 0.8:
        return ["fe_emitidos"], True
    if info["receptor"] and info["receptor"].most_common(1)[0][1] / total >= 0.8:
        return ["fe_recibidos"], True
    return ["fe_emitidos", "fe_recibidos"], False


# ------------------------------------------------------------------ periodo y año
def detectar_anio(texto):
    anios = Counter(int(a) for a in re.findall(r"(?<!\d)(20\d\d)(?!\d)", texto or ""))
    return max(anios, key=lambda a: (anios[a], a)) if anios else None


def detectar_periodo(texto, anio_defecto=None):
    """Mes unico mencionado en el texto como AAAA-MM; None si no hay mes o hay varios."""
    n = norm(texto)
    meses = {num for nombre, num in MESES.items() if re.search(rf"\b{nombre}\b", n)}
    meses |= {num for abr, num in MESES_ABR.items() if re.search(rf"\b{abr}\b", n) and abr not in ("may",)}
    if len(meses) != 1:
        return None
    anio = detectar_anio(texto) or anio_defecto
    return f"{anio}-{meses.pop():02d}" if anio else None


# ------------------------------------------------------------------ inventario
def _ignorar(p, rel):
    if any(parte.lower() in IGNORAR_DIRS for parte in rel.parts[:-1]):
        return True
    n = p.name
    return n.startswith("~$") or n.startswith(".") or n.lower() in IGNORAR_NOMBRES or n.lower().endswith((".tmp", ".lnk"))


def _extraer_zips(archivos_zip, destino):
    """Extrae cada zip a destino/<n>_<nombre>/ (fuera de la carpeta de originales). Devuelve [(ruta, zip_origen)]."""
    salida = []
    for i, (zpath, rel) in enumerate(archivos_zip, 1):
        base = destino / f"{i:02d}_{slug(zpath.stem)}"
        try:
            with zipfile.ZipFile(zpath) as z:
                total = sum(m.file_size for m in z.infolist())
                if total > 1_500_000_000 or len(z.infolist()) > 5000:
                    continue
                for m in z.infolist():
                    if m.is_dir():
                        continue
                    objetivo = (base / m.filename).resolve()
                    if base.resolve() not in objetivo.parents:  # proteccion contra rutas maliciosas
                        continue
                    objetivo.parent.mkdir(parents=True, exist_ok=True)
                    with z.open(m) as fin, open(objetivo, "wb") as fout:
                        shutil.copyfileobj(fin, fout)
                    salida.append((objetivo, rel))
        except (zipfile.BadZipFile, OSError):
            continue
    return salida


def inventariar(carpeta, salida_extraidos=None):
    carpeta = Path(carpeta).resolve()
    extraidos = Path(salida_extraidos) if salida_extraidos else carpeta / CARPETA_SALIDAS / "_recepcion" / "_extraidos"
    inv = {"carpeta": str(carpeta), "generado": dt.datetime.now().isoformat(timespec="seconds"),
           "archivos": [], "ignorados": [], "empresas": [], "duplicados": [], "sin_clasificar": [],
           "alertas": [], "modulos": {}}
    candidatos, zips = [], []
    for p in sorted(carpeta.rglob("*")):
        if not p.is_file():
            continue
        rel = p.relative_to(carpeta)
        if _ignorar(p, rel):
            if not any(parte.lower() in IGNORAR_DIRS for parte in rel.parts[:-1]):
                inv["ignorados"].append(str(rel))
            continue
        (zips if p.suffix.lower() == ".zip" else candidatos).append((p, rel, None))
    if zips:
        for ruta, zip_rel in _extraer_zips([(z[0], z[1]) for z in zips], extraidos):
            candidatos.append((ruta, Path(ruta.relative_to(extraidos)), str(zip_rel)))
        for z in zips:
            inv["ignorados"].append(f"{z[1]} (comprimido, contenido extraido aparte)")

    for n, (p, rel, origen_zip) in enumerate(candidatos, 1):
        ext = p.suffix.lower()
        kind = "tabular" if ext in EXT_TABULAR else "doc" if ext in EXT_DOC else "otro"
        h = leer_huella(p)
        carpeta_rel = str(rel.parent) if str(rel.parent) != "." else ""
        puntos, contenido = puntuar(p.name, carpeta_rel, h, kind)
        tipo, tipos, conf, cands = decidir(puntos, p.name)
        a = {"id": f"F{n:03d}", "nombre": p.name, "ruta_rel": str(rel), "ruta_abs": str(p), "ext": ext, "bytes": p.stat().st_size,
             "sha1": sha1_de(p), "hojas": h["hojas"], "tipo": tipo, "tipos": tipos, "confianza": conf,
             "candidatos": cands, "legible": h["legible"], "error": h["error"], "origen_zip": origen_zip,
             "notas": [], "empresa_nit": None, "asignacion": None, "periodo": None, "anio": None, "periodos_datos": []}
        info_fe = None
        if tipo == "fe_emitidos" and kind == "tabular":
            info_fe = analizar_fe(p)
            a["tipos"], seguro = tipos_fe(info_fe, p.name)
            a["tipo"] = a["tipos"][0]
            a["periodos_datos"] = sorted(info_fe["meses"])
            if not seguro:
                a["confianza"] = "baja"
                a["notas"].append("No se pudo determinar si el reporte es de facturas emitidas o recibidas; se asumen ambos, confirmar")
        a["_ident"] = _identificar(a, h, info_fe)
        a["anio"] = detectar_anio(" ".join(_lineas_titulo(h)) + " " + p.name)
        a["periodo"] = detectar_periodo(p.name + " " + " ".join(_lineas_titulo(h, max_filas=8)), a["anio"])
        inv["archivos"].append(a)

    _asignar_empresas(inv)
    _duplicados(inv)
    _alertas(inv)
    inv["por_id"] = {a["id"]: a for a in inv["archivos"]}
    _disponibilidad(inv)
    for a in inv["archivos"]:
        a.pop("_ident", None)
    return inv


def _identificar(a, h, info_fe):
    """NIT(s) y razon(es) que el propio archivo declara."""
    ident = {"nit": None, "dv": None, "fuente_nit": None, "razones": []}
    if info_fe and info_fe["nits"]:
        nit = info_fe["nits"].most_common(1)[0][0]
        ident.update(nit=nit, fuente_nit="reporte de facturacion (NIT mas frecuente)")
        nombre = info_fe["nombres"].get(nit)
        if nombre:
            ident["razones"].append(nombre.most_common(1)[0][0])
        return ident
    lineas = _lineas_titulo(h)
    for nit, dv, etiq in extraer_nits("\n".join(lineas)):
        ident.update(nit=nit, dv=dv, fuente_nit="titulo o encabezado del documento")
        break
    ident["razones"] = razones_en(lineas)
    if not ident["nit"]:
        nn = nit_de_nombre(a["nombre"])
        if nn:
            ident.update(nit=nn[0], dv=nn[1], fuente_nit="nombre del archivo")
    return ident


def _asignar_empresas(inv):
    empresas = {}  # clave -> dict

    def get(clave, nit, razon):
        e = empresas.setdefault(clave, {"clave": clave, "nit": nit, "dvs": Counter(), "razones": Counter(), "archivos": [], "fuentes": {}})
        return e

    # 1) por NIT declarado
    for a in inv["archivos"]:
        i = a["_ident"]
        if i["nit"]:
            e = get(i["nit"], i["nit"], None)
            if i["dv"]:
                e["dvs"][i["dv"]] += 1
            for r in i["razones"][:1]:
                e["razones"][r] += 1
            e["fuentes"].setdefault("nit", a["nombre"])
            a["empresa_nit"], a["asignacion"] = i["nit"], "nit" if i["fuente_nit"] != "nombre del archivo" else "nit_en_nombre"
            e["archivos"].append(a["id"])
    por_razon = {clave_razon(r): e for e in empresas.values() for r in e["razones"]}
    # 2) por razon social conocida
    for a in inv["archivos"]:
        if a["empresa_nit"]:
            continue
        for r in a["_ident"]["razones"]:
            e = por_razon.get(clave_razon(r))
            if e:
                a["empresa_nit"], a["asignacion"] = e["nit"], "razon_social"
                e["archivos"].append(a["id"])
                break
    # 3) razon social sin NIT: empresa nueva solo si ningun NIT la cubre
    for a in inv["archivos"]:
        if a["empresa_nit"] or not a["_ident"]["razones"]:
            continue
        r = a["_ident"]["razones"][0]
        k = "SINNIT:" + clave_razon(r)
        e = get(k, None, r)
        e["razones"][r] += 1
        a["empresa_nit"], a["asignacion"] = k, "razon_social_sin_nit"
        e["archivos"].append(a["id"])
    # 4) por carpeta (la subcarpeta mas profunda con una sola empresa) y 5) unica empresa
    for a in inv["archivos"]:
        if a["empresa_nit"]:
            continue
        partes = Path(a["ruta_rel"]).parent.parts
        for k in range(len(partes), 0, -1):
            prefijo = partes[:k]
            vecinas = {b["empresa_nit"] for b in inv["archivos"]
                       if b["empresa_nit"] and Path(b["ruta_rel"]).parent.parts[:k] == prefijo}
            if len(vecinas) == 1:
                a["empresa_nit"], a["asignacion"] = vecinas.pop(), "por_carpeta"
                empresas[a["empresa_nit"]]["archivos"].append(a["id"])
                break
    if len(empresas) == 1:
        (unica,) = empresas.values()
        for a in inv["archivos"]:
            if not a["empresa_nit"]:
                a["empresa_nit"], a["asignacion"] = unica["clave"], "supuesta_unica_empresa"
                unica["archivos"].append(a["id"])
    # registros finales
    for clave, e in empresas.items():
        nit = e["nit"]
        razon = e["razones"].most_common(1)[0][0] if e["razones"] else None
        dv = e["dvs"].most_common(1)[0][0] if e["dvs"] else None
        archivos = [a for a in inv["archivos"] if a["empresa_nit"] == clave]
        anio = Counter(a["anio"] for a in archivos if a["anio"])
        inv["empresas"].append({
            "id": clave, "nit": nit, "dv": dv, "dv_calculado": str(dv_nit(nit)) if nit else None,
            "dv_ok": (str(dv_nit(nit)) == dv) if (nit and dv) else None,
            "razon_social": razon, "fuente": e["fuentes"].get("nit"),
            "slug": f"{nit}_{slug(razon or 'sin-razon-social')}" if nit else f"SIN-NIT_{slug(razon or clave)}",
            "archivos": [a["id"] for a in archivos], "anio_probable": anio.most_common(1)[0][0] if anio else None})
    inv["empresas"].sort(key=lambda e: e["slug"])


def _duplicados(inv):
    por_hash = defaultdict(list)
    for a in inv["archivos"]:
        por_hash[a["sha1"]].append(a["id"])
    inv["duplicados"] = [ids for ids in por_hash.values() if len(ids) > 1]


def _alertas(inv):
    def alerta(nivel, codigo, mensaje, archivo=None, empresa=None):
        inv["alertas"].append({"nivel": nivel, "codigo": codigo, "mensaje": mensaje, "archivo": archivo, "empresa": empresa})

    for a in inv["archivos"]:
        if a["tipo"] == "desconocido":
            motivo = a["error"] or "sin pistas suficientes en el nombre ni en el contenido"
            inv["sin_clasificar"].append({"id": a["id"], "ruta_rel": a["ruta_rel"], "motivo": motivo, "candidatos": a["candidatos"]})
            alerta("ALERTA", "FORMATO_NO_SOPORTADO" if not a["legible"] else "SIN_CLASIFICAR",
                   f"{a['ruta_rel']}: {motivo}. Indique de que documento se trata o conviertalo a Excel/Word/PDF con texto.", a["id"])
        elif a["confianza"] == "baja":
            inv["sin_clasificar"].append({"id": a["id"], "ruta_rel": a["ruta_rel"], "motivo": "clasificacion de baja confianza", "candidatos": a["candidatos"]})
            alerta("ALERTA", "CONFIANZA_BAJA", f"{a['ruta_rel']}: se clasifico como {a['tipo']} pero con baja confianza; revisar.", a["id"])
            if not a["legible"]:  # la causa real (por ejemplo, no hay lector de PDF) no se pierde detrás de la baja confianza
                alerta("ALERTA", "LECTURA_FALLIDA", f"{a['ruta_rel']}: {a['error']}", a["id"])
        elif not a["legible"]:
            alerta("ALERTA", "LECTURA_FALLIDA", f"{a['ruta_rel']}: {a['error']}", a["id"])
        if not a["empresa_nit"]:
            alerta("ALERTA", "SIN_EMPRESA", f"{a['ruta_rel']}: no se pudo asignar a una empresa (ni NIT, ni razon social, ni carpeta).", a["id"])
        elif a["asignacion"] == "supuesta_unica_empresa":
            alerta("INFO", "EMPRESA_SUPUESTA", f"{a['ruta_rel']}: sin NIT ni razon social; se asigna a la unica empresa detectada.", a["id"])
    for ids in inv["duplicados"]:
        nombres = [next(a["ruta_rel"] for a in inv["archivos"] if a["id"] == i) for i in ids]
        alerta("INFO", "DUPLICADO", "Contenido identico en: " + "; ".join(nombres), ids[0])
    for e in inv["empresas"]:
        if e["dv_ok"] is False:
            alerta("ALERTA", "DV_INCOHERENTE", f"NIT {e['nit']}: el digito de verificacion declarado ({e['dv']}) no coincide con el calculado ({e['dv_calculado']}).", None, e["id"])


# ------------------------------------------------------------------ disponibilidad por modulo
def cargar_modulos():
    return json.loads(MODULOS_JSON.read_text(encoding="utf-8"))["modulos"]


def _satisfecho(grupo, disponibles):
    return any(t in disponibles or t in GENERADOS for t in grupo)


def _periodos_bancos(archivos_emp):
    libros, extractos = defaultdict(int), defaultdict(int)
    sin_periodo = []
    for a in archivos_emp:
        if a["tipo"] not in ("libro_bancos", "extracto_bancario"):
            continue
        if not a["periodo"]:
            sin_periodo.append(a["ruta_rel"])
            continue
        (libros if a["tipo"] == "libro_bancos" else extractos)[a["periodo"]] += 1
    periodos = sorted(set(libros) | set(extractos))
    return ([{"periodo": p, "libros": libros[p], "extractos": extractos[p], "completo": libros[p] > 0 and extractos[p] > 0}
             for p in periodos], sin_periodo)


def _disponibilidad(inv):
    modulos = [m for m in cargar_modulos() if m["id"] != "REC"]
    for e in inv["empresas"]:
        archivos = [inv["por_id"][i] for i in e["archivos"]]
        disp = {t for a in archivos for t in a["tipos"]}
        estado = {}
        for m in modulos:
            fr = [" | ".join(g) for g in m["requiere"] if not _satisfecho(g, disp)]
            fm = [" | ".join(g) for g in m["minimo"] if not _satisfecho(g, disp)]
            if m["id"] == "REV":
                ins = "LISTO"
            else:
                ins = "LISTO" if not fr else "PARCIAL" if not fm else "SIN_INSUMOS"
            estado[m["id"]] = {"insumos": ins, "faltan_requeridos": fr, "faltan_minimos": fm}
        per, sin_per = _periodos_bancos(archivos)
        estado["BANCOS"]["periodos"] = per
        if sin_per:
            estado["BANCOS"]["sin_periodo"] = sin_per
            inv["alertas"].append({"nivel": "ALERTA", "codigo": "BANCOS_SIN_PERIODO", "empresa": e["id"], "archivo": None,
                                   "mensaje": "No se identifico el mes de: " + "; ".join(sin_per)})
        for p in per:
            if not p["completo"]:
                falta = "extracto bancario" if p["libros"] and not p["extractos"] else "libro de bancos"
                inv["alertas"].append({"nivel": "ALERTA", "codigo": "BANCOS_INCOMPLETO", "empresa": e["id"], "archivo": None,
                                       "mensaje": f"Periodo {p['periodo']}: falta el {falta} para conciliar."})
        fe = sorted({m for a in archivos if "fe_emitidos" in a["tipos"] or "fe_recibidos" in a["tipos"] for m in a["periodos_datos"]})
        estado["P12"]["periodos_en_datos"] = fe
        inv["modulos"][e["id"]] = estado


# ------------------------------------------------------------------ salidas
ESTADOS_INICIALES = "PENDIENTE"
ESTADOS_MODULO = ("PENDIENTE", "EN_CURSO", "COMPLETADO", "PARCIAL", "BLOQUEADO", "NO_APLICA")
CAMPOS_DE_LA_RECEPCION = ("insumos", "faltan_requeridos", "faltan_minimos", "periodos", "periodos_en_datos")  # estos se recalculan siempre
TERMINADOS = ("COMPLETADO", "PARCIAL")
ULTIMO = "REV"  # la revisión independiente se apoya en todos los demás módulos


def leer_estado_previo(ruta):
    """El estado.json de una corrida anterior. Devuelve (estado o None, aviso o None). Si no se puede leer se respalda, nunca se pierde."""
    ruta = Path(ruta)
    if not ruta.is_file():
        return None, None
    try:
        previo = json.loads(ruta.read_text(encoding="utf-8"))
        if not isinstance(previo, dict) or not isinstance(previo.get("modulos"), dict):
            raise ValueError("estructura")
    except (OSError, ValueError):
        respaldo, n = ruta.with_name(ruta.name + ".ilegible"), 2
        while respaldo.exists():
            respaldo, n = ruta.with_name(f"{ruta.name}.ilegible.{n}"), n + 1
        ruta.replace(respaldo)
        return None, f"El estado.json de {ruta.parent.name} estaba ilegible; se guardó como {respaldo.name} y se creó uno nuevo."
    return previo, None


def propagar_reejecucion(modulos, registro, ahora, origen_extra=()):
    """Marca para reejecutar a los módulos terminados que se apoyaron en uno que hay que repetir (o que recién puede correr).

    Quién usa a quién lo dice el registro, igual que en el orden de ejecución: depende_de siempre; usa_si_existe solo si el usado es de una
    ola anterior; el revisor independiente usa a todos los que no son bajo demanda. Los módulos bajo demanda no se marcan: los pide el
    contador. La cadena sigue hasta que no haya más. No cambia ningún estado: solo agrega la marca y una nota.
    """
    reg = {m["id"]: m for m in registro if m["id"] in modulos}
    orden = {mid: i for i, mid in enumerate(reg)}

    def usa(m, d):
        if d == m["id"]:
            return False
        if m["id"] == ULTIMO:
            return reg[d]["modo"] != "bajo_demanda"
        return d in m["depende_de"] or (d in m["usa_si_existe"] and reg[d]["onda"] < m["onda"])

    cambio = True
    while cambio:
        cambio = False
        origenes = {mid for mid, e in modulos.items() if mid in reg and (e.get("reejecutar") or mid in origen_extra)}
        for mid, m in reg.items():
            e = modulos[mid]
            if e.get("reejecutar") or e.get("estado") not in TERMINADOS or m["modo"] == "bajo_demanda":
                continue
            causas = sorted((d for d in origenes if usa(m, d)), key=orden.get)
            if causas:
                nota = str(e.get("notas") or "")
                e["reejecutar"] = True
                e["notas"] = (nota + " " if nota else "") + f"Cambió {', '.join(causas)} el {ahora[:10]} y este módulo se apoyaba en él: conviene reejecutarlo."
                cambio = True


def fusionar_estado(previo, nuevo, ahora):
    """Pone sobre el estado recién calculado el avance de la corrida anterior, para que volver a correr la recepción no borre lo hecho.

    Los insumos se recalculan siempre con lo que hay ahora. Un módulo terminado cuyos insumos cambiaron queda marcado para reejecutar;
    uno bloqueado que ya tiene insumos vuelve a pendiente; uno que quedó en curso por una corrida interrumpida vuelve a pendiente.
    Además, los terminados que se apoyaron en un módulo marcado (o recién desbloqueado) también quedan marcados (propagar_reejecucion).
    """
    desbloqueados = set()
    for mid, n in nuevo["modulos"].items():
        p = previo["modulos"].get(mid)
        if not isinstance(p, dict) or p.get("estado") not in ESTADOS_MODULO:
            continue
        n.update({k: v for k, v in p.items() if k not in CAMPOS_DE_LA_RECEPCION})
        cambio = any(p.get(k) != n.get(k) for k in ("insumos", "faltan_requeridos", "faltan_minimos"))
        nota = str(p.get("notas") or "")
        if p["estado"] == "BLOQUEADO" and n["insumos"] != "SIN_INSUMOS":
            n["estado"], n["notas"] = "PENDIENTE", f"Desbloqueado: llegaron insumos nuevos (antes: {nota or 'sin nota'})."
            desbloqueados.add(mid)
        elif p["estado"] == "EN_CURSO":
            n["estado"], n["notas"] = "PENDIENTE", "La corrida anterior no terminó; se reinicia." + (f" Nota anterior: {nota}" if nota else "")
        elif p["estado"] in ("COMPLETADO", "PARCIAL") and cambio and not n.get("reejecutar"):
            n["reejecutar"] = True
            n["notas"] = (nota + " " if nota else "") + f"Los insumos cambiaron el {ahora[:10]}: conviene reejecutar el módulo."
    propagar_reejecucion(nuevo["modulos"], cargar_modulos(), ahora, desbloqueados)
    return nuevo


def render_estado_md(emp, estado, nombres_modulos):
    filas = ["| Módulo | Qué es | Insumos | Estado | Faltan para completar | Entregables |", "|---|---|---|---|---|---|"]
    for mid, d in estado["modulos"].items():
        faltan = ", ".join(d.get("faltan_requeridos") or []) or "nada"
        marca = " (REEJECUTAR: llegaron insumos nuevos)" if d.get("reejecutar") else ""
        filas.append(f"| {mid} | {nombres_modulos.get(mid, '')} | {d['insumos']} | {d['estado']}{marca} | {faltan} | {', '.join(d.get('entregables') or []) or 'ninguno aún'} |")
    return sin_raya("\n".join([
        f"# ESTADO DEL CIERRE: {emp.get('razon_social') or 'RAZÓN SOCIAL PENDIENTE'} (NIT {emp.get('nit') or 'PENDIENTE'})",
        "", f"Actualizado: {estado['actualizado']}", "",
        "Insumos: LISTO = tiene todo lo que el módulo usa; PARCIAL = puede correr con lo mínimo y declarará lo que falte; "
        "SIN_INSUMOS = falta lo mínimo, el módulo no corre.", "",
        *filas, "",
        "Preparado con asistencia de inteligencia artificial. Requiere revisión y aprobación del Contador Público.", ""]))


SECCION_DOCUMENTOS = "## 4. Documentos asignados a esta empresa"
SECCION_DECISIONES = "## 5. Decisiones del contador"


def _inicio_de_seccion(texto, titulo):
    """Posición del título (línea completa) en el texto; None si no está o si aparece más de una vez."""
    hallados = list(re.finditer(rf"^{re.escape(titulo)}[ \t]*$", texto, re.MULTILINE))
    return hallados[0].start() if len(hallados) == 1 else None


def actualizar_ficha(existente, generada):
    """La ficha que ya existe con la sección de documentos (la 4) de la recién generada.
    El resto lo completan el agente de recepción y el contador, y no se toca. None si la ficha existente no trae las secciones 4 y 5
    de la recepción, cada una una sola vez y en ese orden: entonces no se sabe qué se puede reemplazar sin pisar lo escrito."""
    ini, fin = _inicio_de_seccion(existente, SECCION_DOCUMENTOS), _inicio_de_seccion(existente, SECCION_DECISIONES)
    if ini is None or fin is None or ini > fin:
        return None
    return existente[:ini] + generada[generada.index(SECCION_DOCUMENTOS):generada.index(SECCION_DECISIONES)] + existente[fin:]


def render_ficha_md(emp, archivos_emp, inv):
    nit_txt = f"{emp['nit']}-{emp['dv']}" if emp.get("nit") and emp.get("dv") else (emp.get("nit") or "PENDIENTE")
    dv_txt = ("coherente con el NIT" if emp["dv_ok"] else f"INCOHERENTE (declarado {emp['dv']}, calculado {emp['dv_calculado']})") \
        if emp.get("dv_ok") is not None else (f"calculado {emp['dv_calculado']}, no declarado en los documentos" if emp.get("dv_calculado") else "PENDIENTE")
    fuente = emp.get("fuente") or "PENDIENTE"
    por_tipo = defaultdict(list)
    for a in archivos_emp:
        for t in a["tipos"]:
            por_tipo[t].append(a["ruta_rel"])
    anio = emp.get("anio_probable")
    lineas = [
        f"# FICHA DE LA EMPRESA: {emp.get('razon_social') or 'PENDIENTE'}",
        "",
        "Generada por la recepción. Contiene solo lo que consta en los documentos; todo lo demás queda PENDIENTE.",
        "El agente 00 la completa leyendo certificado de existencia, RUT, ficha y encabezados; el contador puede corregirla.",
        "Un parámetro con fuente `DEFECTO DEL MÉTODO` aplica solo mientras no haya un documento que diga otra cosa, y se declara en la hoja Lectura de cada papel.",
        "",
        "## 1. Identificación",
        "| Campo | Valor | Fuente |", "|---|---|---|",
        f"| Razón social | {emp.get('razon_social') or 'PENDIENTE'} | {fuente if emp.get('razon_social') else 'PENDIENTE'} |",
        f"| NIT | {nit_txt} | {fuente} |",
        f"| Dígito de verificación | {dv_txt} | cálculo módulo 11 |",
        "| Representante legal | PENDIENTE | |", "| Contador público (T.P.) | PENDIENTE | |", "| Revisor fiscal | PENDIENTE | |",
        "| Actividad económica (CIIU) | PENDIENTE | |", "| Sector | PENDIENTE | |", "| Municipio de domicilio (ICA) | PENDIENTE | |",
        "",
        "## 2. Marco contable y tributario",
        "| Parámetro | Valor | Fuente |", "|---|---|---|",
        "| Marco contable | NIIF para las Pymes, Grupo 2 | DEFECTO DEL MÉTODO (confirmar con la ficha de la empresa) |",
        f"| Fecha de corte | 31/12/{anio if anio else 'PENDIENTE'} | DEFECTO DEL MÉTODO; el año sale de los títulos y nombres de los archivos, confirmar |",
        f"| Comparativo | {anio - 1 if anio else 'PENDIENTE'} | DEFECTO DEL MÉTODO |",
        "| Régimen tributario | PENDIENTE | |", "| Periodicidad del IVA | PENDIENTE | RUT o declaración presentada |",
        "| Fecha prevista de autorización de los estados financieros | PENDIENTE | ficha de la empresa |",
        "",
        "## 3. Parámetros del cierre",
        "| Parámetro | Valor | Fuente |", "|---|---|---|",
        "| Materialidad | 5% del resultado antes de impuestos (excluye renta); piso/techo con ingresos y activo según P1 | DEFECTO DEL MÉTODO; la calcula P1 |",
        "| UVT del año | PENDIENTE | [POR VERIFICAR] resolución de la DIAN del año |",
        "| Tarifa del impuesto de renta | PENDIENTE | [POR VERIFICAR] art. 240 E.T. vigente para el año |",
        "| Redondeo de cifras fiscales | $1.000 | DEFECTO DEL MÉTODO (P11 y P12) |",
        "",
        SECCION_DOCUMENTOS,
        "(La recepción actualiza esta sección cada vez que se corre; el resto de la ficha no lo toca.)",
        "",
        "| Tipo | Archivos |", "|---|---|",
    ]
    for t in sorted(por_tipo):
        lineas.append(f"| {t} | {'; '.join(sorted(por_tipo[t]))} |")
    if not por_tipo:
        lineas.append("| (ninguno) | |")
    lineas += ["", SECCION_DECISIONES, "(Se llenan durante el trabajo: aprobaciones, criterios y excepciones. Nada se da por aprobado sin quedar aquí.)", "",
               "| Fecha | Decisión | Módulo | Quién decide |", "|---|---|---|---|", "| | | | |", "",
               "Preparado con asistencia de inteligencia artificial. Requiere revisión y aprobación del Contador Público.", ""]
    return sin_raya("\n".join(lineas))


def _hoja(wb, nombre, encabezado, filas, anchos=None):
    from openpyxl.styles import Font, PatternFill
    ws = wb.create_sheet(nombre)
    ws.append(encabezado)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
    for f in filas:
        ws.append([sin_raya(v) if isinstance(v, str) else v for v in f])
    for i, enc in enumerate(encabezado):
        largo = max([len(str(enc))] + [len(str(f[i])) for f in filas if i < len(f)] or [10])
        ws.column_dimensions[chr(65 + i) if i < 26 else "A"].width = min(max(12, largo + 2), 70)
    ws.freeze_panes = "A2"
    return ws


def _escribir_ficha(carpeta, generada):
    """Deja la ficha de la empresa al día sin pisar lo que el agente o el contador escribieron en ella.
    Si no existe, la crea. Si existe, solo cambia su sección de documentos (y solo si cambió). Si no se puede reconocer su estructura,
    o no se puede leer como texto, no la toca: deja la generada como FICHA_EMPRESA.nueva.md y devuelve el aviso."""
    ruta = Path(carpeta) / "FICHA_EMPRESA.md"
    if not ruta.exists():
        ruta.write_text(generada, encoding="utf-8")
        return None
    try:
        actual = ruta.read_text(encoding="utf-8")
    except (OSError, UnicodeDecodeError):
        actual = None
    texto = None if actual is None else actualizar_ficha(actual, generada)
    if texto is None:
        (Path(carpeta) / "FICHA_EMPRESA.nueva.md").write_text(generada, encoding="utf-8")
        return (f"La ficha de {Path(carpeta).name} ya existe y no tiene la estructura de la recepción (secciones 4 y 5) o no se pudo leer; no se tocó. "
                "La ficha nueva quedó como FICHA_EMPRESA.nueva.md: compárela y pase a la actual lo que falte.")
    if texto != actual:
        ruta.write_text(texto, encoding="utf-8")
    return None


def escribir_salidas(inv, salida):
    import openpyxl
    salida = Path(salida)
    rec = salida / "_recepcion"
    rec.mkdir(parents=True, exist_ok=True)
    sin_derivados = {k: v for k, v in inv.items() if k != "por_id"}
    (rec / "inventario.json").write_text(sin_raya(json.dumps(sin_derivados, ensure_ascii=False, indent=1, default=str)), encoding="utf-8")
    nombres_mod = {m["id"]: m["nombre"] for m in cargar_modulos()}
    por_id = inv["por_id"] if "por_id" in inv else {a["id"]: a for a in inv["archivos"]}
    nombre_emp = {e["id"]: (e["razon_social"] or "") for e in inv["empresas"]}

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    resumen = [["Carpeta analizada", inv["carpeta"]], ["Generado", inv["generado"]], ["Archivos inventariados", len(inv["archivos"])],
               ["Archivos ignorados (ruido)", len(inv["ignorados"])], ["Empresas detectadas", len(inv["empresas"])],
               ["Sin clasificar o con baja confianza", len(inv["sin_clasificar"])], ["Grupos de duplicados", len(inv["duplicados"])],
               ["Alertas (nivel ALERTA)", sum(1 for a in inv["alertas"] if a["nivel"] == "ALERTA")],
               ["Nota", "La recepción no modifica los originales. Todo lo generado está en la carpeta _Cierre_Salidas."]]
    _hoja(wb, "Resumen", ["Concepto", "Valor"], resumen)
    _hoja(wb, "Archivos", ["ID", "Ruta", "Tipo", "Todos los tipos", "Confianza", "NIT empresa", "Empresa", "Asignación", "Período", "Año", "Bytes", "Notas"],
          [[a["id"], a["ruta_rel"], a["tipo"], ", ".join(a["tipos"]), a["confianza"], a["empresa_nit"] or "", nombre_emp.get(a["empresa_nit"], ""),
            a["asignacion"] or "", a["periodo"] or "", a["anio"] or "", a["bytes"], "; ".join(a["notas"])] for a in inv["archivos"]])
    _hoja(wb, "Sin_clasificar", ["ID", "Ruta", "Motivo", "Candidatos (tipo:puntos)"],
          [[s["id"], s["ruta_rel"], s["motivo"], ", ".join(f"{t}:{p}" for t, p in s["candidatos"])] for s in inv["sin_clasificar"]])
    _hoja(wb, "Duplicados", ["Grupo", "ID", "Ruta"],
          [[g + 1, i, por_id[i]["ruta_rel"]] for g, ids in enumerate(inv["duplicados"]) for i in ids])
    _hoja(wb, "Alertas", ["Nivel", "Código", "Mensaje", "Archivo", "Empresa"],
          [[a["nivel"], a["codigo"], a["mensaje"], a["archivo"] or "", a["empresa"] or ""] for a in inv["alertas"]])
    _hoja(wb, "Empresas", ["NIT", "DV declarado", "DV calculado", "DV coherente", "Razón social", "Año probable", "Archivos", "Carpeta de salidas"],
          [[e["nit"] or "", e["dv"] or "", e["dv_calculado"] or "", {True: "sí", False: "NO", None: "n/d"}[e["dv_ok"]],
            e["razon_social"] or "", e["anio_probable"] or "", len(e["archivos"]), e["slug"]] for e in inv["empresas"]])
    filas_mod = []
    for e in inv["empresas"]:
        for mid, d in inv["modulos"][e["id"]].items():
            filas_mod.append([e["nit"] or e["id"], e["razon_social"] or "", mid, nombres_mod.get(mid, ""), d["insumos"],
                              "; ".join(d["faltan_requeridos"]), "; ".join(d["faltan_minimos"])])
    _hoja(wb, "Modulos", ["NIT", "Empresa", "Módulo", "Nombre", "Insumos", "Falta (completo)", "Falta (mínimo)"], filas_mod)
    wb.save(rec / "Inventario_Recepcion.xlsx")

    rutas = {"inventario": str(rec / "inventario.json"), "excel": str(rec / "Inventario_Recepcion.xlsx"), "empresas": {}, "avisos": []}
    ahora = dt.datetime.now().isoformat(timespec="seconds")
    for e in inv["empresas"]:
        d = salida / e["slug"]
        d.mkdir(parents=True, exist_ok=True)
        estado = {"empresa": {k: e[k] for k in ("id", "nit", "razon_social", "slug")}, "actualizado": ahora, "modulos": {}}
        dv = e["dv"] if e["dv"] not in (None, "") else e["dv_calculado"]
        estado["empresa"]["dv"] = None if dv in (None, "") else str(dv)
        for mid, v in inv["modulos"][e["id"]].items():
            estado["modulos"][mid] = {"insumos": v["insumos"], "estado": ESTADOS_INICIALES, "faltan_requeridos": v["faltan_requeridos"],
                                      "faltan_minimos": v["faltan_minimos"], "entregables": [], "hallazgos": 0, "notas": ""}
            for extra in ("periodos", "periodos_en_datos"):
                if extra in v:
                    estado["modulos"][mid][extra] = v[extra]
        previo, aviso = leer_estado_previo(d / "estado.json")
        if aviso:
            rutas["avisos"].append(aviso)
        if previo:
            estado = fusionar_estado(previo, estado, ahora)
        (d / "estado.json").write_text(sin_raya(json.dumps(estado, ensure_ascii=False, indent=1)), encoding="utf-8")
        (d / "ESTADO_EMPRESA.md").write_text(render_estado_md(e, estado, nombres_mod), encoding="utf-8")
        aviso = _escribir_ficha(d, render_ficha_md(e, [por_id[i] for i in e["archivos"]], inv))
        if aviso:
            rutas["avisos"].append(aviso)
        rutas["empresas"][e["id"]] = str(d)
    return rutas


def resumen_texto(inv):
    n_alerta = sum(1 for a in inv["alertas"] if a["nivel"] == "ALERTA")
    out = [f"Recepción de: {inv['carpeta']}",
           f"Archivos: {len(inv['archivos'])} (ignorados {len(inv['ignorados'])}) | Empresas: {len(inv['empresas'])} | "
           f"Sin clasificar: {len(inv['sin_clasificar'])} | Duplicados: {len(inv['duplicados'])} | Alertas: {n_alerta}"]
    for e in inv["empresas"]:
        cuenta = Counter(d["insumos"] for d in inv["modulos"][e["id"]].values())
        out.append(f"  {e['nit'] or e['id']} {e['razon_social'] or '(razón social pendiente)'}: "
                   f"LISTO {cuenta['LISTO']}, PARCIAL {cuenta['PARCIAL']}, SIN_INSUMOS {cuenta['SIN_INSUMOS']}")
    for a in inv["alertas"]:
        if a["nivel"] == "ALERTA":
            out.append(f"  ALERTA {a['codigo']}: {a['mensaje']}")
    return sin_raya("\n".join(out))


def main(argv=None):
    ap = argparse.ArgumentParser(description="Recepción y clasificación de la información de una o varias empresas.")
    ap.add_argument("carpeta")
    ap.add_argument("--salida", help="Carpeta de salidas (por defecto <carpeta>/_Cierre_Salidas)")
    ap.add_argument("--json", action="store_true", help="Imprime el inventario completo en JSON")
    args = ap.parse_args(argv)
    carpeta = Path(args.carpeta)
    if not carpeta.is_dir():
        print(f"ERROR: la carpeta no existe o no es una carpeta: {carpeta}", file=sys.stderr)
        return 2
    salida = Path(args.salida) if args.salida else carpeta / CARPETA_SALIDAS
    try:
        inv = inventariar(carpeta, salida_extraidos=salida / "_recepcion" / "_extraidos")
        rutas = escribir_salidas(inv, salida)
    except Exception as e:
        print(f"ERROR: {type(e).__name__}: {e}", file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps({k: v for k, v in inv.items() if k != "por_id"}, ensure_ascii=False, indent=1, default=str))
        for aviso in rutas["avisos"]:
            print(sin_raya(f"AVISO: {aviso}"), file=sys.stderr)
    else:
        print(resumen_texto(inv))
        for aviso in rutas["avisos"]:
            print(sin_raya(f"AVISO: {aviso}"))
        print(f"Salidas en: {salida}")
    return 1 if any(a["nivel"] == "ALERTA" for a in inv["alertas"]) else 0


if __name__ == "__main__":
    for _flujo in (sys.stdout, sys.stderr):  # en Windows la consola usa cp1252 y un «→» o un «−» detendría el script; python -I ignora PYTHONUTF8
        _flujo.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
