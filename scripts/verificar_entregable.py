# -*- coding: utf-8 -*-
"""Verificador de entregables (Excel, Word y texto) contra las reglas del metodo.

Uso:
  python verificar_entregable.py <archivo> [--modulo P2] [--prohibidos terminos.txt] [--recalcular] [--json]

Revisa: hojas obligatorias del modulo, hallazgos (14 columnas, IDs, estados, prioridad, norma, responsable),
asientos (con debito y credito, ligados a un hallazgo), aviso de IA en los Word, ocho secciones de los informes,
raya larga, marcadores sin reemplazar, datos de las empresas del curso y, con --recalcular, errores de formula.
Codigos de salida: 0 sin errores; 1 con errores; 2 no se pudo leer el archivo.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # con python -I la carpeta del script no entra sola al path

import plantillas

RAIZ = Path(__file__).resolve().parent.parent
RAYA = chr(0x2014)
MARCADORES_OFICIALES = {"POR VERIFICAR", "NO DISPONIBLE", "JUICIO DEL CONTADOR", "PENDIENTE"}
RE_MARCADOR = re.compile(r"\[[A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ0-9 _/.\-]{2,}\]")
RE_LLAVES = re.compile(r"\{[A-Za-z_]{3,}\}")
# Texto de plantilla entre ángulos que nadie llenó, como «<qué pasó y por qué importa>». Empieza con letra pegada al «<» y no va pegado a otra
# palabra, así que «a<b», «< 5 %», «<>» y «<=» no cuentan. Solo se aplica a lo que se entrega (celdas que no son fórmula y párrafos de Word): los
# agentes y comandos escriben «<carpeta>» a propósito.
RE_ANGULARES = re.compile(r"(?<![\w<])<[A-Za-zÁÉÍÓÚÑáéíóúñ][^<>\n]{2,60}>(?![\w>])")
PROHIBIDOS_CURSO = ["logistica integral del caribe", "logistica caribe", "sabana norte", "tecnoandina", "alimentos cordillera"]
# NIT ficticio del curso (999.xxx.xxx). Se reconoce por su contexto para no confundirlo con una cifra de dinero que empiece por 999:
# con la palabra NIT delante, con su dígito de verificación, o cuando el texto es solo ese número.
_NUM999 = r"999[.\s]?\d{3}[.\s]?\d{3}"
RE_NIT_CURSO = re.compile(r"(?i:\bn\.?i\.?t\.?(?![a-záéíóúñ])[^\d\n]{0,8}(?<!\d)" + _NUM999 + r"(?!\d))"
                          r"|(?<!\d)" + _NUM999 + r"[ ]?-[ ]?\d(?!\d)"
                          r"|\A\s*" + _NUM999 + r"\s*\Z")
ERRORES_FORMULA = {"#REF!", "#NAME?", "#DIV/0!", "#VALUE!", "#N/A", "#NUM!", "#NULL!"}
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def norm(s):
    s = unicodedata.normalize("NFKD", str(s if s is not None else "")).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", s.lower()).strip()


# ------------------------------------------------------------------ recalculo con LibreOffice
def _inyectar_valores(ruta, valores):
    """Escribe en el xlsx original el valor calculado de cada formula, conservando la formula."""
    from openpyxl.utils.datetime import to_excel
    with zipfile.ZipFile(ruta) as z:
        partes = {n: z.read(n) for n in z.namelist()}
    ET.register_namespace("", NS)
    ET.register_namespace("r", NS_R)
    libro = ET.fromstring(partes["xl/workbook.xml"])
    rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(partes["xl/_rels/workbook.xml.rels"])}
    for hoja in libro.find(f"{{{NS}}}sheets"):
        destino = rels[hoja.get(f"{{{NS_R}}}id")].lstrip("/")
        parte = destino if destino.startswith("xl/") else "xl/" + destino
        raiz = ET.fromstring(partes[parte])
        ws = valores[hoja.get("name")]
        for c in raiz.iter(f"{{{NS}}}c"):
            f = c.find(f"{{{NS}}}f")
            if f is None:
                continue
            v = c.find(f"{{{NS}}}v")
            if v is None:
                v = ET.SubElement(c, f"{{{NS}}}v")
            val = ws[c.get("r")].value
            if val is None:
                c.remove(v)
                c.attrib.pop("t", None)
            elif isinstance(val, bool):
                c.set("t", "b")
                v.text = "1" if val else "0"
            elif isinstance(val, (int, float)):
                c.attrib.pop("t", None)
                v.text = repr(val)
            elif hasattr(val, "isoformat"):
                c.attrib.pop("t", None)
                v.text = repr(to_excel(val))
            elif str(val) in ERRORES_FORMULA:
                c.set("t", "e")
                v.text = str(val)
            else:
                c.set("t", "str")
                v.text = str(val)
        partes[parte] = ET.tostring(raiz, xml_declaration=True, encoding="UTF-8")
    tmp = Path(ruta).with_suffix(".tmp_recalc")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in partes.items():
            z.writestr(n, b)
    tmp.replace(ruta)


# Dónde instala LibreOffice cuando no queda en el PATH (en Windows casi nunca queda).
RUTAS_SOFFICE = (r"C:\Program Files\LibreOffice\program\soffice.exe",
                 r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                 "/Applications/LibreOffice.app/Contents/MacOS/soffice")


def buscar_soffice(which=shutil.which, existe=os.path.isfile):
    """El ejecutable de LibreOffice: primero el PATH y, si no está, las carpetas de instalación habituales de Windows y macOS. None si no hay."""
    for nombre in ("soffice", "libreoffice"):
        ruta = which(nombre)
        if ruta:
            return ruta
    return next((r for r in RUTAS_SOFFICE if existe(r)), None)


def uri_perfil(ruta):
    """El perfil temporal de LibreOffice como URI: «file:///C:/Users/...» en Windows (con «file://C:\\...» no arranca) y con los espacios codificados."""
    return ruta.as_uri()


def recalcular_xlsx(ruta, timeout=180):
    """Recalcula con LibreOffice sobre una copia y deja los valores en el archivo original. Devuelve (ok, mensaje)."""
    import openpyxl
    ruta = Path(ruta)
    soffice = buscar_soffice()
    if not soffice:
        return False, "LibreOffice no está disponible en este equipo."
    tmp = Path(tempfile.mkdtemp(prefix="recalc_"))
    try:
        r = subprocess.run([soffice, f"-env:UserInstallation={uri_perfil(tmp / 'perfil')}", "--headless", "--calc", "--convert-to", "xlsx",
                            "--outdir", str(tmp / "out"), str(ruta)], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout)
        convertido = tmp / "out" / ruta.name
        if not convertido.exists():
            return False, "LibreOffice no pudo recalcular: " + (r.stderr or r.stdout)[:200]
        _inyectar_valores(ruta, openpyxl.load_workbook(convertido, data_only=True))
        return True, "Valores recalculados con LibreOffice."
    except subprocess.TimeoutExpired:
        return False, "Tiempo agotado al recalcular con LibreOffice."
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


# ------------------------------------------------------------------ utilidades de revision
class Informe:
    def __init__(self, ruta, modulo):
        self.d = {"archivo": str(ruta), "modulo": modulo, "errores": [], "avisos": [], "controles": {}}

    def error(self, codigo, mensaje, donde=""):
        self.d["errores"].append({"codigo": codigo, "mensaje": mensaje, "donde": donde})

    def aviso(self, codigo, mensaje, donde=""):
        self.d["avisos"].append({"codigo": codigo, "mensaje": mensaje, "donde": donde})


def modulo_de_archivo(nombre, registro):
    mejor, largo = None, 0
    for m in registro["modulos"]:
        for plantilla in m["entregables"].values():
            prefijo = (plantilla or "").split("{")[0]
            if prefijo and nombre.startswith(prefijo) and len(prefijo) > largo:
                mejor, largo = m["id"], len(prefijo)
    return mejor


def revisar_texto(inf, texto, donde, prohibidos, angulares=False):
    if RAYA in texto:
        inf.error("RAYA_LARGA", "Contiene la raya larga; use comas, paréntesis o reestructure la frase.", donde)
    for mk in RE_MARCADOR.findall(texto):
        if mk.strip("[]") not in MARCADORES_OFICIALES:
            inf.error("MARCADOR_SIN_REEMPLAZAR", f"Marcador sin reemplazar: {mk}", donde)
            break
    if RE_LLAVES.search(texto):
        inf.error("MARCADOR_SIN_REEMPLAZAR", f"Marcador de plantilla sin reemplazar: {RE_LLAVES.search(texto).group(0)}", donde)
    if angulares and RE_ANGULARES.search(texto):
        inf.error("MARCADOR_SIN_REEMPLAZAR", f"Texto de plantilla sin llenar: {RE_ANGULARES.search(texto).group(0)}", donde)
    n = norm(texto)
    for t in prohibidos:
        if t and t in n:
            inf.error("DATO_DEL_CURSO", f"Aparece «{t}», dato de las empresas del curso. Solo se trabaja con la información de la carpeta vinculada.", donde)
            break
    if RE_NIT_CURSO.search(texto):
        inf.error("DATO_DEL_CURSO", "Aparece un NIT que empieza por 999, propio de las empresas ficticias del curso (si es real, ignore este aviso).", donde)


def _tabla(ws, primera_columna):
    """Encuentra el encabezado (primera columna con ese nombre en las 12 primeras filas) y devuelve (fila, [dict])."""
    for r in range(1, 13):
        if norm(ws.cell(r, 1).value) == norm(primera_columna):
            enc = [norm(c.value) for c in ws[r] if c.value is not None]
            filas = []
            for rr in range(r + 1, ws.max_row + 1):
                a = ws.cell(rr, 1).value
                if a is None or str(a).strip() == "" or norm(a).startswith(("total", "diferencia")):
                    break
                filas.append({"_fila": rr, **{enc[j]: ws.cell(rr, j + 1).value for j in range(len(enc))}})
            return r, enc, filas
    return None, [], []


def _vacio(v):
    return v is None or str(v).strip() == ""


def revisar_hallazgos(inf, wb, m, reg):
    nombre = m["hoja_hallazgos"]
    if not m["prefijo_id"] or nombre not in wb.sheetnames:
        return {}
    r, enc, filas = _tabla(wb[nombre], "id_hallazgo")
    esperado = [norm(c) for c in reg["columnas_hallazgo"]]
    if r is None or enc[:14] != esperado:
        inf.error("COLUMNAS_HALLAZGO", f"La hoja {nombre} debe tener las 14 columnas del método en orden: {', '.join(reg['columnas_hallazgo'])}", nombre)
        return {}
    ids, vistos, sin_definir = {}, set(), 0
    patron = re.compile(rf"^{re.escape(m['prefijo_id'])}-\d{{2,}}$")
    for f in filas:
        donde = f"{nombre}!A{f['_fila']}"
        i = str(f["id_hallazgo"]).strip()
        if not patron.match(i):
            inf.error("ID_PREFIJO", f"El ID «{i}» no sigue el formato {m['prefijo_id']}-NN", donde)
        if i in vistos:
            inf.error("ID_DUPLICADO", f"ID repetido: {i}", donde)
        vistos.add(i)
        ids[i] = f
        if f["estado"] not in m["estados_permitidos"]:
            inf.error("ESTADO_INVALIDO", f"Estado «{f['estado']}» no permitido; use {m['estados_permitidos']}", donde)
        if f["prioridad"] == plantillas.SIN_DEFINIR:
            sin_definir += 1
        elif f["prioridad"] not in plantillas.PRIORIDADES:
            inf.error("PRIORIDAD_INVALIDA", f"Prioridad «{f['prioridad']}» no es Alta, Media, Baja ni «{plantillas.SIN_DEFINIR}»", donde)
        if not (isinstance(f["valor"], (int, float)) and not isinstance(f["valor"], bool)) and not str(f["valor"]).startswith("="):
            inf.error("VALOR_NO_NUMERICO", "El valor del hallazgo debe ser numérico", donde)
        if f["ref_papel"] != m["ref_papel"]:
            inf.error("REF_PAPEL", f"ref_papel debe ser {m['ref_papel']}", donde)
        for col in ("nit", "empresa", "norma", "responsable", "fecha_limite", "descripcion"):
            if _vacio(f[col]):
                inf.error("CAMPO_VACIO", f"El hallazgo {i} no tiene {col} (use [POR VERIFICAR] o [NO DISPONIBLE] si falta el dato)", donde)
        if f["estado"] == "PROPUESTO" and _vacio(f["asiento_propuesto"]):
            inf.error("PROPUESTO_SIN_ASIENTO", f"El hallazgo {i} está PROPUESTO pero no trae asiento", donde)
    if sin_definir:
        inf.aviso("PRIORIDAD_SIN_DEFINIR", f"{sin_definir} hallazgo(s) sin prioridad por falta de materialidad: corra P1 y vuelva a correr el módulo", nombre)
    return ids


def revisar_ajustes(inf, wb, m, reg, ids):
    if "Ajustes_propuestos" not in wb.sheetnames:
        return
    ws = wb["Ajustes_propuestos"]
    r, enc, filas = _tabla(ws, "id_hallazgo")
    if r is None or enc[:8] != [norm(c) for c in reg["columnas_asiento"]]:
        inf.error("COLUMNAS_ASIENTO", f"Ajustes_propuestos debe tener las columnas: {', '.join(reg['columnas_asiento'])}", "Ajustes_propuestos")
        return
    con_asiento = set()
    for f in filas:
        donde = f"Ajustes_propuestos!A{f['_fila']}"
        i = str(f["id_hallazgo"]).strip()
        con_asiento.add(i)
        if ids and i not in ids:
            inf.error("ASIENTO_ID_INEXISTENTE", f"El asiento apunta a {i}, que no está en {m['hoja_hallazgos']}", donde)
        if _vacio(f["debito"]) or _vacio(f["credito"]):
            inf.error("ASIENTO_DESCUADRADO", f"El asiento de {i} no tiene cuenta débito y crédito", donde)
        v = f["valor"]
        if not ((isinstance(v, (int, float)) and not isinstance(v, bool) and v > 0) or str(v).startswith("=")):
            inf.error("ASIENTO_VALOR", f"El valor del asiento de {i} debe ser un número positivo", donde)
    etiquetas = [norm(ws.cell(rr, 1).value) for rr in range(r + 1, ws.max_row + 1)]
    if not all(any(e.startswith(t) for e in etiquetas) for t in ("total debitos", "total creditos", "diferencia")):
        inf.aviso("SIN_TOTALES", "Ajustes_propuestos debería cerrar con total débitos, total créditos y diferencia", "Ajustes_propuestos")
    for i, f in ids.items():
        if f["estado"] == "PROPUESTO" and i not in con_asiento:
            inf.error("PROPUESTO_SIN_ASIENTO", f"El hallazgo {i} está PROPUESTO pero no tiene filas en Ajustes_propuestos", f"{m['hoja_hallazgos']}!A{f['_fila']}")


def revisar_xlsx(inf, ruta, m, reg, prohibidos, recalcular):
    import openpyxl
    if recalcular:
        ok, msg = recalcular_xlsx(ruta)
        if not ok:
            inf.aviso("SIN_RECALCULO", f"{msg} Las fórmulas se calcularán al abrir el archivo en Excel.")
    wb = openpyxl.load_workbook(ruta)
    for ws in wb:
        n_mal = {}
        for fila in ws.iter_rows():
            for c in fila:
                if isinstance(c.value, str):
                    sub = Informe(ruta, None)
                    revisar_texto(sub, c.value, f"{ws.title}!{c.coordinate}", prohibidos, angulares=not c.value.startswith("="))
                    for e in sub.d["errores"]:
                        if n_mal.get(e["codigo"], 0) < 3:
                            inf.d["errores"].append(e)
                        n_mal[e["codigo"]] = n_mal.get(e["codigo"], 0) + 1
    if m:
        for h in m["hojas_minimas"]:
            if h not in wb.sheetnames:
                inf.error("HOJA_FALTANTE", f"Falta la hoja obligatoria «{h}» del módulo {m['id']}", h)
        ids = revisar_hallazgos(inf, wb, m, reg)
        revisar_ajustes(inf, wb, m, reg, ids)
    if recalcular:
        vals = openpyxl.load_workbook(ruta, data_only=True)
        malas = 0
        for ws in vals:
            for fila in ws.iter_rows():
                for c in fila:
                    if isinstance(c.value, str) and c.value in ERRORES_FORMULA:
                        malas += 1
                        if malas <= 20:
                            inf.error("FORMULA_CON_ERROR", f"La fórmula devuelve {c.value}", f"{ws.title}!{c.coordinate}")
        if "Control" in vals.sheetnames:
            ws = vals["Control"]
            cuenta = {"OK": 0, "REVISAR": 0, "N/A": 0}
            for rr in range(7, ws.max_row + 1):
                if ws.cell(rr, 7).value in cuenta:
                    cuenta[ws.cell(rr, 7).value] += 1
            inf.d["controles"] = cuenta
            if cuenta["REVISAR"]:
                inf.aviso("CONTROL_REVISAR", f"{cuenta['REVISAR']} control(es) en REVISAR: deben explicarse en el informe", "Control")


def revisar_docx(inf, ruta, nombre, prohibidos):
    import docx
    d = docx.Document(str(ruta))
    partes = [p.text for p in d.paragraphs] + [c.text for t in d.tables for fila in t.rows for c in fila.cells]
    revisar_texto(inf, "\n".join(partes), nombre, prohibidos, angulares=True)
    if not any(norm(p.text) == norm(plantillas.DISCLAIMER) for p in d.paragraphs):
        inf.error("SIN_AVISO_IA", "Falta el aviso final de inteligencia artificial: «" + plantillas.DISCLAIMER + "»", nombre)
    if nombre.startswith("Informe_PT-"):
        titulos = [norm(p.text) for p in d.paragraphs if p.style.name.startswith("Heading")]
        for n, t in enumerate(plantillas.SECCIONES_INFORME, 1):
            if norm(f"{n}. {t}") not in titulos:
                inf.error("SECCION_FALTANTE", f"Falta la sección «{n}. {t}» del informe", nombre)


def verificar(ruta, modulo=None, prohibidos=None, recalcular=False):
    ruta = Path(ruta)
    reg = plantillas.cargar_registro()
    modulo = modulo or modulo_de_archivo(ruta.name, reg)
    m = next((x for x in reg["modulos"] if x["id"] == modulo), None) if modulo else None
    inf = Informe(ruta, modulo)
    lista = PROHIBIDOS_CURSO + [norm(t) for t in (prohibidos or [])]
    ext = ruta.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        revisar_xlsx(inf, ruta, m, reg, lista, recalcular)
    elif ext == ".docx":
        revisar_docx(inf, ruta, ruta.name, lista)
    elif ext in (".md", ".txt", ".html", ".json", ".csv"):
        revisar_texto(inf, ruta.read_text(encoding="utf-8", errors="replace"), ruta.name, lista)
    else:
        inf.aviso("FORMATO_NO_REVISADO", f"No hay revisión específica para {ext}", ruta.name)
    return inf.d


def main(argv=None):
    ap = argparse.ArgumentParser(description="Verifica un entregable contra las reglas del método.")
    ap.add_argument("archivo")
    ap.add_argument("--modulo")
    ap.add_argument("--prohibidos", help="Archivo de texto con un término prohibido por línea (además de los del curso)")
    ap.add_argument("--recalcular", action="store_true", help="Recalcula con LibreOffice y busca errores de fórmula")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args(argv)
    ruta = Path(a.archivo)
    if not ruta.is_file():
        print(f"ERROR: no existe el archivo {ruta}", file=sys.stderr)
        return 2
    extra = Path(a.prohibidos).read_text(encoding="utf-8").splitlines() if a.prohibidos else []
    try:
        r = verificar(ruta, a.modulo, extra, a.recalcular)
    except Exception as e:
        print(f"ERROR: no se pudo leer {ruta.name}: {type(e).__name__}: {e}", file=sys.stderr)
        return 2
    if a.json:
        print(json.dumps(r, ensure_ascii=False, indent=1))
    else:
        print(f"{ruta.name} (módulo {r['modulo'] or 'no identificado'}): {len(r['errores'])} error(es), {len(r['avisos'])} aviso(s)")
        for e in r["errores"]:
            print(f"  ERROR [{e['codigo']}] {e['mensaje']} ({e['donde']})")
        for e in r["avisos"]:
            print(f"  AVISO [{e['codigo']}] {e['mensaje']} ({e['donde']})")
        if r["controles"]:
            print(f"  Controles: {r['controles']}")
    return 1 if r["errores"] else 0


if __name__ == "__main__":
    for _flujo in (sys.stdout, sys.stderr):  # en Windows la consola usa cp1252 y un «→» o un «−» detendría el script; python -I ignora PYTHONUTF8
        _flujo.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
