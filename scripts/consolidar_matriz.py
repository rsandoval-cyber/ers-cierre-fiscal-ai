# -*- coding: utf-8 -*-
"""Consolida en una sola matriz los hallazgos y asientos de todos los papeles de trabajo de una empresa.

La matriz es el insumo del papel de revisión final (P9) y del expediente de cierre. Lee los PT-*.xlsx de la carpeta de la empresa
sin modificarlos, no adivina columnas (si el encabezado no es el del método, lo reporta) y deja constancia de cada problema.
De cada módulo lee el papel más reciente; de un módulo que se corre por período (el IVA) lee el más reciente de cada período
(el período es el sufijo AAAAPNN del nombre). También ofrece siguiente_numero_id, para que los hallazgos de cada período
continúen la numeración de los anteriores y los IDs no se repitan en la carpeta.

Uso:
  python consolidar_matriz.py <carpeta_de_la_empresa> [--salida RUTA.xlsx] [--incluir-p9] [--json]

Salida por defecto: <carpeta>/Matriz_Hallazgos_Consolidada_<EMPRESA>.xlsx con las hojas
  Resumen, Matriz_hallazgos (14 columnas del método), Asientos_propuestos (8 columnas), Control y Problemas.
Códigos de salida: 0 sin errores; 1 con errores (la matriz se escribe igual, con la hoja Problemas); 2 no hay nada que consolidar.
"""
import argparse
import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # con python -I la carpeta del script no entra sola al path

import plantillas as P
from verificar_entregable import norm

ESTADOS_CORRIDOS = ("COMPLETADO", "PARCIAL")
SIN_PAPEL = "SIN PAPEL"


def _p(nivel, codigo, mensaje, donde=""):
    return {"nivel": nivel, "codigo": codigo, "mensaje": mensaje, "donde": donde}


def _nit_base(texto):
    """'900.000.001-2' -> '900000001' (sin puntos ni dígito de verificación)."""
    return re.sub(r"\D", "", str(texto or "").split("-")[0])


def _leer_estado(carpeta):
    ruta = Path(carpeta) / "estado.json"
    if not ruta.is_file():
        return {}
    try:
        return json.loads(ruta.read_text(encoding="utf-8"))
    except (ValueError, OSError):
        return {}


def _buscar_papeles(carpeta, modulo):
    prefijo = (modulo["entregables"].get("excel") or "").split("{")[0]
    if not prefijo:
        return []
    hallados = [p for p in Path(carpeta).rglob("*.xlsx")
                if p.name.startswith(prefijo) and not any(parte.startswith((".", "~$")) for parte in p.relative_to(carpeta).parts)]
    return sorted(hallados, key=lambda p: p.stat().st_mtime, reverse=True)


def leer_tabla(wsf, wsv, columnas, archivo, hoja, codigo_columnas, problemas):
    """Filas de la tabla cuyo encabezado empieza con la primera columna del método. None si el encabezado no es el del método."""
    esperado = [norm(c) for c in columnas]
    fila_enc = next((r for r in range(1, 13) if norm(wsv.cell(r, 1).value) == esperado[0]), None)
    if fila_enc is None or [norm(wsv.cell(fila_enc, j).value) for j in range(1, len(columnas) + 1)] != esperado:
        problemas.append(_p("ERROR", codigo_columnas, f"La hoja {hoja} de {archivo} no trae las columnas del método, en orden: {', '.join(columnas)}", f"{archivo}!{hoja}"))
        return None
    filas = []
    for r in range(fila_enc + 1, wsv.max_row + 1):
        a = wsv.cell(r, 1).value
        if a is None or str(a).strip() == "" or norm(a).startswith(("total", "diferencia")):
            break
        fila = {}
        for j, c in enumerate(columnas, 1):
            v = wsv.cell(r, j).value
            formula = wsf.cell(r, j).value
            if v is None and isinstance(formula, str) and formula.startswith("="):
                problemas.append(_p("ERROR", "SIN_VALOR_CALCULADO", f"{wsf.cell(r, j).coordinate} es una fórmula sin valor calculado; "
                                    "recalcule el archivo con verificar_entregable.py --recalcular", f"{archivo}!{hoja}!{wsf.cell(r, j).coordinate}"))
            fila[c] = v
        filas.append(fila)
    return filas


def _leer_papel(ruta, modulo, reg, problemas):
    import openpyxl
    try:
        wbf = openpyxl.load_workbook(ruta)
        wbv = openpyxl.load_workbook(ruta, data_only=True)
    except Exception as e:
        problemas.append(_p("ERROR", "ARCHIVO_ILEGIBLE", f"No se pudo abrir {ruta.name}: {type(e).__name__}", ruta.name))
        return [], [], None
    hoja = modulo["hoja_hallazgos"]
    if hoja not in wbv.sheetnames:
        problemas.append(_p("ERROR", "HOJA_NO_ENCONTRADA", f"{ruta.name} no tiene la hoja {hoja}", ruta.name))
        return [], [], None
    m = re.search(r"Corte:\s*(\[[^\]]+\]|[^\s·]+)", str(wbv[hoja]["A3"].value or ""))
    corte = m.group(1) if m and not m.group(1).startswith("[") else None  # una marca como [NO DISPONIBLE] no es un corte
    hallazgos = leer_tabla(wbf[hoja], wbv[hoja], reg["columnas_hallazgo"], ruta.name, hoja, "COLUMNAS_HALLAZGO", problemas)
    asientos = []
    if "Ajustes_propuestos" in modulo["hojas"]:
        if "Ajustes_propuestos" not in wbv.sheetnames:
            problemas.append(_p("ERROR", "HOJA_NO_ENCONTRADA", f"{ruta.name} no tiene la hoja Ajustes_propuestos", ruta.name))
        else:
            asientos = leer_tabla(wbf["Ajustes_propuestos"], wbv["Ajustes_propuestos"], reg["columnas_asiento"], ruta.name,
                                   "Ajustes_propuestos", "COLUMNAS_ASIENTO", problemas) or []
    if hallazgos is None:
        return [], [], corte
    for h in hallazgos:
        h["_modulo"], h["_archivo"] = modulo["id"], ruta.name
    for a in asientos:
        a["_modulo"], a["_archivo"] = modulo["id"], ruta.name
    return hallazgos, asientos, corte


def _empresa(estado, hallazgos):
    e = estado.get("empresa") or {}
    if e.get("nit"):
        return {"nit": str(e["nit"]), "dv": e.get("dv"), "razon_social": e.get("razon_social")}
    if hallazgos:
        nit, _, dv = str(hallazgos[0]["nit"] or "").partition("-")
        return {"nit": _nit_base(nit) or None, "dv": dv or None, "razon_social": hallazgos[0]["empresa"]}
    return {"nit": None, "dv": None, "razon_social": None}


def papeles_por_periodo(papeles, modulo):
    """Agrupa los archivos de un módulo por período: [(período o None, [archivos])], en orden cronológico y con los que no traen período
    al final. Dentro de cada grupo se respeta el orden en que llegan (del más reciente al más antiguo). Un módulo que no se corre por
    período es un solo grupo, sin período, aunque el nombre de algún archivo traiga uno."""
    grupos = {}
    for p in papeles:
        clave = P.periodo_de_nombre(p.name) if modulo["modo"] == "por_periodo" else None
        grupos.setdefault(clave, []).append(p)
    return [(clave[0] if clave else None, grupos[clave]) for clave in sorted(grupos, key=lambda c: (c is None, c[1] if c else 0))]


def _papeles_a_leer(papeles, modulo, problemas):
    """Los papeles del módulo que entran a la matriz; `papeles` viene del más reciente al más antiguo.
    Un módulo normal aporta el más reciente. Uno que se corre por período aporta el más reciente de cada período.
    Dos archivos del mismo período (o dos sin período) son versiones: se avisa y se usa el más reciente."""
    elegidos = []
    for periodo, grupo in papeles_por_periodo(papeles, modulo):
        if len(grupo) > 1:
            donde = f" del período {periodo}" if periodo else (" sin período en el nombre" if modulo["modo"] == "por_periodo" else "")
            problemas.append(_p("AVISO", "VARIAS_VERSIONES", f"Hay {len(grupo)} archivos del papel {modulo['id']}{donde}: se usa el más reciente ({grupo[0].name}). "
                                f"Los otros: {', '.join(p.name for p in grupo[1:])}", modulo["id"]))
        elegidos.append(grupo[0])
    return elegidos


def siguiente_numero_id(carpeta, modulo_id, excluir=None, registro=None):
    """Número del primer hallazgo que le toca a un papel nuevo del módulo: el que sigue al mayor identificador (H-IVA-07 da 8)
    de los papeles del módulo en la carpeta, sin contar el archivo `excluir` (el que se va a escribir de nuevo). 1 si no hay otros.
    Con un papel por período (el IVA) evita que dos períodos repitan un ID. No modifica los papeles.
    Si un papel del módulo no se puede leer, falla: podría traer números mayores y no se adivina."""
    reg = registro or P.cargar_registro()
    modulo = next((x for x in reg["modulos"] if x["id"] == modulo_id), None)
    if modulo is None:
        raise ValueError(f"Módulo desconocido: {modulo_id}")
    if not modulo["prefijo_id"] or not modulo["hoja_hallazgos"]:
        raise ValueError(f"El módulo {modulo_id} no registra hallazgos")
    if not Path(carpeta).is_dir():
        raise ValueError(f"No existe la carpeta {carpeta}")
    omitido = Path(excluir).name if excluir else None
    patron = re.compile(rf"{re.escape(modulo['prefijo_id'])}-(\d+)")
    mayor = 0
    for ruta in _buscar_papeles(carpeta, modulo):
        if ruta.name == omitido:
            continue
        problemas = []
        hallazgos, _, _ = _leer_papel(ruta, modulo, reg, problemas)
        graves = [p["mensaje"] for p in problemas if p["nivel"] == "ERROR" and p["codigo"] != "SIN_VALOR_CALCULADO"]
        if graves:
            raise ValueError(f"No se puede numerar sin leer {ruta.name}: {'; '.join(graves)}")
        for h in hallazgos:
            r = patron.fullmatch(str(h["id_hallazgo"]).strip())
            if r:
                mayor = max(mayor, int(r.group(1)))
    return mayor + 1


def consolidar(carpeta, incluir_p9=False, registro=None):
    carpeta = Path(carpeta)
    reg = registro or P.cargar_registro()
    estado = _leer_estado(carpeta)
    estado_mod = estado.get("modulos") or {}
    problemas, modulos, hallazgos, asientos, cortes = [], {}, [], [], []
    for m in reg["modulos"]:
        if not m["hoja_hallazgos"] or (m["id"] == "P9" and not incluir_p9):
            continue
        info = {"archivo": None, "archivos": [], "hallazgos": 0, "propuestos": 0, "presuntas": 0, "ref_papel": m["ref_papel"],
                "estado_pipeline": (estado_mod.get(m["id"]) or {}).get("estado")}
        modulos[m["id"]] = info
        papeles = _buscar_papeles(carpeta, m)
        if not papeles:
            if info["estado_pipeline"] in ESTADOS_CORRIDOS:
                problemas.append(_p("ERROR", "PAPEL_FALTANTE", f"El estado de la empresa dice que {m['id']} está {info['estado_pipeline']}, pero no hay archivo del papel", m["id"]))
            continue
        leidos = _papeles_a_leer(papeles, m, problemas)
        info["archivos"] = [p.name for p in leidos]
        info["archivo"] = "; ".join(info["archivos"])  # con un solo papel, su nombre; con varios períodos, todos
        for ruta in leidos:
            hs, asts, corte = _leer_papel(ruta, m, reg, problemas)
            if corte:
                cortes.append(corte)
            info["hallazgos"] += len(hs)
            info["propuestos"] += sum(1 for h in hs if h["estado"] == "PROPUESTO")
            info["presuntas"] += sum(1 for h in hs if h["estado"] == "PRESUNTA")
            hallazgos.extend(hs)
            asientos.extend(asts)
    _controles_cruzados(hallazgos, asientos, estado, problemas)
    return {"carpeta": str(carpeta), "empresa": _empresa(estado, hallazgos), "corte": Counter(cortes).most_common(1)[0][0] if cortes else None,
            "modulos": modulos, "hallazgos": hallazgos, "asientos": asientos, "problemas": problemas, "hay_estado": bool(estado_mod)}


def _controles_cruzados(hallazgos, asientos, estado, problemas):
    ids = Counter(h["id_hallazgo"] for h in hallazgos)
    for i, n in ids.items():
        if n > 1:
            problemas.append(_p("ERROR", "ID_DUPLICADO", f"El identificador {i} aparece {n} veces en la matriz", i))
    nit_estado = _nit_base((estado.get("empresa") or {}).get("nit"))
    base = nit_estado or (Counter(_nit_base(h["nit"]) for h in hallazgos).most_common(1)[0][0] if hallazgos else "")
    por_archivo = defaultdict(list)
    for h in hallazgos:
        if _nit_base(h["nit"]) != base:
            por_archivo[h["_archivo"]].append(h["id_hallazgo"])
    for archivo, lista in por_archivo.items():
        problemas.append(_p("ERROR", "NIT_DISTINTO", f"{len(lista)} hallazgo(s) con NIT distinto del de la empresa ({base}): {', '.join(lista)}", archivo))
    estado_de = {h["id_hallazgo"]: h["estado"] for h in hallazgos}
    for a in asientos:
        i = a["id_hallazgo"]
        if i not in estado_de:
            problemas.append(_p("ERROR", "ASIENTO_SIN_HALLAZGO", f"El asiento de {i} no tiene hallazgo en la matriz", f"{a['_archivo']}!Ajustes_propuestos"))
        elif a["Estado"] != estado_de[i]:
            problemas.append(_p("AVISO", "ESTADO_INCONSISTENTE", f"El asiento de {i} está {a['Estado']} y el hallazgo está {estado_de[i]}", a["_archivo"]))
    con_asiento = {a["id_hallazgo"] for a in asientos}
    for h in hallazgos:
        if h["estado"] == "PROPUESTO" and h["id_hallazgo"] not in con_asiento:
            problemas.append(_p("ERROR", "PROPUESTO_SIN_ASIENTO", f"El hallazgo {h['id_hallazgo']} está PROPUESTO y no tiene asiento", h["_archivo"]))
    grupos = defaultdict(list)
    for a in asientos:
        if a["Estado"] == "PROPUESTO":
            grupos[(norm(a["Débito"]), norm(a["Crédito"]), norm(a["Tercero"]), a["Valor"])].append(a["id_hallazgo"])
    for (_, _, _, valor), lista in grupos.items():
        if len(set(lista)) > 1:
            problemas.append(_p("AVISO", "ASIENTO_POSIBLE_DUPLICADO", f"Los hallazgos {', '.join(sorted(set(lista)))} proponen el mismo asiento (mismas cuentas, tercero y valor {valor}); "
                                "verifique que no se registre dos veces", ", ".join(sorted(set(lista)))))


# ------------------------------------------------------------------ salida
def escribir_matriz(res, ruta):
    from openpyxl import Workbook
    reg = P.cargar_registro()
    emp, corte = res["empresa"], res["corte"] or "[NO DISPONIBLE]"
    wb = Workbook()
    wb.remove(wb.active)
    cols_h, cols_a = reg["columnas_hallazgo"], reg["columnas_asiento"]
    nh, na = len(res["hallazgos"]), len(res["asientos"])
    fin_h, fin_a = max(7, 6 + nh), max(7, 6 + na)
    mh, ma = f"Matriz_hallazgos!$%s$7:$%s${fin_h}", f"Asientos_propuestos!$%s$7:$%s${fin_a}"

    # Resumen
    ws = wb.create_sheet("Resumen")
    P.escribir_titulo(ws, "", "Resumen de la matriz de hallazgos por papel", emp, corte)
    filas = []
    for k, (mid, info) in enumerate(res["modulos"].items()):
        r = P.FILA_ENCABEZADO + 1 + k
        d = mh % ("D", "D")
        filas.append([mid, info["ref_papel"], info["archivo"] or SIN_PAPEL,
                      f"=COUNTIFS({d},$B{r})",
                      f'=COUNTIFS({d},$B{r},{mh % ("L", "L")},"PROPUESTO")',
                      f'=COUNTIFS({d},$B{r},{mh % ("L", "L")},"PRESUNTA")',
                      f"=D{r}-E{r}-F{r}",
                      f'=SUMIFS({mh % ("H", "H")},{d},$B{r},{mh % ("L", "L")},"PROPUESTO")',
                      f'=SUMIFS({mh % ("H", "H")},{d},$B{r},{mh % ("L", "L")},"PRESUNTA")',
                      info["estado_pipeline"] or ""])
    ult = P.FILA_ENCABEZADO + len(filas)
    if filas:
        filas.append(["Total", "", ""] + [f"=SUM({c}7:{c}{ult})" for c in "DEFGHI"] + [""])
    P.escribir_tabla(ws, ["Módulo", "Papel", "Archivo", "Hallazgos", "PROPUESTO", "PRESUNTA", "Otros estados", "Valor PROPUESTO", "Valor PRESUNTA", "Estado del pipeline"],
                     filas, formatos={"Valor PROPUESTO": "pesos", "Valor PRESUNTA": "pesos"})

    # Matriz de hallazgos
    ws = wb.create_sheet("Matriz_hallazgos")
    P.escribir_titulo(ws, "", "Matriz de hallazgos consolidada", emp, corte)
    P.escribir_tabla(ws, cols_h, [[h[c] for c in cols_h] for h in res["hallazgos"]], formatos={"valor": "pesos"})

    # Asientos propuestos
    ws = wb.create_sheet("Asientos_propuestos")
    P.escribir_titulo(ws, "", "Asientos propuestos consolidados (la IA propone; el contador decide y firma)", emp, corte)
    P.escribir_tabla(ws, cols_a, [[a[c] for c in cols_a] for a in res["asientos"]], formatos={"Valor": "pesos"})
    s, td = P.estilos(), fin_a + 2
    for k, (et, f) in enumerate([("Total débitos (PROPUESTO)", f'=SUMIFS(F7:F{fin_a},C7:C{fin_a},"<>",H7:H{fin_a},"PROPUESTO")'),
                                 ("Total créditos (PROPUESTO)", f'=SUMIFS(F7:F{fin_a},D7:D{fin_a},"<>",H7:H{fin_a},"PROPUESTO")'),
                                 ("Diferencia", f"=F{td}-F{td + 1}")]):
        ws.cell(td + k, 1, et).font = s["negrita"]
        c = ws.cell(td + k, 6, f)
        c.font, c.number_format = s["negrita"], P.FORMATOS["pesos"]

    # Control
    ws = wb.create_sheet("Control")
    P.escribir_titulo(ws, "", "Control y autocontrol de la matriz", emp, corte)
    rh, ra = mh % ("A", "A"), ma % ("A", "A")
    controles = [
        P.normalizar_control("Hallazgos en la matriz = hallazgos leídos de los papeles", nh, f"=COUNTA({rh})" if nh else 0, 0),
        P.normalizar_control("Asientos en la matriz = asientos leídos de los papeles", na, f"=COUNTA({ra})" if na else 0, 0),
        P.normalizar_control("Identificadores de hallazgo únicos", nh, f"=SUMPRODUCT(1/COUNTIF({rh},{rh}))" if nh else 0, 0.001),
        P.normalizar_control("Débitos menos créditos de los asientos PROPUESTO", 0, f"=Asientos_propuestos!F{td + 2}", 0.5, "Debe ser cero"),
        P.normalizar_control("Hallazgos PROPUESTO sin asiento", 0,
                             f'=SUMPRODUCT(({mh % ("L", "L")}="PROPUESTO")*(COUNTIF({ra},{rh})=0))' if nh else 0, 0,
                             "Todo hallazgo PROPUESTO lleva su asiento"),
    ]
    if res["hay_estado"]:
        esperados = [i for i, v in res["modulos"].items() if v["estado_pipeline"] in ESTADOS_CORRIDOS]
        controles.append(P.normalizar_control("Papeles corridos según el estado = papeles presentes", len(esperados),
                                              sum(1 for i in esperados if res["modulos"][i]["archivo"]), 0, "Papeles esperados: " + (", ".join(esperados) or "ninguno")))
    else:
        controles.append(P.normalizar_control("Papeles corridos según el estado = papeles presentes",
                                              na_motivo="No hay estado.json de la empresa: no se sabe qué papeles debían correrse. Revise la hoja Resumen."))
    P.escribir_controles(ws, controles)

    # Problemas
    ws = wb.create_sheet("Problemas")
    P.escribir_titulo(ws, "", "Problemas encontrados al consolidar", emp, corte)
    orden = sorted(res["problemas"], key=lambda p: p["nivel"] != "ERROR")
    P.escribir_tabla(ws, ["Nivel", "Código", "Mensaje", "Dónde"],
                     [[p["nivel"], p["codigo"], p["mensaje"], p["donde"]] for p in orden] or [["(ninguno)", "", "", ""]])
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)
    return ruta


def resumen_texto(res, ruta):
    e = res["empresa"]
    prop = sum(1 for h in res["hallazgos"] if h["estado"] == "PROPUESTO")
    pres = sum(1 for h in res["hallazgos"] if h["estado"] == "PRESUNTA")
    con = [i for i, v in res["modulos"].items() if v["archivo"]]
    sin = [i for i, v in res["modulos"].items() if not v["archivo"]]
    out = [f"Matriz consolidada de {e['razon_social'] or 'razón social pendiente'} (NIT {e['nit'] or 'pendiente'}): {len(res['hallazgos'])} hallazgos "
           f"({prop} PROPUESTO, {pres} PRESUNTA) y {len(res['asientos'])} asientos.",
           f"Papeles leídos: {', '.join(con) or 'ninguno'}. Sin papel: {', '.join(sin) or 'ninguno'}."]
    for p in sorted(res["problemas"], key=lambda p: p["nivel"] != "ERROR"):
        out.append(f"  {p['nivel']} [{p['codigo']}] {p['mensaje']} ({p['donde']})")
    out.append(f"Archivo: {ruta}")
    return "\n".join(out)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Consolida los hallazgos y asientos de los papeles de una empresa en una matriz única.")
    ap.add_argument("carpeta", help="Carpeta de salidas de la empresa (con los PT-*.xlsx)")
    ap.add_argument("--salida", help="Ruta del Excel de salida (por defecto, dentro de la carpeta de la empresa)")
    ap.add_argument("--incluir-p9", action="store_true", help="Incluye también los hallazgos del P9 (por defecto el P9 consume la matriz, no entra en ella)")
    ap.add_argument("--json", action="store_true", help="Imprime un resumen en JSON")
    a = ap.parse_args(argv)
    carpeta = Path(a.carpeta)
    if not carpeta.is_dir():
        print(f"ERROR: no existe la carpeta {carpeta}", file=sys.stderr)
        return 2
    res = consolidar(carpeta, incluir_p9=a.incluir_p9)
    if not any(v["archivo"] for v in res["modulos"].values()):
        print(f"ERROR: no hay papeles de trabajo (PT-*.xlsx) en {carpeta}", file=sys.stderr)
        return 2
    destino = Path(a.salida) if a.salida else carpeta / f"Matriz_Hallazgos_Consolidada_{P.empresa_corta(res['empresa'])}.xlsx"
    escribir_matriz(res, destino)
    if a.json:
        print(json.dumps({"archivo": str(destino), "empresa": res["empresa"], "modulos": res["modulos"], "problemas": res["problemas"],
                          "hallazgos": len(res["hallazgos"]), "asientos": len(res["asientos"])}, ensure_ascii=False, indent=1))
    else:
        print(resumen_texto(res, destino))
    return 1 if any(p["nivel"] == "ERROR" for p in res["problemas"]) else 0


if __name__ == "__main__":
    for _flujo in (sys.stdout, sys.stderr):  # en Windows la consola usa cp1252 y un «→» o un «−» detendría el script; python -I ignora PYTHONUTF8
        _flujo.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
