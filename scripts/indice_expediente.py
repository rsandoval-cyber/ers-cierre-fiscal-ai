# -*- coding: utf-8 -*-
"""Índice del expediente de cierre de una empresa (fase 4 del agente de notas, M9).

Arma, a partir de lo que EXISTE en la carpeta de la empresa, el Excel «Indice_Expediente_Cierre_<AAAA>.xlsx» con tres hojas:
  Indice                     una fila por papel del cierre (19 filas, en el orden del método): estado, ubicación, hallazgos y notas relacionadas.
  Referencias_cruzadas       cada nota con sus cuentas, el papel que la soporta, sus hallazgos y el resultado del cuadre (OK/REVISAR).
  Pendientes_para_presentar  qué falta, por qué, responsable y si bloquea la presentación de los estados financieros.

Reglas (las del método):
  - ELABORADO solo si el papel existe en la carpeta o sus asientos ya están incorporados en el balance ajustado (hoja Origen).
  - PARCIAL si el módulo terminó con insumos incompletos; PENDIENTE si no existe; NO APLICA si quedó constancia de por qué.
  - BLOQUEA PRESENTACIÓN si de ese papel depende presentar los estados (por defecto PT-P9, PT-F, NOTAS, CUADRE, BAL y EEFF).
  - No se inventan papeles, responsables ni fechas: lo que no consta queda [NO DISPONIBLE]; toda norma sin verificar, [POR VERIFICAR].
  - El script solo LEE la carpeta; escribe un único archivo (el índice) y no toca papeles, balance ni estado.

Uso:
  python indice_expediente.py <carpeta_de_la_empresa> [--anio 2026] [--salida RUTA.xlsx] [--cifras RUTA.json] [--cuadre RUTA.json]
                              [--complemento RUTA.json] [--inventario RUTA.json] [--json]

Lee de la carpeta de la empresa (todo opcional salvo estado.json):
  estado.json                  lo escribe la recepción; dice qué módulos se corrieron y con qué insumos.
  PT-*.xlsx, Notas_EEFF_*.docx, Conciliacion_Bancaria_*.xlsx, Balance_Ajustado_PRELIMINAR_*.xlsx   los entregables.
  cifras_notas.json            cifras por nota (las mismas que lee el cuadre).
  salida_cuadre.json           resultado por nota del cuadre (lo escribe cuadre_notas.py junto a salida_cuadre.txt).
  ../_recepcion/inventario.json   para ubicar la ficha, las políticas y los estados financieros que envió la empresa.
  indice_complemento.json      lo que el agente sabe y el script no puede deducir (formato abajo).

Formato de indice_complemento.json (todas las claves son opcionales):
  {"responsables": {"PT-P2": "Contador general", ...},         cargo por referencia, según las políticas de la empresa
   "bloquean": ["PT-P9", "PT-F", ...],                          reemplaza la lista por defecto de papeles que bloquean
   "soportes": {"1": ["PT-P7b"], ...},                          papeles que soportan una nota aunque no tengan hallazgos en ella
   "pendientes": [{"que_falta": "...", "por_que": "...", "norma": "...", "responsable": "...", "bloquea": true}]}

Códigos de salida: 0 índice escrito; 2 error de uso o de datos (no se escribió nada).
"""
import argparse
import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # con python -I la carpeta del script no entra sola al path

from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

import aplicar_asientos as A
import consolidar_matriz as C
import estado_empresa as E
import plantillas as P
import verificar_entregable as V

RAYA = chr(0x2014)
NA = "[NO DISPONIBLE]"
POR_VERIFICAR = "[POR VERIFICAR]"
SIN_CIFRAS = "Sin cifras de balance"
ELABORADO, PARCIAL, PENDIENTE, BLOQUEA, NO_APLICA = "ELABORADO", "PARCIAL", "PENDIENTE", "BLOQUEA PRESENTACIÓN", "NO APLICA"
SI, NO = "SÍ", "NO"

ORDEN = ["PT-P1", "PT-P2", "PT-P3", "PT-P4", "PT-P5", "PT-P6", "PT-P7", "PT-P7b", "PT-P8", "PT-P9", "PT-F", "PT-G", "PT-IVA",
         "NOTAS", "CUADRE", "BAL", "FICHA", "POL", "EEFF"]
NOMBRE_PAPEL = {
    "PT-P1": "Planeación y materialidad", "PT-P2": "Depuración de saldos", "PT-P3": "Causación y corte", "PT-P4": "Circularización",
    "PT-P5": "Deterioro de cartera", "PT-P6": "Inventarios", "PT-P7": "Nómina y prestaciones", "PT-P7b": "Conciliaciones bancarias",
    "PT-P8": "Propiedades, planta y equipo y provisiones", "PT-P9": "Revisión final, hechos posteriores y negocio en marcha",
    "PT-F": "Validaciones fiscales: lo que la DIAN ya sabe y la contabilidad no", "PT-G": "Gasto ante la DIAN",
    "PT-IVA": "IVA declarado contra la facturación", "NOTAS": "Notas a los estados financieros", "CUADRE": "Salida del script de cuadre",
    "BAL": "Balance ajustado", "FICHA": "Ficha de la empresa", "POL": "Políticas contables", "EEFF": "Estados financieros definitivos"}
BLOQUEAN = ("PT-P9", "PT-F", "NOTAS", "CUADRE", "BAL", "EEFF")  # de ellos depende presentar los estados (renta, negocio en marcha, los estados mismos)
MARCADORES_NOTAS = ("JUICIO DEL CONTADOR", "NO DISPONIBLE", "POR VERIFICAR", "PENDIENTE")
RE_CODIGO = re.compile(r"^\s*(\d+(?:[.\-]\d+)*)")
FONDO_ESTADO = {ELABORADO: "C6E0B4", PARCIAL: "FFE699", PENDIENTE: "FFF2CC", BLOQUEA: "F8CBAD", NO_APLICA: "D9D9D9"}
FONDO_RESULTADO = {"OK": "C6E0B4", "REVISAR": "F8CBAD", SI: "F8CBAD"}
HOJAS = ("Indice", "Referencias_cruzadas", "Pendientes_para_presentar")


def _p(codigo, mensaje, donde=""):
    return {"nivel": "AVISO", "codigo": codigo, "mensaje": mensaje, "donde": donde}


def sin_raya(texto):
    return texto.replace(RAYA, "-") if isinstance(texto, str) else texto


def _plural(n, uno, varios):
    return f"{n} {uno if n == 1 else varios}"


def _fin(texto):
    """El texto con punto final, sin duplicarlo si ya lo trae."""
    t = str(texto).strip()
    return t if t[-1:] in ".;:!?" else t + "."


# ------------------------------------------------------------------ lectura de insumos
def _leer_json(ruta, codigo, avisos):
    """Contenido de un JSON opcional. None si no existe; si existe y no se puede leer, avisa y también devuelve None."""
    ruta = Path(ruta)
    if not ruta.is_file():
        return None
    try:
        return json.loads(ruta.read_text(encoding="utf-8"))
    except (OSError, ValueError) as e:
        avisos.append(_p(codigo, f"No se pudo leer {ruta.name} ({type(e).__name__}); se trata como si no existiera. Genérelo de nuevo.", ruta.name))
        return None


def _buscar(carpeta, prefijo, sufijo):
    """Archivos de la carpeta (y subcarpetas) que empiezan por el prefijo y terminan en el sufijo, el más reciente primero."""
    carpeta = Path(carpeta)
    hallados = [p for p in carpeta.rglob("*") if p.is_file() and p.name.startswith(prefijo) and p.name.lower().endswith(sufijo)
                and not any(parte.startswith((".", "~$")) for parte in p.relative_to(carpeta).parts)]
    return sorted(hallados, key=lambda p: p.stat().st_mtime, reverse=True)


def _prefijo(plantilla, anio):
    """Parte fija del nombre de un entregable: lo que va antes de la empresa, con el año ya puesto."""
    return plantilla.split("{EMPRESA}")[0].replace("{AAAA}", str(anio)).split("{")[0]


def _complemento(ruta, avisos):
    datos = _leer_json(ruta, "COMPLEMENTO_ILEGIBLE", avisos)
    base = {"responsables": {}, "bloquean": None, "soportes": {}, "pendientes": []}
    if datos is None:
        return base
    if not isinstance(datos, dict):
        avisos.append(_p("COMPLEMENTO_INVALIDO", f"{Path(ruta).name} debe ser un objeto JSON con las claves responsables, bloquean, soportes o pendientes.", Path(ruta).name))
        return base
    tipos = {"responsables": dict, "bloquean": list, "soportes": dict, "pendientes": list}
    for clave, tipo in tipos.items():
        if clave not in datos:
            continue
        if isinstance(datos[clave], tipo):
            base[clave] = datos[clave]
        else:
            avisos.append(_p("COMPLEMENTO_INVALIDO", f"En {Path(ruta).name} la clave «{clave}» debe ser {'una lista' if tipo is list else 'un objeto'}; se ignora.", Path(ruta).name))
    return base


def _partidas(cifras):
    """(partidas, notas sin cifras) del JSON de cifras: un objeto con partidas y sin_cifras, o directamente la lista de partidas."""
    if isinstance(cifras, list):
        crudas, sin = cifras, []
    elif isinstance(cifras, dict):
        crudas, sin = cifras.get("partidas") or [], cifras.get("sin_cifras") or []
    else:
        return [], []
    partidas = []
    for p in crudas:
        if not isinstance(p, dict):
            continue
        cuentas = p.get("cuentas") or []
        if isinstance(cuentas, str):
            cuentas = [c.strip() for c in cuentas.replace(";", ",").split(",") if c.strip()]
        partidas.append({"id": str(p.get("id", p.get("nota", ""))), "nota": str(p.get("nota", p.get("id", ""))),
                         "titulo": str(p.get("concepto") or p.get("titulo") or NA), "cuentas": [str(c) for c in cuentas]})
    sin_cifras = [{"nota": str(s.get("nota", "")), "titulo": str(s.get("titulo") or s.get("concepto") or NA)} for s in sin if isinstance(s, dict)]
    return partidas, sin_cifras


def _clave_nota(n):
    return (0, int(n), n) if re.fullmatch(r"\d+", n) else (1, 0, n)


def _codigo(texto):
    """'22050101 Proveedores nacionales' -> '22050101'. Vacío si el texto no empieza por un código de cuenta."""
    m = RE_CODIGO.match(str(texto or ""))
    return re.sub(r"\D", "", m.group(1)) if m else ""


def _toca(codigo, prefijos):
    return bool(codigo) and any(codigo.startswith(p) or p.startswith(codigo) for p in prefijos if p)


def _contar_marcadores(ruta):
    """Cuántas veces aparece cada marcador oficial en el Word (párrafos y tablas)."""
    import docx
    d = docx.Document(str(ruta))
    textos = [p.text for p in d.paragraphs]
    vistos = set()  # las celdas combinadas se repiten en la fila: se cuentan una sola vez (se guarda el elemento para que su id no se reutilice)
    for t in d.tables:
        for fila in t.rows:
            for c in fila.cells:
                if c._tc not in vistos:
                    vistos.add(c._tc)
                    textos.extend(p.text for p in c.paragraphs)
    todo = "\n".join(textos)
    return {k: todo.count(f"[{k}]") for k in MARCADORES_NOTAS}


def _leer_balance_ajustado(ruta):
    """Lo que dice el balance ajustado de sí mismo: asientos aplicados y no aplicados (hoja Origen) y los IDs aplicados (hoja Asientos_aplicados)."""
    import openpyxl
    wb = openpyxl.load_workbook(ruta, data_only=True)
    origen = {}
    for r in range(A.FILA_INI, wb["Origen"].max_row + 1):
        origen[wb["Origen"].cell(r, 1).value] = wb["Origen"].cell(r, 2).value
    ws, ids = wb["Asientos_aplicados"], []
    for r in range(A.FILA_INI, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if a is None or str(a).strip() == "" or str(a).startswith("Total"):
            break
        if ws.cell(r, 9).value == A.APLICADO:
            ids.append(str(a).strip())
    return {"aplicados": int(origen["Asientos PROPUESTO aplicados"]), "no_aplicados": int(origen["Asientos no aplicados"]), "ids": ids}


# ------------------------------------------------------------------ las filas
class _Armado:
    """Todo lo que las filas necesitan saber de la carpeta, leído una sola vez."""

    def __init__(self, carpeta, anio, estado, reg, consol, bal, cuadre, inventario, complemento, avisos):
        self.carpeta, self.anio, self.estado, self.reg, self.consol = Path(carpeta), anio, estado, reg, consol
        self.emp, self.bal, self.cuadre, self.inventario, self.comp, self.avisos = dict(estado["empresa"]), bal, cuadre, inventario, complemento, avisos
        self.por_ref = {m["ref_papel"]: m for m in reg["modulos"] if m["ref_papel"]}
        self.modulos = estado.get("modulos") or {}
        self.bloquean = set(complemento["bloquean"]) if complemento["bloquean"] is not None else set(BLOQUEAN)
        self.hallazgos_de = defaultdict(list)
        for h in consol["hallazgos"]:
            self.hallazgos_de[h["_modulo"]].append(h)
        ilegibles = {p["donde"].split("!")[0] for p in consol["problemas"] if p["nivel"] == "ERROR"
                     and p["codigo"] in ("ARCHIVO_ILEGIBLE", "HOJA_NO_ENCONTRADA", "COLUMNAS_HALLAZGO", "COLUMNAS_ASIENTO", "SIN_VALOR_CALCULADO")}
        self.sin_leer = {mid for mid, info in consol["modulos"].items() if ilegibles.intersection(info["archivos"])}

    def nombre_esperado(self, m, tipo="excel"):
        return m["entregables"][tipo].format(EMPRESA=P.empresa_corta(self.emp), AAAA=self.anio, MMMAAAA="<MESAAAA>")

    def aplicados_de(self, m):
        pref = (m["prefijo_id"] or "") + "-"
        return sum(1 for i in self.bal["ids"] if pref != "-" and i.startswith(pref)) if self.bal else 0

    def estado_bloqueado(self, ref, base):
        return BLOQUEA if ref in self.bloquean and base in (PENDIENTE, PARCIAL) else base


def _obs_hallazgos(a, m, mid):
    if mid in a.sin_leer:
        return "No se pudieron leer sus hallazgos: revise los avisos del armado."
    hs = a.hallazgos_de.get(mid) or []
    if not hs:
        return "Sin hallazgos."
    c = Counter(h["estado"] for h in hs)
    partes = [f"{c[e]} {e}" for e in m["estados_permitidos"] if c[e]] + [f"{n} {e}" for e, n in c.items() if e not in m["estados_permitidos"]]
    return f"{_plural(len(hs), 'hallazgo', 'hallazgos')} ({', '.join(partes)})."


def _sin_archivo(a, ref, m, em):
    """(estado, observación) de un papel que no está en la carpeta, según lo que dice estado.json."""
    mid, est = m["id"], em.get("estado")
    if est == "NO_APLICA":
        return NO_APLICA, "No aplica: " + _fin(em.get("notas") or "sin motivo registrado")
    if est in ("COMPLETADO", "PARCIAL"):
        a.avisos.append(_p("PAPEL_FALTANTE", f"El estado de la empresa dice que {mid} está {est}, pero no hay archivo del papel {ref} en la carpeta.", mid))
        base = f"El estado del módulo es {est}, pero el archivo no está en la carpeta."
    elif est == "BLOQUEADO":
        base = "Bloqueado: " + _fin(em.get("notas") or "sin motivo registrado")
    elif em.get("insumos") == "SIN_INSUMOS":
        base = "Sin insumos mínimos: " + (", ".join(em.get("faltan_minimos") or []) or "no se indican") + "."
    elif em.get("insumos") == "PARCIAL":
        base = f"Insumos parciales (faltan: {', '.join(em.get('faltan_requeridos') or []) or 'no se indican'}); falta correr el módulo {mid}."
    elif est == "EN_CURSO":
        base = f"El módulo {mid} está en curso."
    elif not em:
        base = f"El módulo {mid} no figura en estado.json."
    else:
        base = f"Insumos listos; falta correr el módulo {mid}."
    return a.estado_bloqueado(ref, PENDIENTE), base


def _fila_modulo(a, ref):
    """Fila de un papel que produce un módulo (PT-* y NOTAS): existe en la carpeta, está incorporado al balance o falta."""
    m = a.por_ref[ref]
    mid, em = m["id"], a.modulos.get(m["id"]) or {}
    est, tipo = em.get("estado"), ("word" if ref == "NOTAS" else "excel")
    plantilla = m["entregables"][tipo]
    archivos = _buscar(a.carpeta, _prefijo(plantilla, a.anio), ".docx" if tipo == "word" else ".xlsx")
    fila = {"ref": ref, "modulo": mid, "hallazgos": [], "notas": [], "observacion": "", "ubicacion": a.nombre_esperado(m, tipo)}
    if archivos:
        por_periodo = m["modo"] == "por_periodo"
        if por_periodo:
            usados = []
            for periodo, grupo in C.papeles_por_periodo(archivos, m):
                if len(grupo) > 1:
                    donde = f" del período {periodo}" if periodo else " sin período en el nombre"
                    a.avisos.append(_p("VARIAS_VERSIONES", f"Hay {len(grupo)} archivos del papel {ref}{donde}: se usa el más reciente ({grupo[0].name}). "
                                       f"Los otros: {', '.join(p.name for p in grupo[1:])}", mid))
                usados.append(grupo[0])
            archivos = usados
            fila["ubicacion"] = "; ".join(p.name for p in archivos)
        else:
            fila["ubicacion"] = archivos[0].name
            if len(archivos) > 1:
                a.avisos.append(_p("VARIAS_VERSIONES", f"Hay {len(archivos)} archivos del papel {ref}: se usa el más reciente ({archivos[0].name}). "
                                   f"Los otros: {', '.join(p.name for p in archivos[1:])}", mid))
        fila["estado"] = a.estado_bloqueado(ref, PARCIAL) if est == "PARCIAL" else ELABORADO
        partes = []
        if m["hoja_hallazgos"]:
            partes.append(_obs_hallazgos(a, m, mid))
            fila["hallazgos"] = [str(h["id_hallazgo"]).strip() for h in a.hallazgos_de.get(mid, [])]
        if por_periodo:
            partes.append(_plural(len(archivos), "período", "períodos") + ".")
        n = a.aplicados_de(m)
        if n:
            partes.append(f"{_plural(n, 'asiento aplicado', 'asientos aplicados')} en el balance ajustado preliminar.")
        if est == "PARCIAL":
            partes.append("Parcial: " + _fin(em.get("notas") or "sin motivo registrado"))
        elif ref == "NOTAS" and est == "EN_CURSO":
            pass  # M9 arma este índice antes de registrar su estado: siempre se ve EN_CURSO a sí mismo, y la frase ya no sería cierta al entregarlo
        elif est in ("EN_CURSO", "PENDIENTE", "BLOQUEADO"):
            partes.append(f"El estado del módulo es {est}: confirme que el archivo esté completo.")
        elif est == "NO_APLICA":
            motivo = str(em.get("notas") or "sin motivo registrado").strip().rstrip(".")
            partes.append(f"El módulo figura como NO_APLICA ({motivo}) pero hay un archivo del papel: confirme cuál de los dos vale.")
            a.avisos.append(_p("NO_APLICA_CON_ARCHIVO", f"El módulo {mid} figura como NO_APLICA, pero hay un archivo del papel {ref} en la carpeta ({fila['ubicacion']}).", mid))
        if em.get("reejecutar"):
            partes.append("Cambiaron los insumos desde que se elaboró: conviene volver a correr el módulo.")
            fila["reejecutar"] = True
        if ref == "NOTAS":
            partes.append(_obs_marcadores(a, archivos[0], fila))
        fila["observacion"] = " ".join(partes)
        return fila
    if m["hoja_hallazgos"] and a.aplicados_de(m):
        fila["estado"] = ELABORADO
        fila["observacion"] = "El papel no está en la carpeta, pero sus asientos están incorporados en el balance ajustado (hoja Origen)."
        if est in ("COMPLETADO", "PARCIAL"):
            a.avisos.append(_p("PAPEL_FALTANTE", f"El estado de la empresa dice que {mid} está {est}, pero no hay archivo del papel {ref} en la carpeta.", mid))
        return fila
    fila["estado"], fila["observacion"] = _sin_archivo(a, ref, m, em)
    return fila


def _obs_marcadores(a, ruta, fila):
    try:
        cuenta = _contar_marcadores(ruta)
    except Exception as e:  # un Word dañado no tumba el índice: se avisa
        a.avisos.append(_p("NOTAS_ILEGIBLES", f"No se pudo leer {ruta.name} ({type(e).__name__}); no se contaron sus marcadores pendientes.", ruta.name))
        return "No se pudo leer el Word para contar sus marcadores pendientes."
    fila["marcadores"] = cuenta
    j, nd, pv, pe = (cuenta[k] for k in MARCADORES_NOTAS)
    partes = ([_plural(j, "juicio del contador", "juicios del contador") + " por resolver"] if j else []) + \
             ([_plural(nd, "dato no disponible", "datos no disponibles")] if nd else []) + \
             ([_plural(pv, "norma por verificar", "normas por verificar")] if pv else []) + \
             ([_plural(pe, "dato pendiente", "datos pendientes") + " de completar"] if pe else [])
    return ("Marcadores pendientes: " + ", ".join(partes) + ".") if partes else "El Word está sin marcadores pendientes."


def _fila_cuadre(a):
    ref, cu = "CUADRE", a.cuadre
    txt = Path(a.cuadre["_ruta"]).with_suffix(".txt") if cu else None
    fila = {"ref": ref, "modulo": None, "hallazgos": [], "notas": [], "ubicacion": "salida_cuadre.txt"}
    if cu is None:
        fila["estado"] = a.estado_bloqueado(ref, PENDIENTE)
        fila["observacion"] = "No se ha corrido el cuadre de notas (cuadre_notas.py): nada se da por terminado sin su OK."
        return fila
    fila["ubicacion"] = txt.name if txt.is_file() else Path(cu["_ruta"]).name
    revisar, resultado = cu["revisar"], cu["resultado"]
    fila["estado"] = ELABORADO if revisar == 0 else a.estado_bloqueado(ref, PARCIAL)
    fila["observacion"] = f"Resultado del cuadre: {resultado}."
    return fila


def _fila_bal(a):
    ref, m = "BAL", None
    archivos = _buscar(a.carpeta, "Balance_Ajustado_PRELIMINAR_", ".xlsx")
    fila = {"ref": ref, "modulo": None, "hallazgos": [], "notas": [], "ubicacion": A.nombre_balance_ajustado(a.emp)}
    if not archivos:
        fila["estado"] = a.estado_bloqueado(ref, PENDIENTE)
        fila["observacion"] = "No se ha generado el balance ajustado preliminar (aplicar_asientos.py)."
        return fila
    fila["ubicacion"] = archivos[0].name
    fila["estado"] = ELABORADO
    base = "PRELIMINAR: propuesta para revisión del contador, no es el balance definitivo."
    if a.bal:
        fila["hallazgos"] = list(dict.fromkeys(a.bal["ids"]))
        n, no = a.bal["aplicados"], a.bal["no_aplicados"]
        fila["observacion"] = f"{base} {_plural(n, 'asiento aplicado', 'asientos aplicados')} y {_plural(no, 'no aplicado', 'no aplicados')}."
    else:
        fila["observacion"] = f"{base} No se pudo leer su hoja Origen."
    return fila


def _documentos(a, tipos):
    if a.inventario is None:
        return None
    claves = {str(a.emp.get(k)) for k in ("id", "nit") if a.emp.get(k)}
    return [x["ruta_rel"] for x in a.inventario.get("archivos", []) if isinstance(x, dict) and str(x.get("empresa_nit")) in claves
            and (tipos & ({x.get("tipo")} | set(x.get("tipos") or []))) and x.get("ruta_rel")]


def _fila_recibida(a, ref, tipos, llego, no_llego):
    """Fila de un documento que manda la empresa (ficha, políticas, estados financieros): se ubica por el inventario de la recepción."""
    rutas = _documentos(a, tipos)
    fila = {"ref": ref, "modulo": None, "hallazgos": [], "notas": []}
    if rutas is None:
        fila["ubicacion"], fila["estado"] = NA, a.estado_bloqueado(ref, PENDIENTE)
        fila["observacion"] = "Sin el inventario de la recepción no se puede ubicar este documento."
    elif rutas:
        fila["ubicacion"], fila["estado"], fila["observacion"] = "; ".join(rutas), ELABORADO, llego(len(rutas))
    else:
        fila["ubicacion"], fila["estado"], fila["observacion"] = NA, a.estado_bloqueado(ref, PENDIENTE), no_llego
    return fila


def _relacionar(a, filas, partidas, sin_cifras):
    """Notas de cada papel y papeles/hallazgos de cada nota, por las cuentas que tocan los hallazgos y sus asientos."""
    por_nota = {p["id"]: [re.sub(r"\D", "", c) for c in p["cuentas"]] for p in partidas}
    ref_de = {m["id"]: m["ref_papel"] for m in a.reg["modulos"] if m["ref_papel"]}
    asientos_de = defaultdict(list)
    for s in a.consol["asientos"]:
        asientos_de[str(s["id_hallazgo"]).strip()].append(s)
    notas_de_ref, hallazgos_de_nota, papeles_de_nota = defaultdict(set), defaultdict(set), defaultdict(set)
    for h in a.consol["hallazgos"]:
        hid, ref = str(h["id_hallazgo"]).strip(), ref_de.get(h["_modulo"])
        codigos = [_codigo(h["cuenta"])] + [_codigo(s[k]) for s in asientos_de[hid] for k in ("Débito", "Crédito")]
        for pid, prefijos in por_nota.items():
            if any(_toca(c, prefijos) for c in codigos):
                hallazgos_de_nota[pid].add((ORDEN.index(ref) if ref in ORDEN else len(ORDEN), hid))
                if ref:
                    papeles_de_nota[pid].add(ref)
                    notas_de_ref[ref].add(pid)
    for s in a.consol["asientos"]:  # un asiento cuyo hallazgo no está en la matriz igual toca las notas de sus cuentas
        ref = ref_de.get(s.get("_modulo"))
        for pid, prefijos in por_nota.items():
            if ref and any(_toca(_codigo(s[k]), prefijos) for k in ("Débito", "Crédito")):
                papeles_de_nota[pid].add(ref)
                notas_de_ref[ref].add(pid)
    nota_de_id = {p["id"]: p["nota"] for p in partidas}
    for nota, refs in a.comp["soportes"].items():
        for pid in [p["id"] for p in partidas if p["nota"] == str(nota)] or [str(nota)]:
            for ref in refs if isinstance(refs, list) else []:
                papeles_de_nota[pid].add(ref)
                notas_de_ref[ref].add(pid)
                nota_de_id.setdefault(pid, str(nota))
    for f in filas:
        if not f["notas"]:
            f["notas"] = sorted({nota_de_id.get(pid, pid) for pid in notas_de_ref.get(f["ref"], ())}, key=_clave_nota)
    cuadre = (a.cuadre or {}).get("notas") or {}
    referencias = []
    for p in partidas:
        pid = p["id"]
        estado = (cuadre.get(pid) or {}).get("estado") if isinstance(cuadre.get(pid), dict) else None
        referencias.append({"nota": p["nota"], "titulo": p["titulo"], "cuentas": ", ".join(p["cuentas"]),
                            "papeles": sorted(papeles_de_nota.get(pid, ()), key=lambda r: ORDEN.index(r) if r in ORDEN else len(ORDEN)),
                            "hallazgos": [h for _, h in sorted(hallazgos_de_nota.get(pid, ()))],
                            "cuadre": estado if estado in ("OK", "REVISAR") else NA})
    for s in sin_cifras:
        referencias.append({"nota": s["nota"], "titulo": s["titulo"], "cuentas": SIN_CIFRAS, "hallazgos": [], "cuadre": NO_APLICA,
                            "papeles": sorted(papeles_de_nota.get(s["nota"], ()), key=lambda r: ORDEN.index(r) if r in ORDEN else len(ORDEN))})
    return sorted(referencias, key=lambda r: _clave_nota(r["nota"]))


def _pendientes(a, filas, referencias):
    """Lista de lo que falta para presentar: papeles sin elaborar, cuadre, asientos por decidir, marcadores de las notas y lo que agregue el agente."""
    pend, por_fila = [], {f["ref"]: f for f in filas}

    def agregar(etiqueta, que, por_que, bloquea, responsable=NA, norma=POR_VERIFICAR):
        pend.append({"ref": etiqueta, "que_falta": que, "por_que": por_que, "norma": norma, "responsable": responsable, "bloquea": SI if bloquea else NO})

    for f in filas:
        if f["ref"] == "CUADRE" or f["estado"] not in (PENDIENTE, BLOQUEA, PARCIAL):
            continue
        agregar(f["ref"], f"{f['ref']} {f['papel']}", f["observacion"], f["ref"] in a.bloquean or f["estado"] == BLOQUEA, f["responsable"])
    for f in filas:
        if f.get("reejecutar"):
            agregar(f["ref"], f"{f['ref']} {f['papel']}: volver a correr el módulo", "Cambiaron los insumos después de elaborar el papel: conviene volver a correr el módulo.",
                    f["ref"] in a.bloquean, f["responsable"])
    cu = por_fila["CUADRE"]
    if a.cuadre is None:
        agregar("CUADRE", "Cuadre de notas sin correr", "Corra cuadre_notas.py contra el balance ajustado: el script de cuadre manda y nada se da por terminado sin su OK.",
                "CUADRE" in a.bloquean, cu["responsable"])
    elif a.cuadre["revisar"]:
        agregar("CUADRE", f"Cuadre de notas con {a.cuadre['revisar']} punto(s) en REVISAR",
                "El script de cuadre manda: nada se da por terminado sin su OK. Se corrige la nota o se explica la diferencia como [JUICIO DEL CONTADOR].",
                "CUADRE" in a.bloquean, cu["responsable"])
    propuestos = sum(1 for s in a.consol["asientos"] if s.get("Estado") == "PROPUESTO")
    if propuestos:
        aplicados = a.bal["aplicados"] if a.bal else 0
        ya = f"{aplicados} ya aplicado{'' if aplicados == 1 else 's'} en el balance ajustado preliminar" if a.bal else "ninguno aplicado: no hay balance ajustado"
        agregar("ASIENTOS", f"{propuestos} {'asiento' if propuestos == 1 else 'asientos'} PROPUESTO sin decisión del contador",
                f"{ya}. La IA propone; el contador decide y firma. Un asiento PROPUESTO no ordena contabilizar nada.", True)
    presuntas = sum(1 for h in a.consol["hallazgos"] if h["estado"] == "PRESUNTA")
    if presuntas:
        agregar("PRESUNTAS", f"{_plural(presuntas, 'hallazgo', 'hallazgos')} PRESUNTA sin decisión del contador",
                "Sin asiento propuesto: el contador decide si corresponde ajustar, revelar o descartar. La IA propone; el contador decide y firma.", False)
    mk = (por_fila["NOTAS"].get("marcadores") or {})
    for clave, etiqueta, que, por_que, bloquea in (
            ("JUICIO DEL CONTADOR", "JUICIOS", ("juicio del contador", "juicios del contador"), "Diferencias o estimaciones de criterio que solo el contador resuelve y firma.", True),
            ("NO DISPONIBLE", "NO_DISPONIBLES", ("dato no disponible", "datos no disponibles"), "Datos que la información recibida no trae: se consiguen o se justifica su ausencia.", True),
            ("POR VERIFICAR", "NORMAS", ("norma por verificar", "normas por verificar"), "Normas citadas que aún no se contrastaron con su fuente oficial.", False),
            ("PENDIENTE", "PENDIENTES", ("dato pendiente", "datos pendientes"), "Partes de las notas que quedaron por completar.", True)):
        n = mk.get(clave, 0)
        if n:
            agregar(etiqueta, f"{_plural(n, *que)}{' por resolver' if clave == 'JUICIO DEL CONTADOR' else ''} en las notas", por_que, bloquea, por_fila["NOTAS"]["responsable"])
    for x in a.comp["pendientes"]:
        if not isinstance(x, dict) or not x.get("que_falta"):
            a.avisos.append(_p("COMPLEMENTO_INVALIDO", "Un pendiente del complemento no trae «que_falta»; se ignora.", "indice_complemento.json"))
            continue
        b = x.get("bloquea")
        b = SI if b is True or str(b).strip().lower() in ("sí", "si", "true") else NO if b is False or str(b).strip().lower() in ("no", "false") else NA
        pend.append({"ref": str(x["que_falta"]), "que_falta": str(x["que_falta"]), "por_que": str(x.get("por_que") or NA), "norma": str(x.get("norma") or POR_VERIFICAR),
                     "responsable": str(x.get("responsable") or NA), "bloquea": b})
    return sorted(pend, key=lambda p: p["bloquea"] != SI)  # estable: primero lo que bloquea, cada grupo en el orden en que se armó


def construir(carpeta, anio=None, cifras=None, cuadre=None, complemento=None, inventario=None):
    """Arma el índice en memoria (no escribe nada). Devuelve filas, referencias, pendientes, avisos, empresa, corte y año."""
    carpeta = Path(carpeta)
    try:
        estado = E.cargar_estado(carpeta)
    except E.EstadoError as e:
        raise ValueError(str(e)) from e
    reg, avisos = P.cargar_registro(), []
    consol = C.consolidar(carpeta, incluir_p9=True, registro=reg)
    avisos += [p for p in consol["problemas"] if p["codigo"] not in ("PAPEL_FALTANTE", "VARIAS_VERSIONES")]
    cifras_json = _leer_json(cifras or carpeta / "cifras_notas.json", "CIFRAS_ILEGIBLES", avisos)
    partidas, sin_cifras = _partidas(cifras_json)
    if cifras_json is None or not (partidas or sin_cifras):
        avisos.append(_p("SIN_CIFRAS_NOTAS", "No hay cifras de las notas (cifras_notas.json): no se pueden relacionar las notas con papeles y hallazgos.", "cifras_notas.json"))
    anio = _anio(anio, consol["corte"], cifras_json)
    ruta_cuadre = Path(cuadre or carpeta / "salida_cuadre.json")
    cu = _leer_json(ruta_cuadre, "CUADRE_ILEGIBLE", avisos)
    if not isinstance(cu, dict):
        cu = None
        avisos.append(_p("SIN_CUADRE", "No hay resultado del cuadre (salida_cuadre.json): las notas quedan sin su OK/REVISAR hasta correr cuadre_notas.py.", "salida_cuadre.json"))
    else:
        notas_cu = cu.get("notas") if isinstance(cu.get("notas"), dict) else {}
        revisar = cu.get("revisar") if isinstance(cu.get("revisar"), int) and not isinstance(cu.get("revisar"), bool) \
            else sum(1 for n in notas_cu.values() if isinstance(n, dict) and n.get("estado") == "REVISAR")
        cu = {"notas": notas_cu, "revisar": revisar, "_ruta": str(ruta_cuadre),
              "resultado": str(cu.get("resultado") or ("TODO CUADRA" if revisar == 0 else f"{revisar} punto(s) en REVISAR"))}
    inv_ruta = Path(inventario or carpeta.parent / "_recepcion" / "inventario.json")
    inv = _leer_json(inv_ruta, "INVENTARIO_ILEGIBLE", avisos)
    if inv is not None and not isinstance(inv, dict):
        avisos.append(_p("INVENTARIO_ILEGIBLE", f"{inv_ruta.name} no tiene la estructura de la recepción; se trata como si no existiera.", inv_ruta.name))
        inv = None
    elif inv is None and not inv_ruta.is_file():
        avisos.append(_p("SIN_INVENTARIO", "No se encontró _recepcion/inventario.json junto a la carpeta de la empresa: no se pueden ubicar la ficha, "
                         "las políticas ni los estados financieros que envió la empresa.", "inventario.json"))
    comp = _complemento(complemento or carpeta / "indice_complemento.json", avisos)
    bal = None
    balances = _buscar(carpeta, "Balance_Ajustado_PRELIMINAR_", ".xlsx")
    if balances:
        try:
            bal = _leer_balance_ajustado(balances[0])
        except Exception as e:
            avisos.append(_p("BALANCE_AJUSTADO_ILEGIBLE", f"No se pudo leer {balances[0].name} ({type(e).__name__}): no se cuentan sus asientos aplicados.", balances[0].name))
    a = _Armado(carpeta, anio, estado, reg, consol, bal, cu, inv, comp, avisos)
    fabrica = {"CUADRE": lambda: _fila_cuadre(a), "BAL": lambda: _fila_bal(a),
               "FICHA": lambda: _fila_recibida(a, "FICHA", {"ficha_empresa"}, lambda n: "Ficha de la empresa recibida.", "No llegó la ficha de la empresa."),
               "POL": lambda: _fila_recibida(a, "POL", set(reg["politicas"]) | {"manual_politicas"},
                                              lambda n: f"{_plural(n, 'documento', 'documentos')} de políticas contables recibido{'' if n == 1 else 's'}.",
                                              "No llegaron políticas contables; los módulos que dependen de ellas declaran su criterio por defecto en la hoja Lectura."),
               "EEFF": lambda: _fila_recibida(a, "EEFF", {"estados_financieros"}, lambda n: "Llegaron estados financieros; el contador confirma si son los definitivos.",
                                              "No llegaron estados financieros.")}
    filas = []
    for n, ref in enumerate(ORDEN, 1):
        f = fabrica[ref]() if ref in fabrica else _fila_modulo(a, ref)
        f.update({"n": n, "papel": NOMBRE_PAPEL[ref], "responsable": str(comp["responsables"].get(ref) or NA)})
        filas.append(f)
    referencias = _relacionar(a, filas, partidas, sin_cifras)
    pendientes = _pendientes(a, filas, referencias)
    emp = a.emp
    return {"carpeta": str(carpeta), "empresa": {"nit": emp.get("nit"), "dv": emp.get("dv"), "razon_social": emp.get("razon_social")},
            "corte": consol["corte"] or (cifras_json.get("corte") if isinstance(cifras_json, dict) and cifras_json.get("corte") else NA),
            "anio": anio, "filas": filas, "referencias": referencias, "pendientes": pendientes, "avisos": avisos, "hay_cifras": bool(partidas or sin_cifras),
            "decisiones": {"asientos": sum(1 for s in consol["asientos"] if s.get("Estado") == "PROPUESTO"),
                           "presuntas": sum(1 for h in consol["hallazgos"] if h["estado"] == "PRESUNTA"),
                           "juicios": (next(f for f in filas if f["ref"] == "NOTAS").get("marcadores") or {}).get("JUICIO DEL CONTADOR", 0),
                           "revisar": cu["revisar"] if cu else 0}}


def _anio(anio, corte, cifras):
    if anio not in (None, ""):
        a = str(anio).strip()
        if not re.fullmatch(r"\d{4}", a):
            raise ValueError(f"El año debe tener cuatro dígitos (por ejemplo 2026): {anio}")
        return a
    for c in (corte, cifras.get("corte") if isinstance(cifras, dict) else None):
        m = re.match(r"\s*(\d{4})", str(c or ""))
        if m:
            return m.group(1)
    raise ValueError("No se pudo deducir el año del cierre desde los papeles ni desde las cifras de las notas: indique el año (opción --anio AAAA).")


# ------------------------------------------------------------------ escritura del Excel
def _limpio(v):
    """Texto seguro para el entregable: sin raya larga, sin caracteres de control, sin marcadores ni llaves que no sean los oficiales
    (los datos de terceros, como nombres de archivo o cargos, pueden traerlos)."""
    if not isinstance(v, str):
        return v
    t = ILLEGAL_CHARACTERS_RE.sub("", v).replace(RAYA, "-")
    t = V.RE_MARCADOR.sub(lambda m: m.group(0) if m.group(0).strip("[]") in V.MARCADORES_OFICIALES else "(" + m.group(0)[1:-1] + ")", t)
    return V.RE_LLAVES.sub(lambda m: "(" + m.group(0)[1:-1] + ")", t)


def _limpias(filas):
    """Las filas de una tabla con todos sus textos ya limpios: se limpia antes de escribir, porque openpyxl rechaza los caracteres de control."""
    return [[_limpio(v) for v in fila] for fila in filas]


def _como_texto(ws, fondos=None):
    """Todo texto va como texto (un dato que empieza por «=» no es una fórmula) y los estados llevan su color."""
    from openpyxl.styles import PatternFill
    for fila in ws.iter_rows():
        for c in fila:
            if isinstance(c.value, str):
                c.value = _limpio(c.value)
                if c.value.startswith("="):
                    c.data_type = "s"
                if fondos and c.row > P.FILA_ENCABEZADO and c.value in fondos:
                    c.fill = PatternFill("solid", fgColor=fondos[c.value])


def _titulo(ws, nombre, res):
    P.escribir_titulo(ws, "ÍNDICE DEL EXPEDIENTE DE CIERRE", f"{res['anio']} · {nombre}", res["empresa"], res["corte"])


def _lista(valores, vacio=None):
    return ", ".join(valores) if valores else vacio


def _hoja_indice(wb, res):
    ws = wb.create_sheet("Indice")
    _titulo(ws, "Índice", res)
    enc = ["N.°", "Papel de trabajo", "Referencia", "Responsable (cargo, según las políticas)", "Estado", "Ubicación (nombre de archivo esperado)",
           "Hallazgos relacionados", "Notas relacionadas", "Observación"]
    filas = [[f["n"], f["papel"], f["ref"], f["responsable"], f["estado"], f["ubicacion"], _lista(f["hallazgos"]), _lista(f["notas"]), f["observacion"]]
             for f in res["filas"]]
    P.escribir_tabla(ws, enc, _limpias(filas))
    fin = P.FILA_ENCABEZADO + len(filas)
    reglas = ["Cómo se clasifica el estado de cada fila (reglas del método):",
              "ELABORADO: el papel existe en la carpeta de la empresa, o sus asientos ya están incorporados en el balance ajustado preliminar (hoja Origen).",
              "PARCIAL: el módulo terminó con insumos incompletos; la observación dice qué faltó.",
              "PENDIENTE: el papel no existe todavía; la observación dice si faltan insumos o si solo falta correr el módulo.",
              "BLOQUEA PRESENTACIÓN: falta un papel del que depende presentar los estados financieros (por defecto PT-P9, PT-F, NOTAS, CUADRE, BAL y EEFF; el agente puede cambiar la lista).",
              "NO APLICA: quedó constancia de por qué el papel no corresponde a esta empresa.",
              "Lo que no consta en la carpeta queda como [NO DISPONIBLE]; nada se inventa. Toda norma sin verificar queda como [POR VERIFICAR].",
              P.LEYENDA_IA]
    s = P.estilos()
    for i, t in enumerate(reglas):
        ws.cell(fin + 2 + i, 1, t).font = s["negrita"] if i == 0 else s["normal"]
    fila = fin + 3 + len(reglas)
    if res["avisos"]:
        ws.cell(fila, 1, "Avisos del armado del índice:").font = s["negrita"]
        for i, av in enumerate(res["avisos"], 1):
            ws.cell(fila + i, 1, _limpio(f"{av['codigo']}: {av['mensaje']}")).font = s["normal"]
    _como_texto(ws, FONDO_ESTADO)


def _hoja_referencias(wb, res):
    ws = wb.create_sheet("Referencias_cruzadas")
    _titulo(ws, "Referencias cruzadas de las notas", res)
    enc = ["Nota", "Título", "Cuentas", "Papel de trabajo que la soporta", "Hallazgos", "Resultado del cuadre (OK/REVISAR)"]
    filas = [[r["nota"], r["titulo"], r["cuentas"], _lista(r["papeles"], NA), _lista(r["hallazgos"], "Ninguno registrado"), r["cuadre"]] for r in res["referencias"]]
    if not filas:
        filas = [["[NO DISPONIBLE]: no hay cifras_notas.json" if not res["hay_cifras"] else "[NO DISPONIBLE]: las cifras de las notas no traen ninguna nota"]]
    P.escribir_tabla(ws, enc, _limpias(filas))
    _como_texto(ws, FONDO_RESULTADO)


def _hoja_pendientes(wb, res):
    ws = wb.create_sheet("Pendientes_para_presentar")
    _titulo(ws, "Pendientes para presentar", res)
    enc = ["Qué falta", "Por qué (norma o numeral de política)", "Norma", "Responsable (cargo)", "¿Bloquea la presentación?"]
    filas = [[p["que_falta"], p["por_que"], p["norma"], p["responsable"], p["bloquea"]] for p in res["pendientes"]] or [["Ningún pendiente registrado"]]
    P.escribir_tabla(ws, enc, _limpias(filas))
    _como_texto(ws, FONDO_RESULTADO)


def escribir_indice(res, ruta):
    """Escribe el Excel del índice. Se arma aparte, se valida con las reglas del método y solo entonces reemplaza al archivo anterior."""
    ruta = Path(ruta)
    if ruta.is_dir():
        raise ValueError(f"La ruta de salida es una carpeta, no un archivo: {ruta}. Indique el nombre del archivo, por ejemplo {ruta / 'Indice_Expediente_Cierre.xlsx'}.")
    if ruta.suffix.lower() != ".xlsx":
        raise ValueError(f"La ruta de salida debe terminar en .xlsx (el índice es un Excel): {ruta}")

    def escribir(destino):
        import openpyxl
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        _hoja_indice(wb, res)
        _hoja_referencias(wb, res)
        _hoja_pendientes(wb, res)
        wb.save(destino)
    return P._guardar_con_validacion(ruta, escribir, "M9")


# ------------------------------------------------------------------ resumen y línea de comandos
def resumen(res, destino):
    """(las cinco líneas del resumen, el mismo contenido para --json)."""
    elaborados = [f["ref"] for f in res["filas"] if f["estado"] == ELABORADO]
    bloquean = list(dict.fromkeys(p["ref"] for p in res["pendientes"] if p["bloquea"] == SI))  # cada papel una sola vez
    n_bloquean = sum(1 for p in res["pendientes"] if p["bloquea"] == SI)
    redaccion = {"asientos": ("asiento PROPUESTO", "asientos PROPUESTO"), "presuntas": ("hallazgo PRESUNTA", "hallazgos PRESUNTA"),
                 "juicios": ("juicio del contador en las notas", "juicios del contador en las notas"),
                 "revisar": ("punto del cuadre en REVISAR", "puntos del cuadre en REVISAR")}
    decidir = [_plural(n, *redaccion[k]) for k, n in res["decisiones"].items() if n]
    lineas = [f"Papeles elaborados: {len(elaborados)} de {len(res['filas'])}" + (f" ({', '.join(elaborados)})" if elaborados else ""),
              f"Pendientes: {len(res['pendientes'])} ({_plural(n_bloquean, 'bloquea', 'bloquean')} la presentación)",
              "Bloquean la presentación: " + (", ".join(bloquean) or "ninguno"),
              "El contador debe decidir: " + ("; ".join(decidir) or "nada registrado todavía"),
              f"Archivo: {destino}" + (f" ({_plural(len(res['avisos']), 'aviso', 'avisos')} del armado al pie de la hoja Indice)" if res["avisos"] else "")]
    datos = {"anio": res["anio"], "archivo": str(destino), "total_papeles": len(res["filas"]), "elaborados": elaborados,
             "pendientes": [p["que_falta"] for p in res["pendientes"]], "bloquean": bloquean, "avisos": [f"{a['codigo']}: {a['mensaje']}" for a in res["avisos"]]}
    return lineas, datos


def main(argv=None):
    ap = argparse.ArgumentParser(description="Arma el índice del expediente de cierre de una empresa a partir de lo que hay en su carpeta.")
    ap.add_argument("carpeta", help="Carpeta de la empresa (la que tiene estado.json)")
    ap.add_argument("--anio", help="Año del cierre (AAAA); si no se indica sale del corte de los papeles o de las cifras")
    ap.add_argument("--salida", help="Archivo de salida (por defecto Indice_Expediente_Cierre_<AAAA>.xlsx en la carpeta de la empresa)")
    ap.add_argument("--cifras", help="JSON de cifras por nota (por defecto cifras_notas.json en la carpeta)")
    ap.add_argument("--cuadre", help="JSON del resultado del cuadre (por defecto salida_cuadre.json en la carpeta)")
    ap.add_argument("--complemento", help="JSON con responsables, papeles que bloquean, soportes y pendientes (por defecto indice_complemento.json)")
    ap.add_argument("--inventario", help="inventario.json de la recepción (por defecto _recepcion/inventario.json junto a la carpeta)")
    ap.add_argument("--json", action="store_true", help="Resumen en JSON en vez de las cinco líneas")
    a = ap.parse_args(argv)
    try:
        res = construir(a.carpeta, a.anio, a.cifras, a.cuadre, a.complemento, a.inventario)
        destino = Path(a.salida) if a.salida else Path(a.carpeta) / P.nombre_entregable("M9", "excel", res["empresa"], anio=res["anio"])
        escribir_indice(res, destino)
    except (ValueError, OSError) as e:
        print(sin_raya(f"ERROR: {e}"), file=sys.stderr)
        return 2
    lineas, datos = resumen(res, destino)
    print(sin_raya(json.dumps(datos, ensure_ascii=False, indent=1)) if a.json else sin_raya("\n".join(lineas)))
    return 0


if __name__ == "__main__":
    for _flujo in (sys.stdout, sys.stderr):  # en Windows la consola usa cp1252 y un «→» o un «−» detendría el script; python -I ignora PYTHONUTF8
        _flujo.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
