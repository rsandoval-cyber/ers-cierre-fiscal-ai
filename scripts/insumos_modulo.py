# -*- coding: utf-8 -*-
"""Qué archivos usa un módulo del cierre para una empresa, qué le falta y con qué parámetros corre.

Es lo primero que ejecuta cada agente. Junta en una sola respuesta lo que la recepción dejó en el inventario (_recepcion/inventario.json),
lo que el módulo exige en modulos.json, los papeles que ya entregaron los módulos previos y los parámetros vigentes (materialidad, corte,
grupo NIIF...). El agente no busca archivos ni adivina rutas: usa lo que este script le entrega y declara lo que falta.

Uso:
  python insumos_modulo.py <carpeta_empresa> --modulo P2 [--json]

Qué entrega:
  requeridos / minimos   grupos de insumos; un grupo con varias alternativas se cumple con cualquiera (balance_prueba_terceros, o
                         politica_cxc_deterioro | manual_politicas). Cada grupo dice LISTO o FALTA y trae los archivos con su ruta.
  opcionales             insumos que mejoran el módulo pero no lo detienen.
  puede_correr           los insumos mínimos están completos. completo: además están todos los requeridos.
  previos                papeles de los módulos de los que depende (depende) o que usa si existen (usa_si_existe).
  parametros             parametros_cierre.py: cada valor con su fuente (registrado, DEFECTO DEL MÉTODO o PENDIENTE).
  periodos               solo en BANCOS: libro y extracto de cada mes, y cuáles meses están completos.
  avisos                 cosas que el contador debe saber (varios archivos para un mismo insumo, un archivo que ya no está...).
Los insumos que genera el propio pipeline se buscan en la carpeta de la empresa: la matriz consolidada (consolidar_matriz.py) y el balance
ajustado preliminar (aplicar_asientos.py).
Códigos de salida: 0 el módulo puede correr; 1 no puede (faltan insumos mínimos, la respuesta se imprime igual); 2 error de uso o de datos.
"""
import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # con python -I la carpeta del script no entra sola al path

import estado_empresa as E
import parametros_cierre as PC
import recepcion as R

ORDEN_CONFIANZA = {"alta": 0, "media": 1, "baja": 2}
# Insumos que no los envía la empresa sino que los deja el pipeline en la carpeta de la empresa: (patrón del archivo, cómo se genera).
GENERADOS = {
    "matriz_hallazgos": ("Matriz_Hallazgos_Consolidada_*.xlsx", "python scripts/consolidar_matriz.py <carpeta_empresa>"),
    "balance_ajustado": ("Balance_Ajustado_PRELIMINAR_*.xlsx", "python scripts/aplicar_asientos.py <balance> <matriz_consolidada>"),
}
# Insumos que llegan en serie (uno por mes, por cuenta, por declaración): tener varios es lo normal y no se avisa.
EN_SERIE = {"libro_bancos", "extracto_bancario", "fe_emitidos", "fe_recibidos", "fe_riesgo_fiscal", "fe_hoja_trabajo_iva", "declaracion_iva_300",
            "declaracion_renta", "declaracion_retefuente", "declaracion_ica", "exogena", "otro_tributario", "comprobantes_detallados",
            "auxiliar_caja_general", "auxiliar_contable", "respuestas_circularizacion", "pagos_cobros_posteriores", "notas_credito_posteriores",
            "nomina_libro", "acta_asamblea"}


class InsumosError(Exception):
    """Error de uso o de datos: el mensaje es para el contador, dice qué pasó y qué hacer."""


# ------------------------------------------------------------------ lectura
def _inventario(carpeta):
    ruta = Path(carpeta).resolve().parent / "_recepcion" / "inventario.json"
    try:
        inv = json.loads(ruta.read_text(encoding="utf-8"))
    except FileNotFoundError:
        raise InsumosError(f"No encuentro el inventario de la recepción ({ruta}). Corra primero la recepción (recepcion.py) sobre la carpeta con la información.") from None
    except (OSError, ValueError) as e:
        raise InsumosError(f"El inventario de la recepción no se puede leer ({ruta}): {e}. Corra de nuevo la recepción (recepcion.py).") from None
    if not isinstance(inv, dict):
        raise InsumosError(f"El inventario de la recepción ({ruta}) tiene una estructura que no reconozco. Corra de nuevo la recepción (recepcion.py).")
    return inv


def _ruta_del_archivo(a, inv, carpeta):
    """Primera ruta que existe: la absoluta del inventario, la relativa a la carpeta cargada o la relativa a la carpeta que contiene _Cierre_Salidas."""
    rel = a.get("ruta_rel")
    candidatas = [a.get("ruta_abs")]
    if rel:
        candidatas += [Path(inv.get("carpeta") or "") / rel, Path(carpeta).resolve().parent.parent / rel]
    for c in candidatas:
        if c and Path(c).is_file():
            return str(Path(c).resolve())
    return None


def _entrada(a, ruta, origen="recibido"):
    tipos = list(a.get("tipos") or ([a["tipo"]] if a.get("tipo") else []))
    return {"id": a.get("id"), "nombre": a.get("nombre") or Path(ruta).name, "tipo": a.get("tipo") or (tipos[0] if tipos else None), "tipos": tipos,
            "ruta_abs": ruta, "ruta_rel": a.get("ruta_rel"), "periodo": a.get("periodo"), "periodos_datos": list(a.get("periodos_datos") or []),
            "confianza": a.get("confianza"), "anio": a.get("anio"), "bytes": a.get("bytes"), "origen": origen}


def _archivos_de_la_empresa(inv, empresa, carpeta, tipos_pedidos):
    """({tipo: [entradas ordenadas]}, avisos). Solo archivos de la empresa y de los tipos que el módulo pide."""
    claves = {str(empresa.get(k)) for k in ("id", "nit") if empresa.get(k)}
    por_tipo, ausentes = {}, []
    candidatos = [a for a in inv.get("archivos", []) if isinstance(a, dict) and str(a.get("empresa_nit")) in claves]
    for a in sorted(candidatos, key=lambda a: (ORDEN_CONFIANZA.get(a.get("confianza"), 3), -(a.get("anio") or 0), -(a.get("bytes") or 0), str(a.get("id")))):
        tipos = [t for t in (a.get("tipos") or [a.get("tipo")]) if t in tipos_pedidos]
        if not tipos:
            continue
        ruta = _ruta_del_archivo(a, inv, carpeta)
        if ruta is None:
            ausentes.append(a)
            continue
        entrada = _entrada(a, ruta)
        for t in tipos:
            por_tipo.setdefault(t, []).append(entrada)
    avisos = [f"El archivo {a.get('nombre')} ({a.get('id')}) figura en el inventario pero ya no está en su ruta. Si lo movió o lo cambió, "
              "corra de nuevo la recepción (recepcion.py)." for a in ausentes]
    return por_tipo, avisos


def _generados(carpeta, tipos_pedidos):
    resultado = {}
    for tipo, (patron, _) in GENERADOS.items():
        if tipo not in tipos_pedidos:
            continue
        encontrados = sorted((p for p in Path(carpeta).glob(patron) if p.is_file()), key=lambda p: p.stat().st_mtime, reverse=True)
        resultado[tipo] = [_entrada({"id": None, "nombre": p.name, "tipo": tipo, "tipos": [tipo], "bytes": p.stat().st_size}, str(p.resolve()), origen="generado")
                           for p in encontrados]
    return resultado


# ------------------------------------------------------------------ armado de la respuesta
def _grupo(alternativas, por_tipo, generados):
    archivos, vistos = [], set()
    for t in alternativas:
        for e in por_tipo.get(t, []) + generados.get(t, []):
            clave = (e["origen"], e["ruta_abs"])
            if clave not in vistos:
                vistos.add(clave)
                archivos.append(dict(e, cubre=[x for x in alternativas if x in e["tipos"]]))
    g = {"alternativas": list(alternativas), "estado": "LISTO" if archivos else "FALTA", "archivos": archivos}
    if not archivos:
        como = [GENERADOS[t][1] for t in alternativas if t in GENERADOS]
        if como:
            g["como_generarlo"] = "; ".join(como)
    return g


def _previos(modulo, datos, carpeta, nombres):
    estados = datos["modulos"]
    filas = []
    for relacion, ids in (("depende", modulo["depende_de"]), ("usa_si_existe", modulo["usa_si_existe"])):
        for mid in ids:
            m = estados.get(mid) or {}
            entregables = []
            for nombre in m.get("entregables") or []:
                if isinstance(nombre, str):
                    ruta = (Path(carpeta) / nombre).resolve()
                    entregables.append({"nombre": nombre, "ruta_abs": str(ruta), "existe": ruta.is_file()})
            filas.append({"modulo": mid, "nombre": nombres.get(mid, ""), "relacion": relacion, "estado": m.get("estado") or "PENDIENTE",
                          "entregables": entregables})
    return filas


def _periodos_bancos(por_tipo):
    meses, sin_periodo = {}, []
    for clave, tipo in (("libros", "libro_bancos"), ("extractos", "extracto_bancario")):
        for e in por_tipo.get(tipo, []):
            if not e["periodo"]:
                sin_periodo.append(e)
                continue
            meses.setdefault(e["periodo"], {"periodo": e["periodo"], "libros": [], "extractos": []})[clave].append(e)
    periodos = [dict(m, completo=bool(m["libros"] and m["extractos"])) for _, m in sorted(meses.items())]
    return periodos, sin_periodo


def insumos(carpeta, modulo_id):
    modulos = R.cargar_modulos()
    modulo = next((m for m in modulos if m["id"] == modulo_id), None)
    if modulo is None:
        raise InsumosError(f"Módulo desconocido: {modulo_id}. Los módulos son: {', '.join(m['id'] for m in modulos)}.")
    try:
        datos = E.cargar_estado(carpeta)
    except E.EstadoError as e:
        raise InsumosError(str(e)) from None
    empresa = datos["empresa"]
    inv = _inventario(carpeta)
    grupos_req, grupos_min = modulo["requiere"], modulo["minimo"]
    tipos_pedidos = {t for g in grupos_req + grupos_min for t in g} | set(modulo["opcional"])
    por_tipo, avisos = _archivos_de_la_empresa(inv, empresa, carpeta, tipos_pedidos)
    generados = _generados(carpeta, tipos_pedidos)
    for tipo in sorted(t for g in grupos_req + grupos_min for t in g):
        if tipo not in EN_SERIE and len(por_tipo.get(tipo, [])) > 1:
            lista = por_tipo[tipo]
            aviso = (f"La recepción asignó {len(lista)} archivos al insumo {tipo}: se usa {lista[0]['nombre']} (el de mayor confianza y año) y los otros son "
                     f"{', '.join(e['nombre'] for e in lista[1:])}. Si no es el correcto, indíquelo.")
            if aviso not in avisos:
                avisos.append(aviso)
    requeridos = [_grupo(g, por_tipo, generados) for g in grupos_req]
    minimos = [_grupo(g, por_tipo, generados) for g in grupos_min]
    faltan = lambda grupos: [" | ".join(g["alternativas"]) for g in grupos if g["estado"] == "FALTA"]
    anio = next((e.get("anio_probable") for e in inv.get("empresas", []) if isinstance(e, dict) and str(e.get("id")) == str(empresa.get("id"))), None)
    try:
        parametros = PC.vigentes(carpeta, anio_probable=anio)
    except PC.ParametroError as e:
        raise InsumosError(str(e)) from None
    r = {"modulo": modulo_id, "nombre": modulo["nombre"], "empresa": empresa, "puede_correr": not faltan(minimos), "completo": not faltan(requeridos),
         "faltan_minimos": faltan(minimos), "faltan_requeridos": faltan(requeridos), "requeridos": requeridos, "minimos": minimos,
         "opcionales": [{"tipo": t, "archivos": por_tipo.get(t, []) + generados.get(t, [])} for t in modulo["opcional"]],
         "previos": _previos(modulo, datos, carpeta, {m["id"]: m["nombre"] for m in modulos}), "parametros": parametros, "avisos": avisos}
    if modulo_id == "BANCOS":
        r["periodos"], r["sin_periodo"] = _periodos_bancos(por_tipo)
    return r


# ------------------------------------------------------------------ línea de comandos
def _lineas_grupo(g):
    lineas = [f"  [{g['estado']}] " + " | ".join(g["alternativas"])]
    for a in g["archivos"]:
        lineas.append(f"      {a['nombre']} ({a['origen']}, {a['confianza'] or 'sin confianza'}): {a['ruta_abs']}")
    if g.get("como_generarlo"):
        lineas.append(f"      Se genera con: {g['como_generarlo']}")
    return lineas


def texto(r):
    emp = r["empresa"]
    lineas = [f"Insumos del módulo {r['modulo']}: {r['nombre']}", f"Empresa: {emp.get('razon_social') or 'PENDIENTE'} (NIT {emp.get('nit') or 'PENDIENTE'})",
              "Puede correr: " + ("SÍ" if r["puede_correr"] else "NO, faltan los insumos mínimos: " + "; ".join(r["faltan_minimos"])),
              "Insumos completos: " + ("SÍ" if r["completo"] else "NO, falta: " + "; ".join(r["faltan_requeridos"])), ""]
    if r["requeridos"]:
        lineas.append("Requeridos:")
        lineas += [x for g in r["requeridos"] for x in _lineas_grupo(g)]
    if r["minimos"]:
        lineas.append("Mínimos para correr:")
        lineas += [x for g in r["minimos"] for x in _lineas_grupo(g)]
    if r["opcionales"]:
        lineas.append("Opcionales:")
        for o in r["opcionales"]:
            lineas.append(f"  {o['tipo']}: " + ("; ".join(f"{a['nombre']} ({a['ruta_abs']})" for a in o["archivos"]) or "no llegó"))
    for p in r.get("periodos", []):
        lineas.append(f"Mes {p['periodo']}: " + ("completo" if p["completo"] else "incompleto") + f" ({len(p['libros'])} libro, {len(p['extractos'])} extracto)")
    if r["previos"]:
        lineas.append("Papeles de módulos previos:")
        for p in r["previos"]:
            papeles = "; ".join(e["ruta_abs"] + ("" if e["existe"] else " (no está)") for e in p["entregables"]) or "sin papeles"
            lineas.append(f"  {p['modulo']} ({p['relacion']}) {p['estado']}: {papeles}")
    lineas.append("Parámetros (nombre | valor | fuente):")
    lineas += [f"  {n} | {'PENDIENTE' if e['valor'] is None else e['valor']} | {e['fuente']}" for n, e in r["parametros"].items()]
    if r["avisos"]:
        lineas.append("Avisos:")
        lineas += [f"  {a}" for a in r["avisos"]]
    return "\n".join(lineas)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Archivos, faltantes y parámetros de un módulo del cierre para una empresa.")
    ap.add_argument("carpeta", help="Carpeta de la empresa dentro de _Cierre_Salidas (la que tiene estado.json)")
    ap.add_argument("--modulo", required=True, help="Módulo: P1 a P12, BANCOS, M7, M8, M9, REV")
    ap.add_argument("--json", action="store_true", help="Salida en JSON")
    a = ap.parse_args(argv)
    try:
        r = insumos(a.carpeta, a.modulo)
    except InsumosError as e:
        print(R.sin_raya(str(e)), file=sys.stderr)
        return 2
    print(R.sin_raya(json.dumps(r, ensure_ascii=False, indent=1) if a.json else texto(r)))
    return 0 if r["puede_correr"] else 1


if __name__ == "__main__":
    for _flujo in (sys.stdout, sys.stderr):  # en Windows la consola usa cp1252 y un «→» o un «−» detendría el script; python -I ignora PYTHONUTF8
        _flujo.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
