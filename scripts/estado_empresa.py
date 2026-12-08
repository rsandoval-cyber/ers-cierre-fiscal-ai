# -*- coding: utf-8 -*-
"""Estado de avance del cierre por empresa: qué módulo va, cuál sigue y qué falta.

Cada empresa tiene su carpeta de salidas (la crea recepcion.py) con estado.json y ESTADO_EMPRESA.md. Este script es la única forma
en que los agentes cambian ese estado, para que nadie declare como hecho algo que no está:
  - COMPLETADO solo con todos los insumos en LISTO. Con insumos parciales el estado correcto es PARCIAL y se declara qué faltó.
  - PARCIAL, BLOQUEADO y NO_APLICA exigen una nota que diga por qué.
  - Un entregable solo se registra si el archivo existe dentro de la carpeta de la empresa.
  - Los cambios se escriben completos o no se escriben (nunca un estado.json nuevo con un ESTADO_EMPRESA.md viejo por una falla a medias).
  - Si un módulo terminado vuelve a PENDIENTE o EN_CURSO (se va a repetir), los terminados que se apoyaron en él quedan marcados para reejecutar.

Uso:
  python estado_empresa.py <carpeta_empresa> --modulo P2 --estado COMPLETADO --entregable PT-P2_x.xlsx [--entregable otro.docx] [--hallazgos 7] [--nota "texto"]
  python estado_empresa.py <carpeta_empresa> --siguiente [--json]    qué módulos pueden correr ahora y por qué esperan los demás
  python estado_empresa.py <carpeta_empresa> --mostrar [--json]      la tabla de estado (o el estado.json)
  python estado_empresa.py --global <_Cierre_Salidas> [--json]       avance de todas las empresas
Estados: PENDIENTE, EN_CURSO, COMPLETADO, PARCIAL, BLOQUEADO, NO_APLICA.
Códigos de salida: 0 bien; 2 error de uso o de estado (no se cambió nada).
"""
import argparse
import datetime as dt
import json
import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # con python -I la carpeta del script no entra sola al path

import recepcion as R

ESTADOS = ("PENDIENTE", "EN_CURSO", "COMPLETADO", "PARCIAL", "BLOQUEADO", "NO_APLICA")
INSUMOS = ("LISTO", "PARCIAL", "SIN_INSUMOS")
TERMINADOS = R.TERMINADOS
EXIGEN_NOTA = ("PARCIAL", "BLOQUEADO", "NO_APLICA")
SIN_ENTREGABLES = ("BLOQUEADO", "NO_APLICA")
ULTIMO = R.ULTIMO  # la revisión independiente corre cuando todo lo demás terminó


class EstadoError(Exception):
    """Error de uso o de estado: el mensaje es para el contador, dice qué pasó y qué hacer."""


# ------------------------------------------------------------------ lectura y escritura del estado
def _validar(d):
    if not isinstance(d, dict) or not isinstance(d.get("empresa"), dict) or not isinstance(d.get("modulos"), dict):
        raise EstadoError("estado.json tiene una estructura que no reconozco (se esperaba empresa y modulos). No se modificó nada; "
                          "vuelva a correr la recepción para crearlo de nuevo.")
    for mid, m in d["modulos"].items():
        if not isinstance(m, dict) or m.get("estado") not in ESTADOS or m.get("insumos") not in INSUMOS:
            raise EstadoError(f"estado.json: el módulo {mid} no tiene la estructura esperada (estado e insumos válidos). No se modificó nada.")


def cargar_estado(carpeta):
    carpeta = Path(carpeta)
    if not carpeta.is_dir():
        raise EstadoError(f"No existe la carpeta de la empresa: {carpeta}")
    ruta = carpeta / "estado.json"
    if not ruta.is_file():
        raise EstadoError(f"No hay estado.json en {carpeta}. Corra primero la recepción (recepcion.py) para crear la carpeta de la empresa.")
    try:
        datos = json.loads(ruta.read_text(encoding="utf-8"))
    except (OSError, ValueError) as e:
        raise EstadoError(f"No se pudo leer estado.json ({type(e).__name__}). No se modificó nada.") from e
    _validar(datos)
    return datos


def _nombres_modulos():
    return {m["id"]: m["nombre"] for m in R.cargar_modulos()}


def _escribir(carpeta, datos):
    """Escribe estado.json y ESTADO_EMPRESA.md: primero se arma todo en archivos temporales y solo al final se reemplazan."""
    carpeta = Path(carpeta)
    md = R.render_estado_md(datos["empresa"], datos, _nombres_modulos())
    js = R.sin_raya(json.dumps(datos, ensure_ascii=False, indent=1))
    temporales = []
    try:
        for contenido in (js, md):
            with tempfile.NamedTemporaryFile("w", encoding="utf-8", dir=carpeta, prefix=".estado_", suffix=".tmp", delete=False) as f:
                temporales.append(f.name)
                f.write(contenido)
        os.replace(temporales[0], carpeta / "estado.json")
        os.replace(temporales[1], carpeta / "ESTADO_EMPRESA.md")
    finally:
        for t in temporales:
            if os.path.exists(t):
                os.remove(t)


def _entregable_valido(carpeta, texto):
    """Ruta del entregable relativa a la carpeta de la empresa. Debe ser un archivo que exista dentro de ella."""
    base = Path(carpeta).resolve()
    p = Path(str(texto).strip())
    destino = (p if p.is_absolute() else base / p).resolve()
    if not destino.is_relative_to(base):
        raise EstadoError(f"El entregable {texto!r} está fuera de la carpeta de la empresa; guárdelo dentro de {base} y regístrelo con su ruta relativa.")
    if not destino.is_file():
        raise EstadoError(f"El entregable {texto!r} no existe en la carpeta de la empresa; solo se registran archivos que ya están guardados.")
    return destino.relative_to(base).as_posix()


# ------------------------------------------------------------------ actualizar
def actualizar(carpeta, modulo, estado, entregables=None, hallazgos=None, nota=None, ahora=None):
    """Cambia el estado de un módulo con las reglas de honestidad del cierre. Devuelve el estado completo ya guardado."""
    carpeta = Path(carpeta)
    datos = cargar_estado(carpeta)
    mid, nuevo = str(modulo or "").strip().upper(), str(estado or "").strip().upper()
    if mid not in datos["modulos"]:
        raise EstadoError(f"El módulo {modulo!r} no existe. Módulos de esta empresa: {', '.join(datos['modulos'])}.")
    if nuevo not in ESTADOS:
        raise EstadoError(f"El estado {estado!r} no es válido. Use uno de: {', '.join(ESTADOS)}.")
    m = datos["modulos"][mid]
    if m["insumos"] == "SIN_INSUMOS" and nuevo in ("EN_CURSO", "COMPLETADO", "PARCIAL"):
        faltan = ", ".join(m.get("faltan_minimos") or []) or "los insumos mínimos"
        raise EstadoError(f"{mid} no tiene los insumos mínimos (faltan: {faltan}), así que no puede quedar {nuevo}. "
                          "Márquelo BLOQUEADO con una nota que diga qué falta, o NO_APLICA si no corresponde a esta empresa.")
    if nuevo == "COMPLETADO" and m["insumos"] != "LISTO":
        faltan = ", ".join(m.get("faltan_requeridos") or []) or "parte de los insumos"
        raise EstadoError(f"{mid} tiene insumos PARCIAL (faltan: {faltan}), así que no puede quedar COMPLETADO. "
                          "Use PARCIAL con una nota que diga qué faltó y cómo se declaró en el papel de trabajo.")
    texto_nota = None if nota is None else R.sin_raya(str(nota)).strip()
    if nuevo in EXIGEN_NOTA and not texto_nota:
        raise EstadoError(f"El estado {nuevo} exige una nota (--nota) que diga por qué y qué falta; no se cambió nada.")
    if hallazgos is not None and (isinstance(hallazgos, bool) or not isinstance(hallazgos, int) or hallazgos < 0):
        raise EstadoError(f"La cantidad de hallazgos debe ser un número entero mayor o igual a cero, no {hallazgos!r}.")
    nuevos = []
    if entregables:
        if nuevo in SIN_ENTREGABLES:
            raise EstadoError(f"Un módulo {nuevo} no tiene entregables; quite --entregable.")
        nuevos = [_entregable_valido(carpeta, e) for e in entregables]

    repite = m["estado"] in TERMINADOS and nuevo in ("PENDIENTE", "EN_CURSO")  # un módulo terminado se vuelve a hacer
    m["estado"] = nuevo
    m["entregables"] = list(m.get("entregables") or []) + [e for e in dict.fromkeys(nuevos) if e not in (m.get("entregables") or [])]
    if hallazgos is not None:
        m["hallazgos"] = hallazgos
    if texto_nota is not None:
        m["notas"] = texto_nota
    m.pop("reejecutar", None)
    m["actualizado"] = datos["actualizado"] = ahora or dt.datetime.now().isoformat(timespec="seconds")
    if repite:  # los terminados que se apoyaron en este papel quedan viejos
        R.propagar_reejecucion(datos["modulos"], R.cargar_modulos(), m["actualizado"], {mid})
    _escribir(carpeta, datos)
    return datos


# ------------------------------------------------------------------ qué sigue
def siguientes(datos, modulos=None):
    """Qué puede correr ahora, qué espera y qué no podrá correr, siguiendo las dependencias y las olas del método.

    depende_de: dependencia dura (el módulo no puede correr sin que el otro haya terminado).
    usa_si_existe: dependencia blanda; solo se espera a los módulos de una ola anterior que sí van a correr (los que no tienen insumos se ignoran).
    El revisor independiente espera a todos los demás; los módulos bajo demanda no se lanzan solos.
    """
    registro = modulos if modulos is not None else [m for m in R.cargar_modulos() if m["id"] != "REC"]
    reg = {m["id"]: m for m in registro if m["id"] in datos["modulos"]}
    est = {mid: datos["modulos"][mid] for mid in reg}
    orden = {mid: i for i, mid in enumerate(reg)}

    def pendiente(mid):
        e = est[mid]
        return e["estado"] in ("PENDIENTE", "EN_CURSO") or bool(e.get("reejecutar"))

    muerto = set()  # nunca podrán correr: sin insumos mínimos, bloqueados, que no aplican, o que dependen de uno de ellos
    cambio = True
    while cambio:
        cambio = False
        for mid, m in reg.items():
            e = est[mid]
            if mid in muerto or e["estado"] in TERMINADOS:
                continue
            if e["estado"] in ("BLOQUEADO", "NO_APLICA") or (e["estado"] == "PENDIENTE" and e["insumos"] == "SIN_INSUMOS") \
                    or any(d in muerto for d in m["depende_de"] if d in reg):
                muerto.add(mid)
                cambio = True

    def espera_de(mid):
        m, espera = reg[mid], set()
        if mid == ULTIMO:
            espera = {d for d in reg if d != mid and reg[d]["modo"] != "bajo_demanda" and d not in muerto and pendiente(d)}
        for d in m["depende_de"]:
            if d in reg and d not in muerto and pendiente(d):
                espera.add(d)
        for d in m["usa_si_existe"]:
            if d in reg and d != mid and d not in muerto and reg[d]["onda"] < m["onda"] and reg[d]["modo"] != "bajo_demanda" and pendiente(d):
                espera.add(d)
        return sorted(espera, key=orden.get)

    r = {"listos": [], "esperando": {}, "sin_insumos": {}, "bloqueados_por_dependencia": {}, "bajo_demanda": [], "en_curso": [],
         "terminados": [], "reejecutar": [], "bloqueados": [], "no_aplica": []}
    for mid, m in reg.items():
        e = est[mid]
        if e["estado"] == "EN_CURSO":
            r["en_curso"].append(mid)
        elif e["estado"] in TERMINADOS and not e.get("reejecutar"):
            r["terminados"].append(mid)
        elif e["estado"] == "BLOQUEADO":
            r["bloqueados"].append(mid)
        elif e["estado"] == "NO_APLICA":
            r["no_aplica"].append(mid)
        elif m["modo"] == "bajo_demanda" and (e["estado"] == "PENDIENTE" or e.get("reejecutar")):
            r["bajo_demanda"].append(mid)
        elif e["insumos"] == "SIN_INSUMOS":
            r["sin_insumos"][mid] = list(e.get("faltan_minimos") or [])
        elif any(d in muerto for d in m["depende_de"] if d in reg):
            r["bloqueados_por_dependencia"][mid] = [d for d in m["depende_de"] if d in muerto]
        elif espera_de(mid):
            r["esperando"][mid] = espera_de(mid)
        else:
            r["listos"].append(mid)
            if e["estado"] in TERMINADOS:
                r["reejecutar"].append(mid)
    return r


def resumen_global(carpeta_salidas):
    """Una fila por empresa con el conteo de estados y lo que requiere atención."""
    base = Path(carpeta_salidas)
    if not base.is_dir():
        raise EstadoError(f"No existe la carpeta de salidas: {base}")
    filas = []
    for d in sorted(p for p in base.iterdir() if p.is_dir() and not p.name.startswith("_") and (p / "estado.json").is_file()):
        try:
            datos = cargar_estado(d)
        except EstadoError as e:
            filas.append({"slug": d.name, "razon_social": None, "nit": None, "error": f"estado.json ilegible: {e}"})
            continue
        conteo = {s: 0 for s in ESTADOS}
        for m in datos["modulos"].values():
            conteo[m["estado"]] += 1
        s = siguientes(datos)
        filas.append({"slug": d.name, "razon_social": datos["empresa"].get("razon_social"), "nit": datos["empresa"].get("nit"), "conteo": conteo,
                      "sin_insumos": list(s["sin_insumos"]), "reejecutar": s["reejecutar"], "listos": s["listos"]})
    return filas


# ------------------------------------------------------------------ línea de comandos
def _lista(ids):
    return ", ".join(ids) if ids else "ninguno"


def texto_siguiente(datos, s):
    emp = datos["empresa"]
    out = [f"Empresa: {emp.get('razon_social') or 'RAZÓN SOCIAL PENDIENTE'} (NIT {emp.get('nit') or 'PENDIENTE'})",
           f"Listos para correr ahora (pueden ir en paralelo): {_lista(s['listos'])}"]
    if s["reejecutar"]:
        out.append(f"  De esos, por reejecutar porque llegaron insumos nuevos: {_lista(s['reejecutar'])}")
    if s["esperando"]:
        out.append("Esperando a otros módulos: " + "; ".join(f"{k} (espera a {_lista(v)})" for k, v in s["esperando"].items()))
    if s["sin_insumos"]:
        out.append("Sin insumos mínimos (márquelos BLOQUEADO con una nota que diga qué falta): "
                   + "; ".join(f"{k} (falta: {_lista(v)})" for k, v in s["sin_insumos"].items()))
    if s["bloqueados_por_dependencia"]:
        out.append("No pueden correr porque dependen de un módulo que no va a correr (márquelos BLOQUEADO con esa razón): "
                   + "; ".join(f"{k} (por {_lista(v)})" for k, v in s["bloqueados_por_dependencia"].items()))
    for titulo, clave in (("En curso", "en_curso"), ("Bajo demanda (solo si el contador lo pide)", "bajo_demanda"), ("Bloqueados", "bloqueados"),
                          ("No aplican", "no_aplica"), ("Terminados", "terminados")):
        if s[clave]:
            out.append(f"{titulo}: {_lista(s[clave])}")
    if not s["listos"] and not s["en_curso"] and not s["esperando"]:
        out.append("No hay nada más para correr por ahora.")
    return "\n".join(out)


def texto_global(filas):
    out = ["| Empresa | NIT | COMPLETADO | PARCIAL | EN_CURSO | PENDIENTE | BLOQUEADO | NO_APLICA | Sin insumos |", "|---|---|---|---|---|---|---|---|---|"]
    for f in filas:
        if "error" in f:
            out.append(f"| {f['slug']} | | {f['error']} | | | | | | |")
            continue
        c = f["conteo"]
        out.append(f"| {f['razon_social'] or f['slug']} | {f['nit'] or 'PENDIENTE'} | {c['COMPLETADO']} | {c['PARCIAL']} | {c['EN_CURSO']} | "
                   f"{c['PENDIENTE']} | {c['BLOQUEADO']} | {c['NO_APLICA']} | {_lista(f['sin_insumos'])} |")
    return "\n".join(out)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Estado de avance del cierre por empresa.")
    ap.add_argument("carpeta", nargs="?", help="Carpeta de la empresa dentro de _Cierre_Salidas (la que tiene estado.json)")
    ap.add_argument("--modulo", help="Módulo a actualizar (P1, P2, ..., BANCOS, M9, REV)")
    ap.add_argument("--estado", help="Estado nuevo: " + ", ".join(ESTADOS))
    ap.add_argument("--entregable", action="append", default=[], help="Archivo entregado, con ruta relativa a la carpeta de la empresa (se puede repetir)")
    ap.add_argument("--hallazgos", help="Cantidad de hallazgos del módulo")
    ap.add_argument("--nota", help="Nota del módulo (obligatoria en PARCIAL, BLOQUEADO y NO_APLICA)")
    ap.add_argument("--mostrar", action="store_true", help="Muestra la tabla de estado")
    ap.add_argument("--siguiente", action="store_true", help="Qué módulos pueden correr ahora")
    ap.add_argument("--global", dest="global_", metavar="CARPETA_SALIDAS", help="Avance de todas las empresas de una carpeta _Cierre_Salidas")
    ap.add_argument("--json", action="store_true", help="Salida en JSON")
    a = ap.parse_args(argv)

    def imprimir(texto):
        print(R.sin_raya(texto))

    try:
        if a.global_:
            filas = resumen_global(a.global_)
            imprimir(json.dumps(filas, ensure_ascii=False, indent=1) if a.json else texto_global(filas))
        elif a.modulo or a.estado:
            if not (a.modulo and a.estado and a.carpeta):
                raise EstadoError("Para actualizar indique la carpeta de la empresa, --modulo y --estado.")
            try:
                hallazgos = None if a.hallazgos is None else int(a.hallazgos)
            except ValueError:
                raise EstadoError(f"--hallazgos debe ser un número entero, no {a.hallazgos!r}.") from None
            datos = actualizar(a.carpeta, a.modulo, a.estado, entregables=a.entregable, hallazgos=hallazgos, nota=a.nota)
            m = datos["modulos"][a.modulo.strip().upper()]
            imprimir(f"{a.modulo.strip().upper()} quedó en {m['estado']} (entregables: {_lista(m['entregables'])}; hallazgos: {m['hallazgos']}).")
        elif a.mostrar or a.siguiente:
            if not a.carpeta:
                raise EstadoError("Indique la carpeta de la empresa.")
            datos = cargar_estado(a.carpeta)
            if a.siguiente:
                s = siguientes(datos)
                imprimir(json.dumps(s, ensure_ascii=False, indent=1) if a.json else texto_siguiente(datos, s))
            else:
                imprimir(json.dumps(datos, ensure_ascii=False, indent=1) if a.json else R.render_estado_md(datos["empresa"], datos, _nombres_modulos()))
        else:
            raise EstadoError("Indique una acción: --modulo y --estado para actualizar, --siguiente, --mostrar, o --global para todas las empresas.")
    except EstadoError as e:
        print(f"ERROR: {R.sin_raya(str(e))}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    for _flujo in (sys.stdout, sys.stderr):  # en Windows la consola usa cp1252 y un «→» o un «−» detendría el script; python -I ignora PYTHONUTF8
        _flujo.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
