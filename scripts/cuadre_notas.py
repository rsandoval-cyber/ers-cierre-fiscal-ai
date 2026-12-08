# -*- coding: utf-8 -*-
"""Cuadre de las notas a los estados financieros contra el balance ajustado (módulo M9).

Lee:
  1. El balance de prueba por tercero (árbol Nivel/Transaccional, crédito negativo, encabezado con
     «Código cuenta contable»). Usa SOLO las filas transaccionales y la columna «Saldo final ajustado»
     (si no existe, «Saldo final») y, para el comparativo, «Saldo Inicial». Si existe la hoja ER_2025,
     la usa para el comparativo del estado de resultados (rubro | 2025).
  2. El JSON de cifras por nota (cifras_notas.json, en la carpeta de la empresa) que se genera junto con el Word de notas.

Verifica:
  A. Cada partida de nota: total de la nota = saldo del balance de sus cuentas (por prefijo).
  B. Cada línea con cuentas: valor de la línea = saldo del balance; y suma de líneas = total de la nota.
  C. Comparativo 2025: balance (Saldo Inicial) o hoja ER_2025 (rubros).
  D. Cobertura: toda cuenta transaccional con saldo queda en una y solo una nota principal.
  E. Totales de los estados (activo, pasivo, patrimonio, resultado), si el JSON los trae.

Uso (las rutas de la empresa se indican siempre; el script no busca en carpetas por defecto):
  python -I scripts/cuadre_notas.py --balance <balance_de_las_notas.xlsx> --cifras <carpeta_empresa>/cifras_notas.json
         [--salida <carpeta_empresa>/salida_cuadre.txt]
Sin --salida, el resultado queda como salida_cuadre.txt junto al JSON de cifras.

Formato del JSON (valores en pesos, con signo de presentación: activos, pasivos, patrimonio, ingresos y
gastos positivos; las cuentas correctoras, como el deterioro, negativas dentro de su nota):
{
  "empresa": "...", "corte": "2026-12-31",
  "partidas": [
    {"id": "5", "nota": 5, "concepto": "Deudores comerciales, neto", "estado": "situacion",
     "naturaleza": "debito", "cuentas": ["13"], "cobertura": true,
     "total_nota": 1500000, "total_2025": 1200000,
     "lineas": [{"concepto": "Clientes nacionales", "cuentas": ["1305"], "valor": 1600000}]},
    {"id": "16", "nota": 16, "concepto": "Ingresos", "estado": "resultados", "naturaleza": "credito",
     "cuentas": ["41"], "cobertura": true, "total_nota": 9000000,
     "total_2025": 8000000, "rubro_2025": ["Ingresos de actividades ordinarias"]}
  ],
  "sin_cifras": [{"nota": 1, "titulo": "Entidad que informa"}],
  "totales_estados": {"activo": 0, "pasivo": 0, "patrimonio": 0, "resultado": 0}
}
  - estado: "situacion" (cuentas de las clases 1-3) o "resultados" (clases 4-6). La nota de patrimonio
    puede incluir 4, 5 y 6 para sumar el resultado del ejercicio: la cobertura solo cuenta las clases
    de su estado.
  - naturaleza: "debito" (saldo = suma) o "credito" (saldo = − suma).
  - cobertura: true en la partida principal de cada cuenta; false en controles adicionales
    (por ejemplo, la depreciación del año dentro del costo).

Escribe el resultado en dos archivos: salida_cuadre.txt (para leer) y salida_cuadre.json (resultado por nota, que lee el índice del
expediente). Antes de empezar borra los de la corrida anterior, para que un resultado viejo no se confunda con el de hoy.
Sale con código 0 si todo está OK y 1 si algo queda en REVISAR.
"""
import argparse
import json
import sys
from pathlib import Path

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.exit("Falta openpyxl: instálelo con  python -m pip install openpyxl")

TOL = 1.0  # tolerancia en pesos
CLASES_SITUACION = "123"
CLASES_RESULTADO = "4567"  # ingresos, gastos, costos de ventas y costos de producción u operación


def fmt(v):
    if v is None:
        return "n/d"
    s = f"{abs(v):,.0f}".replace(",", ".")
    return ("-" if v < 0 else "") + s


def leer_balance(ruta):
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    try:
        return _leer_balance_abierto(wb, ruta)
    finally:
        wb.close()  # un libro en modo lectura no se libera solo: en Windows su archivo quedaría abierto y no se podría borrar ni mover


def _leer_balance_abierto(wb, ruta):
    ws = wb["Balance"] if "Balance" in wb.sheetnames else wb.worksheets[0]
    filas = list(ws.iter_rows(values_only=True))
    fila_hdr = None
    for i, r in enumerate(filas[:30]):
        if r and any(isinstance(c, str) and c.strip().lower() == "código cuenta contable" for c in r):
            fila_hdr = i
            break
    if fila_hdr is None:
        sys.exit(f"No encuentro el encabezado «Código cuenta contable» en {ruta}")
    hdr = [str(c).strip().lower() if c is not None else "" for c in filas[fila_hdr]]

    def col(*nombres):
        for n in nombres:
            if n in hdr:
                return hdr.index(n)
        return None

    c_tr, c_cod = col("transaccional"), col("código cuenta contable")
    c_ter = col("nombre tercero")
    c_saldo = col("saldo final ajustado")
    aviso = None
    if c_saldo is None:
        c_saldo = col("saldo final")
        aviso = "AVISO: el balance no trae «Saldo final ajustado»; se usa «Saldo final» (sin ajustes)."
    c_ini = col("saldo inicial")
    if None in (c_tr, c_cod, c_saldo):
        sys.exit("Faltan columnas: Transaccional, Código cuenta contable o Saldo final.")
    cuentas = []
    for r in filas[fila_hdr + 1:]:
        if not r or r[c_cod] is None:
            continue
        if str(r[c_tr]).strip().lower() not in ("sí", "si", "s", "yes"):
            continue
        cuentas.append({
            "cod": str(r[c_cod]).strip(),
            "tercero": r[c_ter] if c_ter is not None else None,
            "saldo": float(r[c_saldo] or 0),
            "inicial": float(r[c_ini] or 0) if c_ini is not None else 0.0,
        })
    er = {}
    if "ER_2025" in wb.sheetnames:
        for r in wb["ER_2025"].iter_rows(min_row=1, values_only=True):
            if r and isinstance(r[0], str) and len(r) > 1 and isinstance(r[1], (int, float)):
                er[r[0].strip()] = float(r[1])
    return cuentas, er, aviso


def numero(v):
    """Acepta 123, 123.0, "123", "$ 1.234.567" o "(1.234)"; devuelve float o None."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip().replace("$", "").replace(" ", "")
    neg = t.startswith("(") and t.endswith(")")
    t = t.strip("()")
    if "," in t and "." in t:
        t = t.replace(".", "").replace(",", ".")
    elif t.count(".") > 1 or (t.count(".") == 1 and len(t.split(".")[1]) == 3):
        t = t.replace(".", "")
    t = t.replace(",", ".")
    try:
        x = float(t)
    except ValueError:
        return None
    return -x if neg else x


def normalizar(p, avisos):
    """Completa campos faltantes con reglas explícitas y deja constancia en los avisos."""
    pid = str(p.get("id", p.get("nota", "?")))
    p["id"] = pid
    p.setdefault("concepto", p.get("titulo", ""))
    ctas = p.get("cuentas") or []
    if isinstance(ctas, str):
        ctas = [c.strip() for c in ctas.replace(";", ",").split(",") if c.strip()]
    p["cuentas"] = [str(c) for c in ctas]
    if not p["cuentas"]:
        avisos.append(f"REVISAR · formato: la partida {pid} no trae cuentas")
        return False
    primera = p["cuentas"][0][0]
    if p.get("estado") not in ("situacion", "resultados"):
        p["estado"] = "situacion" if primera in "123" else "resultados"
        avisos.append(f"AVISO · partida {pid}: sin «estado» válido; se asume {p['estado']}")
    if p.get("naturaleza") not in ("debito", "credito"):
        p["naturaleza"] = "debito" if primera in "1567" else "credito"
        avisos.append(f"AVISO · partida {pid}: sin «naturaleza» válida; se asume {p['naturaleza']}")
    tn = numero(p.get("total_nota"))
    if tn is None:
        avisos.append(f"REVISAR · formato: la partida {pid} no trae total_nota numérico")
        return False
    p["total_nota"] = tn
    p["total_2025"] = numero(p.get("total_2025"))
    for l in p.get("lineas") or []:
        l["valor"] = numero(l.get("valor")) or 0.0
        l.setdefault("concepto", "")
        if isinstance(l.get("cuentas"), str):
            l["cuentas"] = [c.strip() for c in l["cuentas"].replace(";", ",").split(",") if c.strip()]
        if l.get("cuentas"):
            l["cuentas"] = [str(c) for c in l["cuentas"]]
    return True


def saldo(cuentas, prefijos, naturaleza, campo="saldo"):
    s = sum(c[campo] for c in cuentas if any(c["cod"].startswith(str(p)) for p in prefijos))
    return -s if naturaleza == "credito" else s


def tabla(titulo, cab, filas, out):
    anchos = [max(len(str(x)) for x in [cab[j]] + [f[j] for f in filas]) for j in range(len(cab))]
    out.append("")
    out.append(titulo)
    out.append("-" * (sum(anchos) + 3 * (len(cab) - 1)))
    der = lambda j: j >= 2 and j < len(cab) - 1
    linea = lambda f: " | ".join(str(f[j]).rjust(anchos[j]) if der(j) else str(f[j]).ljust(anchos[j])
                                 for j in range(len(cab)))
    out.append(linea(cab))
    out.append("-" * (sum(anchos) + 3 * (len(cab) - 1)))
    for f in filas:
        out.append(linea(f))


def sin_raya(texto):
    return texto.replace("\u2014", "-")


def estado(ok):
    return "OK" if ok else "REVISAR"


def main():
    ap = argparse.ArgumentParser(description="Cuadre de notas contra el balance ajustado")
    ap.add_argument("--balance", required=True, help="balance de prueba por tercero (Excel) contra el que se cuadran las notas")
    ap.add_argument("--cifras", required=True, help="JSON de cifras por nota, en la carpeta de la empresa")
    ap.add_argument("--salida", default=None,
                    help="archivo de texto con el resultado (por defecto, salida_cuadre.txt junto al JSON)")
    a = ap.parse_args()
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    salida = Path(a.salida) if a.salida else Path(a.cifras).with_name("salida_cuadre.txt")
    salida_json = salida.with_suffix(".json")
    for viejo in (salida, salida_json):
        viejo.unlink(missing_ok=True)

    if not Path(a.balance).exists():
        sys.exit(f"No existe el balance: {a.balance}")
    if not Path(a.cifras).exists():
        sys.exit(f"No existe el JSON de cifras: {a.cifras}")
    cuentas, er, aviso = leer_balance(a.balance)
    try:
        datos = json.loads(Path(a.cifras).read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        sys.exit(f"El JSON de cifras no es válido ({e}). Corríjalo y vuelva a correr el script.")
    if isinstance(datos, list):
        datos = {"partidas": datos}
    avisos, partidas, invalidas = [], [], []
    for p in datos.get("partidas", []):
        if normalizar(p, avisos):
            partidas.append(p)
        else:
            invalidas.append(p)

    puntos = {p["id"]: [] for p in partidas}

    def punto(nota, control, detalle, ok):
        puntos[nota].append({"control": control, "detalle": detalle, "estado": estado(ok)})

    out = []
    out.append(f"CUADRE DE NOTAS CONTRA EL BALANCE · {datos.get('empresa', '')} · corte {datos.get('corte', '')}")
    out.append(f"Balance: {Path(a.balance).name} ({len(cuentas)} cuentas transaccionales)")
    out.append(f"Cifras:  {Path(a.cifras).name} ({len(partidas)} partidas)")
    if aviso:
        out.append(aviso)
    out.extend(avisos)
    revisar = sum(1 for x in avisos if x.startswith("REVISAR"))

    # A. Notas
    filas = []
    for p in partidas:
        sb = saldo(cuentas, p["cuentas"], p["naturaleza"])
        tn = float(p["total_nota"])
        dif = tn - sb
        ok = abs(dif) <= TOL
        revisar += 0 if ok else 1
        punto(p["id"], "A", f"total de la nota {fmt(tn)} contra saldo del balance {fmt(sb)}", ok)
        filas.append([f"{p['id']}", ", ".join(map(str, p["cuentas"])), fmt(sb), fmt(tn), fmt(dif), estado(ok)])
    tabla("A. NOTAS · total de la nota contra el saldo del balance ajustado",
          ["Nota", "Cuentas", "Saldo balance", "Total nota", "Diferencia", "OK/REVISAR"], filas, out)
    for p in partidas:
        out.append(f"   {p['id']}: {p['concepto']}")

    # B. Líneas
    filas = []
    for p in partidas:
        lineas = p.get("lineas") or []
        if not lineas:
            continue
        suma = sum(float(l["valor"]) for l in lineas)
        dif = float(p["total_nota"]) - suma
        ok = abs(dif) <= TOL
        revisar += 0 if ok else 1
        punto(p["id"], "B", f"suma de las líneas {fmt(suma)} contra el total de la nota {fmt(float(p['total_nota']))}", ok)
        filas.append([p["id"], "(suma de líneas)", fmt(suma), fmt(float(p["total_nota"])), fmt(dif), estado(ok)])
        for l in lineas:
            if not l.get("cuentas"):
                continue
            sb = saldo(cuentas, l["cuentas"], l.get("naturaleza", p["naturaleza"]))
            dif = float(l["valor"]) - sb
            ok = abs(dif) <= TOL
            revisar += 0 if ok else 1
            punto(p["id"], "B", f"línea {l['concepto'][:38]} contra saldo del balance {fmt(sb)}", ok)
            filas.append([p["id"], f"{l['concepto'][:38]} [{', '.join(map(str, l['cuentas']))}]",
                          fmt(sb), fmt(float(l["valor"])), fmt(dif), estado(ok)])
    tabla("B. LÍNEAS · cada renglón de la nota contra el balance, y suma de renglones = total",
          ["Nota", "Línea [cuentas]", "Saldo balance", "Valor nota", "Diferencia", "OK/REVISAR"], filas, out)

    # C. Comparativo 2025
    filas = []
    for p in partidas:
        if p.get("total_2025") is None:
            continue
        t25 = float(p["total_2025"])
        if p["estado"] == "situacion":
            pref = [c for c in p["cuentas"] if str(c)[0] in CLASES_SITUACION]
            ref = saldo(cuentas, pref, p["naturaleza"], campo="inicial")
            fuente = "Saldo Inicial"
        else:
            rubros = p.get("rubro_2025") or []
            if isinstance(rubros, str):
                rubros = [rubros]
            faltan = [r for r in rubros if r not in er]
            if not rubros or faltan:
                filas.append([p["id"], "ER_2025: " + (", ".join(faltan) or "sin rubro"), "n/d", fmt(t25), "n/d",
                              "REVISAR"])
                punto(p["id"], "C", "comparativo del año anterior sin rubro en la hoja ER_2025", False)
                revisar += 1
                continue
            ref = sum(abs(er[r]) for r in rubros)
            fuente = "ER_2025: " + " + ".join(rubros)
        dif = t25 - ref
        ok = abs(dif) <= TOL
        revisar += 0 if ok else 1
        punto(p["id"], "C", f"comparativo {fmt(t25)} contra {fuente[:40]} {fmt(ref)}", ok)
        filas.append([p["id"], fuente[:60], fmt(ref), fmt(t25), fmt(dif), estado(ok)])
    if filas:
        tabla("C. COMPARATIVO 2025 · total de la nota contra el balance (Saldo Inicial) o la hoja ER_2025",
              ["Nota", "Fuente", "Saldo 2025", "Nota 2025", "Diferencia", "OK/REVISAR"], filas, out)

    # D. Cobertura
    asign = {}
    for p in partidas:
        if not p.get("cobertura", True):
            continue
        clases = CLASES_SITUACION if p["estado"] == "situacion" else CLASES_RESULTADO
        for c in cuentas:
            if c["cod"][0] in clases and any(c["cod"].startswith(str(x)) for x in p["cuentas"]):
                asign.setdefault((c["cod"], c["tercero"]), []).append(p["id"])
    sin_nota, dobles = [], []
    for c in cuentas:
        k = (c["cod"], c["tercero"])
        if abs(c["saldo"]) > TOL and k not in asign:
            sin_nota.append(c)
        if len(asign.get(k, [])) > 1:
            dobles.append((c, asign[k]))
    out.append("")
    out.append("D. COBERTURA · cada cuenta transaccional con saldo en una y solo una nota principal")
    out.append("-" * 80)
    if not sin_nota and not dobles:
        out.append(f"OK: las {sum(1 for c in cuentas if abs(c['saldo']) > TOL)} cuentas con saldo están en "
                   f"una sola nota.")
    for c in sin_nota:
        out.append(f"REVISAR · sin nota: {c['cod']} {c['tercero'] or ''} saldo {fmt(c['saldo'])}")
        revisar += 1
    for c, ids in dobles:
        out.append(f"REVISAR · en dos notas ({', '.join(ids)}): {c['cod']} {c['tercero'] or ''}")
        revisar += 1

    # E. Totales de los estados
    te = datos.get("totales_estados")
    totales_ok = None
    if te:
        totales_ok = True
        res = -sum(c["saldo"] for c in cuentas if c["cod"][0] in CLASES_RESULTADO)
        ref = {
            "activo": sum(c["saldo"] for c in cuentas if c["cod"][0] == "1"),
            "pasivo": -sum(c["saldo"] for c in cuentas if c["cod"][0] == "2"),
            "patrimonio": -sum(c["saldo"] for c in cuentas if c["cod"][0] == "3") + res,
            "resultado": res,
        }
        filas = []
        for k, v in te.items():
            if k not in ref:
                continue
            v = numero(v)
            if v is None:
                filas.append([k, "balance", fmt(ref[k]), "n/d", "n/d", "REVISAR"])
                revisar += 1
                totales_ok = False
                continue
            dif = v - ref[k]
            ok = abs(dif) <= TOL
            revisar += 0 if ok else 1
            totales_ok = totales_ok and ok
            filas.append([k, "balance", fmt(ref[k]), fmt(v), fmt(dif), estado(ok)])
        cuadre = ref["activo"] - ref["pasivo"] - ref["patrimonio"]
        ok = abs(cuadre) <= TOL
        revisar += 0 if ok else 1
        totales_ok = totales_ok and ok
        filas.append(["A − P − Pat", "balance", fmt(cuadre), "0", fmt(cuadre), estado(ok)])
        tabla("E. TOTALES DE LOS ESTADOS", ["Total", "Fuente", "Balance", "Notas", "Diferencia", "OK/REVISAR"],
              filas, out)

    sc = datos.get("sin_cifras") or []
    if sc:
        out.append("")
        out.append("Notas sin cifra de balance (no se cuadran; revisión del contador): "
                   + "; ".join(f"{x.get('nota', '')} {x.get('titulo', '')}" for x in sc))
    resultado = "TODO CUADRA" if revisar == 0 else f"{revisar} punto(s) en REVISAR"
    out.append("")
    out.append("=" * 80)
    out.append(f"RESULTADO: {resultado} · tolerancia {fmt(TOL)} peso")
    out.append("El script manda: si dice REVISAR, se corrige la nota (o se explica la diferencia) antes de seguir.")
    texto = sin_raya("\n".join(out))
    print(texto)

    notas = {p["id"]: {"concepto": p["concepto"], "cuentas": p["cuentas"], "puntos": puntos[p["id"]],
                       "estado": estado(all(x["estado"] == "OK" for x in puntos[p["id"]]))} for p in partidas}
    for p in invalidas:
        pid = str(p.get("id", p.get("nota", "?")))
        notas[pid] = {"concepto": str(p.get("concepto", p.get("titulo", ""))), "cuentas": [],
                      "puntos": [{"control": "formato", "detalle": "la partida no trae cuentas o un total numérico", "estado": "REVISAR"}],
                      "estado": "REVISAR"}
    resumen = {"empresa": datos.get("empresa", ""), "corte": datos.get("corte", ""), "balance": Path(a.balance).name,
               "cifras": Path(a.cifras).name, "resultado": resultado, "revisar": revisar, "tolerancia": TOL, "notas": notas,
               "cobertura_ok": not sin_nota and not dobles,
               "sin_nota": [{"cuenta": c["cod"], "tercero": c["tercero"] or "", "saldo": c["saldo"]} for c in sin_nota],
               "dobles": [{"cuenta": c["cod"], "tercero": c["tercero"] or "", "notas": ids} for c, ids in dobles],
               "totales_ok": totales_ok, "sin_cifras": sc, "avisos": ([aviso] if aviso else []) + avisos}
    salida.parent.mkdir(parents=True, exist_ok=True)
    salida.write_text(texto + "\n", encoding="utf-8")
    salida_json.write_text(sin_raya(json.dumps(resumen, ensure_ascii=False, indent=1)) + "\n", encoding="utf-8")
    print(f"\nGuardado en {salida}")
    sys.exit(0 if revisar == 0 else 1)


if __name__ == "__main__":
    for _flujo in (sys.stdout, sys.stderr):  # en Windows la consola usa cp1252 y un «→» o un «−» detendría el script; python -I ignora PYTHONUTF8
        _flujo.reconfigure(encoding="utf-8", errors="replace")
    main()
