# -*- coding: utf-8 -*-
"""Prueba de punta a punta del pipeline sobre una carpeta SINTETICA: dos empresas inventadas (ALFA y BETA SINTETICA, NIT 900000001 y 900000002).

Hace lo que hacen /recepcion y /cierre con una sola diferencia: los agentes son instrucciones para un modelo y aqui no se pueden correr,
asi que los reemplazan "agentes de mentira" escritos en este archivo. Cada uno sigue el contrato de su agente (consulta sus insumos, se marca
EN_CURSO, arma su papel con plantillas, lo pasa por el verificador y registra su estado) con los scripts reales, pero no analiza nada: lo que
"encuentra" esta fijado de antemano. Lo que se prueba es que las piezas encajan entre si:
  - la salida de cada script es una entrada valida del siguiente (recepcion, estado, insumos, plantillas, matriz, balance ajustado, cuadre, indice);
  - el orden de las olas se cumple y lo que no puede correr queda BLOQUEADO con su razon;
  - al llegar un documento nuevo, la recepcion vuelve a correr sin perder lo hecho y solo se repite lo que se apoyaba en lo nuevo.

No se usa ningun dato real ni del curso.
"""
import hashlib
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import docx
import openpyxl

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import consolidar_matriz as C  # noqa: E402
import lector_balance as LB  # noqa: E402
import plantillas as P  # noqa: E402
import test_recepcion as TR  # noqa: E402  (solo su constructor de carpetas; sus pruebas no se registran aqui)

CORTE = "2026-12-31"
ANIO = 2026
NIT_A, NIT_B = TR.NIT_A, TR.NIT_B
RAYA = chr(0x2014)


def cli(script, *args):
    """Corre un script como lo corre un agente: en un proceso aparte, con python -I y desde la raiz del pipeline."""
    return subprocess.run([sys.executable, "-I", str(RAIZ / "scripts" / script), *[str(a) for a in args]],
                          capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=str(RAIZ), timeout=300)


def cli_json(script, *args, ok=(0,)):
    r = cli(script, *args, "--json")
    if r.returncode not in ok:
        raise AssertionError(f"{script} {' '.join(map(str, args))}: salio con {r.returncode}\n{r.stdout}\n{r.stderr}")
    return json.loads(r.stdout)


def estado_de(d):
    return json.loads((Path(d) / "estado.json").read_text(encoding="utf-8"))


def huellas(d):
    """sha1 de cada archivo de la carpeta de la empresa (sin entrar en subcarpetas)."""
    return {p.name: hashlib.sha1(p.read_bytes()).hexdigest() for p in sorted(Path(d).iterdir()) if p.is_file()}


# ------------------------------------------------------------------------------------------------ datos sinteticos
ENC_BAL = ["Nivel", "Transaccional", "Código cuenta contable", "Nombre cuenta contable", "Identificación tercero", "Nombre tercero",
           "Saldo inicial", "Movimiento débito", "Movimiento crédito", "Saldo final"]
# (nivel, transaccional, codigo, nombre, nit tercero, tercero, saldo inicial, debito, credito, saldo final); credito en negativo; suma de cada columna de saldos = 0
FILAS_ALFA = [
    ("Clase", "No", "1", "Activo", None, None, 7510000, 2000000, 500000, 9010000),
    ("Auxiliar", "Sí", "11100501", "Bancos", "900000001", "ALFA SINTETICA", 3800000, 2000000, 500000, 5300000),
    ("Auxiliar", "Sí", "13050501", "Clientes nacionales", "800000011", "Cliente Uno", 3000000, 0, 0, 3000000),
    ("Auxiliar", "Sí", "13050501", "Clientes nacionales", "800000012", "Cliente Dos", 1000000, 0, 0, 1000000),
    ("Auxiliar", "Sí", "13050501", "Clientes nacionales", "800000013", "Cliente Tres", -300000, 0, 0, -300000),
    ("Auxiliar", "Sí", "14350101", "Mercancías no fabricadas por la empresa", "900000001", "ALFA SINTETICA", 10000, 0, 0, 10000),
    ("Clase", "No", "2", "Pasivo", None, None, -3500000, 0, 0, -3500000),
    ("Auxiliar", "Sí", "22050101", "Proveedores nacionales", "800000021", "Proveedor Uno", -2000000, 0, 0, -2000000),
    ("Auxiliar", "Sí", "22050101", "Proveedores nacionales", "800000022", "Proveedor Dos", -1500000, 0, 0, -1500000),
    ("Auxiliar", "Sí", "31050501", "Capital social", "900000001", "ALFA SINTETICA", -4010000, 0, 0, -4010000),
    ("Auxiliar", "Sí", "41350501", "Comercio al por mayor", "900000001", "ALFA SINTETICA", 0, 0, 2000000, -2000000),
    ("Auxiliar", "Sí", "51050501", "Gastos de personal", "900000001", "ALFA SINTETICA", 0, 500000, 0, 500000),
]
FILAS_BETA = [
    ("Auxiliar", "Sí", "11100501", "Bancos", "900000002", "BETA SINTETICA", 800000, 600000, 400000, 1000000),
    ("Auxiliar", "Sí", "31050501", "Capital social", "900000002", "BETA SINTETICA", -800000, 0, 0, -800000),
    ("Auxiliar", "Sí", "41350501", "Comercio al por mayor", "900000002", "BETA SINTETICA", 0, 0, 600000, -600000),
    ("Auxiliar", "Sí", "51050501", "Gastos de personal", "900000002", "BETA SINTETICA", 0, 400000, 0, 400000),
]
MATERIALIDAD = {NIT_A: 75000, NIT_B: 10000}  # 5 % del resultado antes de impuestos: 1.500.000 y 200.000


def escribir_balance(ruta, razon, nit, dv, filas):
    TR.xlsx(ruta, {"Balance": TR.titulo(razon, nit, dv, "Balance de prueba por terceros a 31/12/2026") + [ENC_BAL] + [list(f) for f in filas]})


def construir(raiz):
    """La carpeta mezclada de las pruebas de recepcion, con balances completos y cuadrados para las dos empresas."""
    TR.construir_carpeta(raiz)
    escribir_balance(raiz / "Balance de prueba por terceros dic 2026.xlsx", TR.RAZ_A, NIT_A, TR.DV_A, FILAS_ALFA)
    escribir_balance(raiz / "BETA" / "Balance de prueba.xlsx", TR.RAZ_B, NIT_B, TR.DV_B, FILAS_BETA)


def agregar_inventario(raiz):
    """El documento que llega despues: con el, P6 de ALFA (que no tenia insumos) ya puede correr."""
    TR.xlsx(raiz / "Inventario valorizado dic 2026.xlsx", {"Inventario": TR.titulo(TR.RAZ_A, NIT_A, TR.DV_A, "Inventario valorizado al 31/12/2026") +
            [["Referencia", "Descripción", "Bodega", "Cantidad", "Costo unitario", "Costo total"], ["REF-1", "Producto uno", "Principal", 10, 1000, 10000]]})


# ------------------------------------------------------------------------------------------------ lo que "encuentran" los agentes de mentira (solo ALFA)
ASIENTO_ANTICIPO = dict(debito="13050501 Clientes nacionales", credito="28050501 Anticipos recibidos de clientes (cuenta por crear)",
                        valor=300000, tercero="Cliente Tres", nota="Reclasificar el saldo crédito de un cliente al pasivo")
ASIENTO_DETERIORO = dict(debito="51991001 Deterioro de cuentas por cobrar (cuenta por crear)", credito="13990501 Deterioro de deudores (cuenta por crear)",
                         valor=80000, tercero="Cliente Dos", nota="Deterioro según la política")
ASIENTO_INVENTARIO = dict(debito="51991002 Deterioro de inventarios (cuenta por crear)", credito="14999501 Deterioro de inventarios (cuenta por crear)",
                          valor=2000, nota="Valor neto de realización")
HALLAZGOS = {
    "P1": [dict(cuenta="13050501 Clientes nacionales", tercero="Cliente Uno", descripcion="Concentración: un solo cliente es el 75 % de la cartera",
                valor=3000000, norma="NIIF para las Pymes, Sección 11", responsable="Contador general")],
    "P2": [dict(cuenta="13050501 Clientes nacionales", tercero="Cliente Tres", descripcion="Saldo crédito en una cuenta de activo: parece un anticipo recibido",
                valor=300000, norma="NIIF para las Pymes, Sección 11", responsable="Contador general", asientos=[ASIENTO_ANTICIPO]),
           dict(cuenta="22050101 Proveedores nacionales", tercero="Proveedor Dos", descripcion="Saldo sin movimiento en todo el año",
                valor=1500000, norma=None, responsable="Contador general")],
    "P3": [dict(cuenta="41350501 Comercio al por mayor", tercero="", descripcion="Mes de ingresos sin causar", valor=5000,
                norma="NIIF para las Pymes, Sección 23", responsable="Contador general")],
    "P5": [dict(cuenta="13050501 Clientes nacionales", tercero="Cliente Dos", descripcion="Deterioro de cartera según la política de la empresa", valor=80000,
                norma="NIIF para las Pymes, Sección 11", responsable="Contador general", asientos=[ASIENTO_DETERIORO])],
    "P6": [dict(cuenta="14350101 Mercancías no fabricadas por la empresa", tercero="", descripcion="Deterioro por valor neto de realización de una referencia",
                valor=2000, norma="NIIF para las Pymes, Sección 13", responsable="Contador general", asientos=[ASIENTO_INVENTARIO])],
    "P9": [dict(cuenta="", tercero="", descripcion="Hecho posterior pendiente de clasificar", valor=4000, norma="NIIF para las Pymes, Sección 32",
                responsable="Contador general")],
    "P10": [dict(cuenta="41350501 Comercio al por mayor", tercero="Cliente Uno", descripcion="Factura electrónica emitida sin registro contable", valor=1190,
                 norma="[POR VERIFICAR]", responsable="Contador general")],
}
HALLAZGOS_IVA = {"2026P01": [dict(cuenta="24080101 IVA generado", tercero="", descripcion="IVA generado contra facturación, período uno", valor=190,
                                  norma=None, responsable="Contador general")],
                 "2026P02": [dict(cuenta="24081001 IVA descontable", tercero="", descripcion="IVA descontable contra facturación, período dos", valor=95,
                                  norma=None, responsable="Contador general")]}
# (id, concepto, estado, naturaleza, prefijos); la nota 6 (patrimonio) lleva ademas 41 y 51 para sumar el resultado del ejercicio
NOTAS = [("1", "Efectivo y equivalentes", "situacion", "debito", ["11"]),
         ("2", "Deudores comerciales, neto", "situacion", "debito", ["13"]),
         ("3", "Inventarios, neto", "situacion", "debito", ["14"]),
         ("4", "Proveedores", "situacion", "credito", ["22"]),
         ("5", "Anticipos y avances recibidos", "situacion", "credito", ["28"]),
         ("6", "Patrimonio", "situacion", "credito", ["31", "41", "51"]),
         ("7", "Ingresos de actividades ordinarias", "resultados", "credito", ["41"]),
         ("8", "Gastos de administración", "resultados", "debito", ["51"])]


def lectura(pt, ins):
    """La hoja Lectura: cada archivo leido, cada insumo que falto y cada parametro con su fuente (lo que piden los pasos 3 y 6 del arranque)."""
    archivos = []
    for grupo in ins["requeridos"]:
        for a in grupo["archivos"]:
            archivos.append((a["tipo"], f"{a['ruta_rel']}; leído para la prueba"))
        if grupo["estado"] == "FALTA":
            archivos.append((" o ".join(grupo["alternativas"]), "[NO DISPONIBLE]: no llegó, no se hizo la prueba que lo usa"))
    parametros = [(k, v["valor"], v["fuente"]) for k, v in ins["parametros"].items()]
    pt.lectura(archivos=archivos or [("(ninguno)", "")], parametros=parametros, supuestos=["Prueba de integración: sin análisis real"],
               normas=[("NIIF para las Pymes, Sección 11", False)])


def asientos_de_la_matriz(matriz):
    """Filas de la hoja Asientos_propuestos de la matriz consolidada (lo que P9 y M9 reciben)."""
    wb = openpyxl.load_workbook(matriz, data_only=True)
    filas = []
    for fila in wb["Asientos_propuestos"].iter_rows(min_row=7, values_only=True):
        if not (fila[0] and str(fila[0]).startswith("H-")):
            break
        filas.append(list(fila[:8]))
    return filas


class Agentes:
    """Un agente de mentira por modulo. `correr` es el contrato comun (insumos, EN_CURSO, trabajo, verificacion, estado); `hacer_<id>` es el trabajo."""

    def __init__(self):
        self.avisos = {}        # (nit, modulo, archivo) -> avisos del verificador
        self.verificados = []   # (nit, archivo) de todo lo que paso por el verificador

    def correr(self, d, mid):
        d = Path(d)
        previo = getattr(self, "antes_" + mid.lower(), None)
        if previo:
            previo(d)
        ins = cli_json("insumos_modulo.py", d, "--modulo", mid)
        if not ins["puede_correr"]:
            raise AssertionError(f"{mid} no debería haberse lanzado: {ins['faltan_minimos']}")
        r = cli("estado_empresa.py", d, "--modulo", mid, "--estado", "EN_CURSO")
        assert r.returncode == 0, r.stdout + r.stderr
        emp = estado_de(d)["empresa"]
        entregables, n, nota, forzar_parcial = getattr(self, "hacer_" + mid.lower())(d, emp, ins)
        for a in entregables:
            if a.endswith((".xlsx", ".docx", ".md", ".html")):
                v = cli_json("verificar_entregable.py", d / a, "--modulo", mid, ok=(0, 1))
                if v["errores"]:
                    raise AssertionError(f"{a} no pasa el verificador: {v['errores']}")
                self.avisos[(emp["nit"], mid, a)] = v["avisos"]
                self.verificados.append((emp["nit"], a))
        completo = ins["completo"] and not forzar_parcial
        nota = nota or ("prueba de integración" if completo else f"faltaron: {', '.join(ins['faltan_requeridos'])}")
        args = [d, "--modulo", mid, "--estado", "COMPLETADO" if completo else "PARCIAL", "--nota", nota]
        for a in entregables:
            args += ["--entregable", a]
        if n is not None:
            args += ["--hallazgos", n]
        r = cli("estado_empresa.py", *args)
        assert r.returncode == 0, f"{mid}: {r.stdout}{r.stderr}"

    # ---- piezas comunes
    def papel(self, d, emp, ins, mid, hallazgos=(), nombre=None, periodo=None, primer_id=1, hojas=None):
        mat = ins["parametros"]["materialidad"]["valor"]
        pt = P.PapelTrabajo(mid, emp, CORTE, materialidad=mat, periodo=periodo, primer_id=primer_id)
        lectura(pt, ins)
        hojas = hojas or {}
        for hoja in pt.m["hojas_minimas"]:
            if hoja in hojas:
                pt.hoja(hoja, *hojas[hoja])
            elif hoja not in ("Lectura", pt.m["hoja_hallazgos"], "Ajustes_propuestos", "Control"):
                pt.hoja(hoja, ["dato", "valor"], [["prueba", 1]])
        for h in hallazgos:
            pt.hallazgo(**h)
        pt.control("Cuadre de la prueba", esperado=0, obtenido=0)
        ruta = d / (nombre or P.nombre_entregable(mid, "excel", emp))
        pt.guardar(ruta)
        return pt, ruta

    def informe(self, d, emp, mid, pt=None):
        inf = P.InformeWord(mid, emp, CORTE)
        for n in range(1, 9):
            inf.seccion(n, [f"Texto de la sección {n} del módulo {mid} (prueba de integración)."])
        if pt is not None and pt.hallazgos:
            inf.tabla_hallazgos(pt.hallazgos)
        ruta = d / P.nombre_entregable(mid, "word", emp)
        inf.guardar(ruta)
        return ruta

    def lote(self, d, emp, ins, mid, **extra):
        """Papel Excel + informe Word de un modulo corriente, con los hallazgos fijados para la empresa."""
        pt, xl = self.papel(d, emp, ins, mid, HALLAZGOS.get(mid, []) if emp["nit"] == NIT_A else [], **extra)
        wd = self.informe(d, emp, mid, pt)
        return [xl.name, wd.name], len(pt.hallazgos), None, False

    # ---- los modulos
    def hacer_p1(self, d, emp, ins):
        balance = Path(ins["requeridos"][0]["archivos"][0]["ruta_abs"])  # una ruta como Path: lo normal en un agente que usa pathlib
        bases = LB.leer_balance(balance).bases_materialidad()
        mat = int(bases["materialidad_5pct_resultado"])
        r = cli("parametros_cierre.py", d, "--set", f"materialidad={mat}", "--set", "base_materialidad=5 % del resultado antes de impuestos",
                "--fuente", "PT-P1: 5 % del resultado antes de impuestos", "--modulo", "P1")
        assert r.returncode == 0, r.stdout + r.stderr
        pt = P.PapelTrabajo("P1", emp, CORTE, materialidad=mat)
        lectura(pt, ins)
        pt.hoja("Materialidad", ["base", "valor", "porcentaje", "materialidad"],
                [["Resultado antes de impuestos", bases["resultado_antes_de_impuestos"], 0.05, "=B7*C7"]],
                formatos={"valor": "pesos", "porcentaje": "pct", "materialidad": "pesos"})
        for h in (HALLAZGOS["P1"] if emp["nit"] == NIT_A else []):
            pt.hallazgo(**h)
        pt.control("Materialidad contra la base", esperado=mat, obtenido="=Materialidad!D7", tolerancia=1)
        ruta = d / P.nombre_entregable("P1", "excel", emp)
        pt.guardar(ruta)
        return [ruta.name, self.informe(d, emp, "P1", pt).name], len(pt.hallazgos), None, False

    def hacer_p2(self, d, emp, ins):
        return self.lote(d, emp, ins, "P2")

    def hacer_p3(self, d, emp, ins):
        return self.lote(d, emp, ins, "P3")

    def hacer_p4(self, d, emp, ins):
        entregables, n, _, _ = self.lote(d, emp, ins, "P4")
        return entregables, n, "turno 3 pendiente: no hay respuestas reales de los terceros", True

    def hacer_p5(self, d, emp, ins):
        return self.lote(d, emp, ins, "P5")

    def hacer_p6(self, d, emp, ins):
        return self.lote(d, emp, ins, "P6")

    def hacer_p8(self, d, emp, ins):
        return self.lote(d, emp, ins, "P8")

    def hacer_p10(self, d, emp, ins):
        return self.lote(d, emp, ins, "P10")

    def hacer_bancos(self, d, emp, ins):
        """Una corrida recorre todos los meses completos."""
        nombres = []
        for p in ins["periodos"]:
            if not p["completo"]:
                continue
            pt = P.PapelTrabajo("BANCOS", emp, CORTE, periodo=p["periodo"])
            pt.hoja("Conciliacion", ["concepto", "valor"], [["Saldo según libros", 900], ["Saldo según extracto", 900], ["Cifra de control (debe dar cero)", "=B7-B8"]])
            pt.hoja("Observaciones", ["observación"], [["Sin partidas conciliatorias en la prueba"]])
            ruta = d / P.nombre_entregable("BANCOS", "excel", emp, periodo=p["periodo"])
            pt.guardar(ruta)
            nombres.append(ruta.name)
        assert nombres, "BANCOS no encontró ningún mes completo"
        return nombres, None, None, False

    def hacer_p12(self, d, emp, ins):
        """Un papel por periodo de IVA; la numeracion de los hallazgos sigue la del periodo anterior."""
        nombres, total = [], 0
        for periodo in ("2026P01", "2026P02"):
            nombre = P.con_sufijo(P.nombre_entregable("P12", "excel", emp), periodo)
            primer = C.siguiente_numero_id(d, "P12", excluir=d / nombre)
            pt, xl = self.papel(d, emp, ins, "P12", HALLAZGOS_IVA[periodo] if emp["nit"] == NIT_A else [], nombre=nombre, periodo=periodo, primer_id=primer)
            nombres.append(xl.name)
            total += len(pt.hallazgos)
        nombres.append(self.informe(d, emp, "P12", pt).name)
        return nombres, total, None, False

    def antes_p9(self, d):
        """La matriz es parte del minimo de P9 y no la sube la empresa: el agente la arma ANTES de consultar sus insumos."""
        r = cli("consolidar_matriz.py", d)
        assert r.returncode in (0, 1), r.stdout + r.stderr

    def hacer_p9(self, d, emp, ins):
        matriz = next(d.glob("Matriz_Hallazgos_Consolidada_*.xlsx"))
        memorando = (["id_hallazgo", "ref_papel", "Débito", "Crédito", "Tercero", "Valor", "Nota", "Estado"], asientos_de_la_matriz(matriz) or [["(ninguno)"] + [""] * 7])
        pt, xl = self.papel(d, emp, ins, "P9", HALLAZGOS["P9"] if emp["nit"] == NIT_A else [], hojas={"Memorando_ajustes": memorando})
        return [xl.name, self.informe(d, emp, "P9", pt).name], len(pt.hallazgos), None, False

    def hacer_m8(self, d, emp, ins):
        cli_json("tablero_cierre.py", d, "--materialidad", ins["parametros"]["materialidad"]["valor"], "--hoy", "2027-01-04", ok=(0, 1))
        return [P.nombre_entregable("M8", "excel", emp), P.nombre_entregable("M8", "word", emp)], None, None, False

    def hacer_m9(self, d, emp, ins):
        # 1. la matriz con los hallazgos de P9 y el balance ajustado preliminar (se parte del balance que envio la empresa)
        m = cli_json("consolidar_matriz.py", d, "--incluir-p9", ok=(0, 1))
        assert m["problemas"] == [], m["problemas"]
        origen = next(a["ruta_abs"] for g in ins["requeridos"] for a in g["archivos"] if a["tipo"] == "balance_prueba_terceros")
        ap = cli_json("aplicar_asientos.py", origen, m["archivo"])  # código 0: sin ERROR; una empresa sin ajustes solo recibe el AVISO de que no hubo asientos
        assert ap["omitidos"] == [] and not [p for p in ap["problemas"] if p["nivel"] == "ERROR"], ap
        ajustado = Path(ap["archivo"])
        # 2. las cifras de las notas salen de UNA lectura del balance ajustado; el Word y el JSON se arman con las mismas
        b = LB.leer_balance(ajustado, usar_ajustado=True)
        cifras = self.cifras(emp, b)
        (d / "cifras_notas.json").write_text(json.dumps(cifras, ensure_ascii=False, indent=1), encoding="utf-8")
        word = d / P.nombre_entregable("M9", "word", emp, anio=ANIO)
        self.notas_word(emp, cifras, word)
        # 3. cuadre contra el balance
        c = cli("cuadre_notas.py", "--balance", ajustado, "--cifras", d / "cifras_notas.json", "--salida", d / "salida_cuadre.txt")
        assert c.returncode in (0, 1), c.stdout + c.stderr
        # 4. indice del expediente
        (d / "indice_complemento.json").write_text(json.dumps(
            {"responsables": {"PT-P2": "Contador general"},
             "pendientes": [{"que_falta": "Estados financieros comparativos de la empresa", "por_que": "Sección 3 de la NIIF para las Pymes",
                             "norma": "[POR VERIFICAR]", "responsable": "Contador general", "bloquea": True}]}, ensure_ascii=False), encoding="utf-8")
        ix = cli_json("indice_expediente.py", d, "--anio", ANIO)
        indice = d / f"Indice_Expediente_Cierre_{ANIO}.xlsx"
        assert indice.is_file(), ix
        nombres = [word.name, indice.name, "cifras_notas.json", "salida_cuadre.txt"]
        return nombres, None, ("cuadre en REVISAR" if c.returncode else None), c.returncode != 0

    def cifras(self, emp, b):
        """El JSON que documenta el encabezado de cuadre_notas.py, con las cifras del balance ajustado (activos con su signo; pasivo, patrimonio e ingresos al reves)."""
        partidas = []
        for pid, concepto, estado, naturaleza, prefijos in NOTAS:
            if not b.filas_de(*prefijos):
                continue  # una nota sin cuentas con saldo no se redacta
            signo = 1 if naturaleza == "debito" else -1
            p = {"id": pid, "nota": int(pid), "concepto": concepto, "estado": estado, "naturaleza": naturaleza, "cuentas": prefijos, "cobertura": True,
                 "total_nota": signo * b.saldo(*prefijos)}
            if estado == "situacion":  # el comparativo de una nota de situacion es el saldo inicial del balance; el de resultados no se puede comprobar y no se pone
                p["total_2025"] = signo * b.saldo(*prefijos, campo="saldo_inicial")
            partidas.append(p)
        return {"empresa": emp["razon_social"], "corte": CORTE, "partidas": partidas,
                "sin_cifras": [{"nota": 9, "titulo": "Entidad que informa y bases de preparación"}],
                "totales_estados": {"activo": b.saldo("1"), "pasivo": -b.saldo("2"), "patrimonio": -b.saldo("3", "4", "5", "6", "7"),
                                    "resultado": -b.saldo("4", "5", "6", "7")}}

    def notas_word(self, emp, cifras, ruta):
        doc = docx.Document()
        doc.add_heading(emp["razon_social"], 0)
        doc.add_paragraph(f"NIT {emp['nit']}")
        doc.add_paragraph(f"Notas a los estados financieros individuales al 31 de diciembre de {ANIO} y {ANIO - 1}. Cifras en pesos colombianos. "
                          "Marco técnico: NIIF para las Pymes, Decreto 2420 de 2015 [POR VERIFICAR].")
        for p in cifras["partidas"]:
            doc.add_heading(f"Nota {p['nota']}. {p['concepto']}", 2)
            t = doc.add_table(rows=1, cols=3)
            t.rows[0].cells[0].text, t.rows[0].cells[1].text, t.rows[0].cells[2].text = "Concepto", str(ANIO), str(ANIO - 1)
            fila = t.add_row().cells
            fila[0].text, fila[1].text = p["concepto"], f"{p['total_nota']:,.0f}"
            fila[2].text = f"{p['total_2025']:,.0f}" if "total_2025" in p else "[NO DISPONIBLE]"
        doc.add_paragraph("[JUICIO DEL CONTADOR]: negocio en marcha y hechos posteriores quedan para su decisión.")
        doc.add_paragraph(P.DISCLAIMER)
        doc.save(ruta)

    def hacer_rev(self, d, emp, ins):
        ruta = d / P.nombre_entregable("REV", "excel", emp)
        ruta.write_text("# Informe de revisión independiente\n\nSin observaciones en esta prueba.\n\n" + P.DISCLAIMER + "\n", encoding="utf-8")
        return [ruta.name], None, None, False


def cierre(d, agentes, corridas):
    """Lo que hace /cierre con una empresa (.claude/commands/cierre.md, seccion 2), con los agentes de mentira."""
    lote_anterior = []
    for vuelta in range(30):
        sig = cli_json("estado_empresa.py", d, "--siguiente")
        for mid in lote_anterior:
            assert mid in sig["terminados"], f"{mid} se lanzó y no quedó terminado: {sig}"
        lote_anterior = []
        if vuelta == 0:
            for mid in sig["en_curso"]:  # interrumpidos de una corrida anterior
                r = cli("estado_empresa.py", d, "--modulo", mid, "--estado", "PENDIENTE")
                assert r.returncode == 0, r.stdout + r.stderr
        previos = {**sig["sin_insumos"], **sig["bloqueados_por_dependencia"]}
        for mid, falta in sig["sin_insumos"].items():
            r = cli("estado_empresa.py", d, "--modulo", mid, "--estado", "BLOQUEADO", "--nota", f"falta: {', '.join(falta)}")
            assert r.returncode == 0, r.stdout + r.stderr
        for mid, deps in sig["bloqueados_por_dependencia"].items():
            r = cli("estado_empresa.py", d, "--modulo", mid, "--estado", "BLOQUEADO", "--nota", f"depende de {', '.join(deps)}, que no va a correr")
            assert r.returncode == 0, r.stdout + r.stderr
        if previos or (vuelta == 0 and sig["en_curso"]):
            continue
        if not sig["listos"]:
            return sig
        lote = list(sig["listos"])
        for mid in lote:
            agentes.correr(d, mid)
        corridas.append(lote)
        lote_anterior = lote
    raise AssertionError("el ciclo no terminó en 30 vueltas")


def tabla(ruta, hoja, fila_enc=6):
    """Las filas de una hoja con encabezado en la fila 6 (la convención de las plantillas), como diccionarios; termina en la primera fila sin primera celda."""
    ws = openpyxl.load_workbook(ruta, data_only=True)[hoja]
    enc = next(ws.iter_rows(min_row=fila_enc, max_row=fila_enc, values_only=True))
    filas = []
    for r in ws.iter_rows(min_row=fila_enc + 1, values_only=True):
        if r[0] is None:
            break
        filas.append(dict(zip(enc, r)))
    return filas


def unico(carpeta, patron):
    encontrados = sorted(Path(carpeta).glob(patron))
    assert len(encontrados) == 1, f"{patron}: {[p.name for p in encontrados]}"
    return encontrados[0]


def textos(ruta):
    """Todo el texto de un archivo generado, para buscar lo que no debe estar."""
    s = ruta.suffix.lower()
    if s in (".md", ".txt", ".json", ".html"):
        yield ruta.read_text(encoding="utf-8")
    elif s == ".docx":
        d = docx.Document(ruta)
        yield from (p.text for p in d.paragraphs)
        yield from (c.text for t in d.tables for r in t.rows for c in r.cells)
    elif s == ".xlsx":
        for ws in openpyxl.load_workbook(ruta).worksheets:
            yield ws.title
            yield from (c for fila in ws.iter_rows(values_only=True) for c in fila if isinstance(c, str))


class TestFlujoCompleto(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp(prefix="flujo_"))
        cls.vinc = cls.tmp / "vinculada"
        cls.vinc.mkdir()
        construir(cls.vinc)
        cls.originales = TR.arbol_hash(cls.vinc)
        cls.agentes = Agentes()
        # A. recepcion
        cls.recepcion = cli("recepcion.py", cls.vinc, "--json")
        cls.tras_recepcion = TR.arbol_hash(cls.vinc)
        cls.sal = cls.vinc / "_Cierre_Salidas"
        cls.carpeta = {nit: next(cls.sal.glob(f"{nit}_*")) for nit in (NIT_A, NIT_B)}
        cls.sig0 = {nit: cli_json("estado_empresa.py", d, "--siguiente") for nit, d in cls.carpeta.items()}
        # B. el cierre de cada empresa, como /cierre; y una foto de cada carpeta para revisar esta primera corrida cuando termine la última
        cls.corridas, cls.sig_fin = {}, {}
        for nit, d in cls.carpeta.items():
            cls.corridas[nit] = []
            cls.sig_fin[nit] = cierre(d, cls.agentes, cls.corridas[nit])
        cls.foto = {nit: shutil.copytree(d, cls.tmp / "foto_primera_corrida" / d.name) for nit, d in cls.carpeta.items()}
        cls.estado = {nit: estado_de(d) for nit, d in cls.carpeta.items()}
        cls.huellas = {nit: huellas(d) for nit, d in cls.carpeta.items()}
        # C. la vista de todas las empresas
        cls.global_ = cli_json("estado_empresa.py", "--global", cls.sal)
        cls.tras_cierre = TR.arbol_hash(cls.vinc)
        # D. llega un documento nuevo: se repite la recepcion y el cierre
        agregar_inventario(cls.vinc)
        cls.recepcion_d = cli("recepcion.py", cls.vinc, "--json")
        cls.estado_d0 = {nit: estado_de(d) for nit, d in cls.carpeta.items()}
        cls.sig_d0 = {nit: cli_json("estado_empresa.py", d, "--siguiente") for nit, d in cls.carpeta.items()}
        cls.corridas_d, cls.sig_d = {}, {}
        for nit, d in cls.carpeta.items():
            cls.corridas_d[nit] = []
            cls.sig_d[nit] = cierre(d, cls.agentes, cls.corridas_d[nit])
        cls.estado_d = {nit: estado_de(d) for nit, d in cls.carpeta.items()}
        cls.huellas_d = {nit: huellas(d) for nit, d in cls.carpeta.items()}
        cls.global_d = cli_json("estado_empresa.py", "--global", cls.sal)
        cls.tras_d = TR.arbol_hash(cls.vinc)
        # E. una sesion interrumpida: el agente de M8 murio con el modulo EN_CURSO
        r = cli("estado_empresa.py", cls.carpeta[NIT_A], "--modulo", "M8", "--estado", "EN_CURSO")
        assert r.returncode == 0, r.stdout + r.stderr
        cls.estado_e0 = estado_de(cls.carpeta[NIT_A])
        cls.sig_e0 = cli_json("estado_empresa.py", cls.carpeta[NIT_A], "--siguiente")
        cls.corridas_e = []
        cls.sig_e = cierre(cls.carpeta[NIT_A], cls.agentes, cls.corridas_e)
        cls.estado_e = estado_de(cls.carpeta[NIT_A])
        cls.estado_final = {NIT_A: cls.estado_e, NIT_B: estado_de(cls.carpeta[NIT_B])}

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def modulos(self, nit, estado=None):
        return {k: v for k, v in (estado or self.estado)[nit]["modulos"].items()}

    # ---- A. recepcion
    def test_la_recepcion_no_toca_los_originales_y_deja_su_inventario(self):
        self.assertEqual(self.tras_recepcion, self.originales)
        self.assertEqual(self.tras_cierre, self.originales)  # ni el cierre completo
        self.assertEqual(self.recepcion.returncode, 1, self.recepcion.stderr)  # 1: hay alertas (el archivo sin identificar y el duplicado)
        inv = json.loads((self.sal / "_recepcion" / "inventario.json").read_text(encoding="utf-8"))
        self.assertGreaterEqual({a["codigo"] for a in inv["alertas"]}, {"SIN_CLASIFICAR", "SIN_EMPRESA", "DUPLICADO"})
        self.assertTrue((self.sal / "_recepcion" / "Inventario_Recepcion.xlsx").is_file())
        for d in self.carpeta.values():
            self.assertTrue((d / "FICHA_EMPRESA.md").is_file() and (d / "ESTADO_EMPRESA.md").is_file() and (d / "estado.json").is_file())

    def test_cada_empresa_arranca_con_lo_que_sus_documentos_permiten(self):
        a, b = self.sig0[NIT_A], self.sig0[NIT_B]
        self.assertEqual(a["listos"], ["P1", "BANCOS", "P12"])
        self.assertEqual(set(a["sin_insumos"]), {"P6", "P7", "P8", "P11"})
        self.assertEqual(b["listos"], ["P1"])
        self.assertEqual(set(b["sin_insumos"]), {"P3", "P4", "P5", "P6", "P7", "BANCOS", "P8", "P10", "P11", "P12"})
        self.assertEqual(a["bajo_demanda"], ["M7"])

    # ---- B. el cierre
    def test_las_olas_salen_en_el_orden_del_metodo(self):
        esperadas = {NIT_A: [{"P1", "BANCOS", "P12"}, {"P2", "P3", "P5", "P10", "M8"}, {"P4"}, {"P9"}, {"M9"}, {"REV"}],
                     NIT_B: [{"P1"}, {"P2", "M8"}, {"P9"}, {"M9"}, {"REV"}]}
        reg = {m["id"]: m for m in P.cargar_registro()["modulos"]}
        for nit, olas in esperadas.items():
            with self.subTest(empresa=nit):
                self.assertEqual([set(lote) for lote in self.corridas[nit]], olas)
                orden = [m for lote in self.corridas[nit] for m in lote]
                self.assertEqual(len(orden), len(set(orden)), "ningún módulo corre dos veces en una pasada")
                pos = {m: i for i, m in enumerate(orden)}
                for m in orden:
                    for dep in reg[m]["depende_de"]:
                        self.assertLess(pos[dep], pos[m], f"{dep} debía correr antes que {m}")
                    for usado in reg[m]["usa_si_existe"]:
                        if usado in pos and reg[usado]["onda"] < reg[m]["onda"]:
                            self.assertLess(pos[usado], pos[m], f"{usado} debía correr antes que {m}")
                self.assertEqual(orden[-1], "REV")
                self.assertNotIn("M7", orden)  # bajo demanda: solo con --con-m7

    def test_el_cierre_termina_sin_nada_por_lanzar(self):
        for nit in (NIT_A, NIT_B):
            sig = self.sig_fin[nit]
            self.assertEqual((sig["listos"], sig["esperando"], sig["en_curso"], sig["reejecutar"], sig["sin_insumos"], sig["bloqueados_por_dependencia"]),
                             ([], {}, [], [], {}, {}), nit)
            self.assertEqual(sig["bajo_demanda"], ["M7"])
            self.assertEqual(self.modulos(nit)["M7"]["estado"], "PENDIENTE")

    def test_el_estado_final_de_alfa_dice_que_paso_con_cada_modulo(self):
        esperado = {"P1": ("COMPLETADO", 1), "P2": ("COMPLETADO", 2), "P3": ("COMPLETADO", 1), "P4": ("PARCIAL", 0), "P5": ("COMPLETADO", 1),
                    "P6": ("BLOQUEADO", 0), "P7": ("BLOQUEADO", 0), "BANCOS": ("COMPLETADO", 0), "P8": ("BLOQUEADO", 0), "P9": ("PARCIAL", 1),
                    "P10": ("PARCIAL", 1), "P11": ("BLOQUEADO", 0), "P12": ("PARCIAL", 2), "M7": ("PENDIENTE", 0), "M8": ("COMPLETADO", 0),
                    "M9": ("PARCIAL", 0), "REV": ("COMPLETADO", 0)}
        self.assertEqual({k: (v["estado"], v["hallazgos"]) for k, v in self.modulos(NIT_A).items()}, esperado)

    def test_el_estado_final_de_beta_dice_que_paso_con_cada_modulo(self):
        bloqueados = ["P3", "P4", "P5", "P6", "P7", "BANCOS", "P8", "P10", "P11", "P12"]
        esperado = {m: ("BLOQUEADO", 0) for m in bloqueados}
        esperado.update({"P1": ("COMPLETADO", 0), "P2": ("COMPLETADO", 0), "P9": ("PARCIAL", 0), "M7": ("PENDIENTE", 0), "M8": ("COMPLETADO", 0),
                         "M9": ("PARCIAL", 0), "REV": ("COMPLETADO", 0)})
        self.assertEqual({k: (v["estado"], v["hallazgos"]) for k, v in self.modulos(NIT_B).items()}, esperado)

    def test_lo_que_no_corrio_o_quedo_a_medias_dice_por_que(self):
        for nit in (NIT_A, NIT_B):
            for mid, m in self.modulos(nit).items():
                if m["estado"] == "BLOQUEADO":
                    self.assertTrue(m["notas"].startswith("falta: "), (nit, mid, m["notas"]))
                    self.assertTrue(m["faltan_minimos"], (nit, mid))
                elif m["estado"] == "PARCIAL":
                    self.assertTrue(m["notas"].strip(), (nit, mid))
                elif m["estado"] == "COMPLETADO":
                    self.assertEqual(m["faltan_requeridos"], [], (nit, mid))  # solo se completa con todos los insumos
        self.assertIn("estados_financieros", self.modulos(NIT_A)["M9"]["notas"])
        self.assertIn("ficha_empresa", self.modulos(NIT_B)["M9"]["notas"])  # BETA no envió ficha

    def test_todo_entregable_registrado_existe_y_paso_por_el_verificador(self):
        verificados = set(self.agentes.verificados)
        for nit, d in self.carpeta.items():
            for mid, m in self.estado_final[nit]["modulos"].items():
                for nombre in m["entregables"]:
                    with self.subTest(empresa=nit, modulo=mid, archivo=nombre):
                        self.assertTrue((d / nombre).is_file())
                        if nombre.endswith((".xlsx", ".docx", ".md", ".html")):
                            self.assertIn((nit, nombre), verificados)

    @unittest.skipUnless(shutil.which("soffice"), "LibreOffice no está instalado")
    def test_los_libros_con_formulas_se_recalculan_sin_errores(self):
        d = self.carpeta[NIT_A]
        for nombre, modulo in (("PT-P1_Planeacion_Cierre_ALFA_SINTETICA.xlsx", "P1"), ("Matriz_Hallazgos_Consolidada_ALFA_SINTETICA.xlsx", None),
                               ("Balance_Ajustado_PRELIMINAR_ALFA_SINTETICA.xlsx", None), ("Tablero_Cierre_ALFA_SINTETICA.xlsx", "M8"),
                               (f"Indice_Expediente_Cierre_{ANIO}.xlsx", "M9")):
            with self.subTest(archivo=nombre):
                v = cli_json("verificar_entregable.py", d / nombre, *(["--modulo", modulo] if modulo else []), "--recalcular", ok=(0, 1))
                self.assertEqual((v["errores"], v["avisos"]), ([], []))

    # ---- lo que los scripts dejan para el paso siguiente
    def test_los_identificadores_de_hallazgo_son_unicos_y_el_iva_sigue_la_numeracion(self):
        ids = [h["id_hallazgo"] for h in tabla(unico(self.foto[NIT_A], "Matriz_Hallazgos_Consolidada_*.xlsx"), "Matriz_hallazgos")]
        self.assertEqual(len(ids), len(set(ids)))
        self.assertEqual(set(ids), {"H-P1-01", "H-P2-01", "H-P2-02", "H-P3-01", "H-P5-01", "H-P9-01", "H-F-01", "H-IVA-01", "H-IVA-02"})
        for periodo, esperado in (("2026P01", "H-IVA-01"), ("2026P02", "H-IVA-02")):  # el segundo período no repite el número del primero
            papel = self.foto[NIT_A] / f"PT-IVA_Papel_Trabajo_300_ALFA_SINTETICA_{periodo}.xlsx"
            self.assertEqual([h["id_hallazgo"] for h in tabla(papel, "Hallazgos")], [esperado])

    def test_la_matriz_consolida_lo_que_dejaron_los_papeles_con_la_prioridad_de_la_materialidad(self):
        matriz = tabla(unico(self.foto[NIT_A], "Matriz_Hallazgos_Consolidada_*.xlsx"), "Matriz_hallazgos")
        por_id = {h["id_hallazgo"]: h for h in matriz}
        self.assertEqual({k: v["estado"] for k, v in por_id.items() if v["estado"] == "PROPUESTO"}, {"H-P2-01": "PROPUESTO", "H-P5-01": "PROPUESTO"})
        self.assertEqual(sum(h["estado"] == "PRESUNTA" for h in matriz), 7)  # sin asiento no hay propuesta: queda presunta para el contador
        # materialidad 75.000: Alta desde 75.000, Media desde el 5 % de ella (3.750), Baja por debajo
        self.assertEqual({k: v["prioridad"] for k, v in por_id.items()},
                         {"H-P1-01": "Alta", "H-P2-01": "Alta", "H-P2-02": "Alta", "H-P3-01": "Media", "H-P5-01": "Alta", "H-P9-01": "Media",
                          "H-F-01": "Baja", "H-IVA-01": "Baja", "H-IVA-02": "Baja"})
        self.assertEqual([a["id_hallazgo"] for a in tabla(unico(self.foto[NIT_A], "Matriz_Hallazgos_Consolidada_*.xlsx"), "Asientos_propuestos")], ["H-P2-01", "H-P5-01"])
        self.assertEqual(tabla(unico(self.foto[NIT_B], "Matriz_Hallazgos_Consolidada_*.xlsx"), "Matriz_hallazgos"), [])  # una empresa sin hallazgos sigue su camino

    def test_el_balance_ajustado_aplica_los_asientos_propuestos_y_sigue_cuadrando(self):
        origen = LB.leer_balance(self.vinc / "Balance de prueba por terceros dic 2026.xlsx")
        ajustado = LB.leer_balance(unico(self.foto[NIT_A], "Balance_Ajustado_PRELIMINAR_*.xlsx"), usar_ajustado=True)
        self.assertEqual(origen.saldo("13050501"), 3700000)
        self.assertEqual(ajustado.saldo("13050501"), 4000000)           # el saldo crédito de Cliente Tres se reclasificó
        self.assertEqual(ajustado.saldo("28050501"), -300000)            # al pasivo: cuenta nueva, saldo crédito
        self.assertEqual(ajustado.saldo("13990501"), -80000)             # deterioro de cartera
        self.assertEqual(ajustado.saldo("51991001"), 80000)              # y su gasto
        self.assertEqual(-ajustado.saldo("4", "5"), origen.saldo("4") * -1 - origen.saldo("5") - 80000)  # el resultado baja en lo que sube el gasto
        self.assertLess(abs(ajustado.saldo()), 1)                        # el balance ajustado suma cero
        self.assertLess(abs(origen.saldo()), 1)
        sin_ajustes = LB.leer_balance(unico(self.foto[NIT_B], "Balance_Ajustado_PRELIMINAR_*.xlsx"), usar_ajustado=True)
        self.assertEqual((sin_ajustes.saldo("11"), sin_ajustes.saldo("31"), sin_ajustes.saldo()), (1000000, -800000, 0))

    def test_las_notas_cuadran_con_el_balance_ajustado_en_las_dos_empresas(self):
        esperado = {NIT_A: {"activo": 9230000, "pasivo": 3800000, "patrimonio": 5430000, "resultado": 1420000, "notas": 8},
                    NIT_B: {"activo": 1000000, "pasivo": 0, "patrimonio": 1000000, "resultado": 200000, "notas": 4}}
        for nit, e in esperado.items():
            with self.subTest(empresa=nit):
                d = self.foto[nit]
                cifras = json.loads((d / "cifras_notas.json").read_text(encoding="utf-8"))
                self.assertEqual(cifras["totales_estados"], {k: e[k] for k in ("activo", "pasivo", "patrimonio", "resultado")})
                self.assertEqual(len(cifras["partidas"]), e["notas"])
                self.assertEqual(cifras["totales_estados"]["activo"], cifras["totales_estados"]["pasivo"] + cifras["totales_estados"]["patrimonio"])
                self.assertIn("RESULTADO: TODO CUADRA", (d / "salida_cuadre.txt").read_text(encoding="utf-8"))
                cuadre = json.loads((d / "salida_cuadre.json").read_text(encoding="utf-8"))
                self.assertEqual((cuadre["resultado"], cuadre["revisar"], cuadre["cobertura_ok"]), ("TODO CUADRA", 0, True))

    def test_el_indice_del_expediente_dice_lo_que_hay_y_lo_que_falta_sin_inventar(self):
        filas = {f["Referencia"]: f for f in tabla(unico(self.foto[NIT_A], "Indice_Expediente_Cierre_*.xlsx"), "Indice") if f["Referencia"]}
        esperado = {"PT-P1": "ELABORADO", "PT-P2": "ELABORADO", "PT-P3": "ELABORADO", "PT-P4": "PARCIAL", "PT-P5": "ELABORADO", "PT-P6": "PENDIENTE",
                    "PT-P7": "PENDIENTE", "PT-P7b": "ELABORADO", "PT-P8": "PENDIENTE", "PT-P9": "BLOQUEA PRESENTACIÓN", "PT-F": "BLOQUEA PRESENTACIÓN",
                    "PT-G": "PENDIENTE", "PT-IVA": "PARCIAL", "NOTAS": "ELABORADO", "CUADRE": "ELABORADO", "BAL": "ELABORADO", "FICHA": "ELABORADO",
                    "POL": "ELABORADO", "EEFF": "BLOQUEA PRESENTACIÓN"}
        self.assertEqual({k: v["Estado"] for k, v in filas.items()}, esperado)
        self.assertEqual(filas["PT-P2"]["Hallazgos relacionados"], "H-P2-01, H-P2-02")
        self.assertIn("Bloqueado: falta: inventario_valorizado", filas["PT-P6"]["Observación"])
        self.assertIn("TODO CUADRA", filas["CUADRE"]["Observación"])
        # M9 arma este índice cuando todavía figura EN_CURSO: la frase de «confirme que esté completo» no puede quedar en lo que se entrega
        self.assertNotIn("EN_CURSO", filas["NOTAS"]["Observación"])
        self.assertIn("1 juicio del contador por resolver, 2 datos no disponibles, 1 norma por verificar", filas["NOTAS"]["Observación"])
        # el único cargo que consta es el que M9 escribió en el complemento; los demás no se inventan
        self.assertEqual({k for k, v in filas.items() if v["Responsable (cargo, según las políticas)"] != "[NO DISPONIBLE]"}, {"PT-P2"})
        pendientes = tabla(unico(self.foto[NIT_A], "Indice_Expediente_Cierre_*.xlsx"), "Pendientes_para_presentar")
        self.assertIn(("Estados financieros comparativos de la empresa", "SÍ"), {(p["Qué falta"], p["¿Bloquea la presentación?"]) for p in pendientes})
        cruzadas = {f["Nota"]: f for f in tabla(unico(self.foto[NIT_A], "Indice_Expediente_Cierre_*.xlsx"), "Referencias_cruzadas")}
        self.assertEqual({k: v["Resultado del cuadre (OK/REVISAR)"] for k, v in cruzadas.items()}, {**{str(n): "OK" for n in range(1, 9)}, "9": "NO APLICA"})
        beta = {f["Referencia"]: f["Estado"] for f in tabla(unico(self.foto[NIT_B], "Indice_Expediente_Cierre_*.xlsx"), "Indice") if f["Referencia"]}
        self.assertEqual((beta["PT-P1"], beta["PT-P2"], beta["PT-P3"], beta["PT-P9"], beta["EEFF"]),
                         ("ELABORADO", "ELABORADO", "PENDIENTE", "BLOQUEA PRESENTACIÓN", "BLOQUEA PRESENTACIÓN"))

    def test_la_vista_global_cuenta_los_modulos_de_cada_empresa(self):
        por_nit = {g["nit"]: g for g in self.global_}
        self.assertEqual(por_nit[NIT_A]["conteo"], {"PENDIENTE": 1, "EN_CURSO": 0, "COMPLETADO": 7, "PARCIAL": 5, "BLOQUEADO": 4, "NO_APLICA": 0})
        self.assertEqual(por_nit[NIT_B]["conteo"], {"PENDIENTE": 1, "EN_CURSO": 0, "COMPLETADO": 4, "PARCIAL": 2, "BLOQUEADO": 10, "NO_APLICA": 0})
        for g in self.global_:
            self.assertEqual((g["listos"], g["reejecutar"], g["sin_insumos"]), ([], [], []))

    def test_nada_de_lo_que_generan_los_scripts_lleva_raya_larga_ni_marcadores_inventados(self):
        oficiales = {"[NO DISPONIBLE]", "[POR VERIFICAR]", "[JUICIO DEL CONTADOR]", "[PENDIENTE]"}
        revisados = 0
        for ruta in sorted(self.sal.rglob("*")):
            if not ruta.is_file():
                continue
            revisados += 1
            for t in textos(ruta):
                self.assertNotIn(RAYA, t, ruta.name)
                self.assertLessEqual(set(re.findall(r"\[[A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ ]{2,}\]", t)), oficiales, ruta.name)
        self.assertGreater(revisados, 50)

    # ---- D. llega un documento nuevo
    def test_el_documento_nuevo_se_reconoce_y_marca_solo_lo_que_se_apoyaba_en_el(self):
        self.assertEqual(self.recepcion_d.returncode, 1, self.recepcion_d.stderr)  # las alertas de antes siguen ahí
        self.assertEqual(self.tras_d, {**self.originales, "Inventario valorizado dic 2026.xlsx": self.tras_d["Inventario valorizado dic 2026.xlsx"]})  # el original nuevo, nada más
        marcados = {k for k, v in self.estado_d0[NIT_A]["modulos"].items() if v.get("reejecutar")}
        self.assertEqual(marcados, {"P9", "M9", "REV"})  # P9 usa lo de P6; M9 depende de P9; REV revisa todo
        sig = self.sig_d0[NIT_A]
        self.assertEqual(sig["listos"], ["P6"])
        self.assertEqual(sig["esperando"], {"P9": ["P6"], "M9": ["P9"], "REV": ["P6", "P9", "M9"]})
        self.assertEqual(set(sig["bloqueados"]), {"P7", "P8", "P11"})  # lo demás sigue sin insumos
        self.assertEqual(self.modulos(NIT_A, self.estado_d0)["P6"]["estado"], "PENDIENTE")  # el bloqueo se levanta solo
        self.assertFalse([k for k, v in self.estado_d0[NIT_B]["modulos"].items() if v.get("reejecutar")])  # BETA no tenía nada que ver

    def test_solo_se_repite_lo_que_dependia_del_documento_nuevo(self):
        self.assertEqual([set(lote) for lote in self.corridas_d[NIT_A]], [{"P6"}, {"P9"}, {"M9"}, {"REV"}])
        self.assertEqual(self.corridas_d[NIT_B], [])
        cambiados = {n for n in self.huellas_d[NIT_A] if self.huellas[NIT_A].get(n) != self.huellas_d[NIT_A][n]}
        for unchanged in ("PT-P1_Planeacion_Cierre_ALFA_SINTETICA.xlsx", "PT-P2_Depuracion_Saldos_ALFA_SINTETICA.xlsx", "PT-P3_Causacion_Corte_ALFA_SINTETICA.xlsx",
                          "PT-P4_Circularizacion_ALFA_SINTETICA.xlsx", "PT-P5_Deterioro_Cartera_ALFA_SINTETICA.xlsx", "PT-F_DIAN_vs_Contabilidad_ALFA_SINTETICA.xlsx",
                          "Conciliacion_Bancaria_ALFA_SINTETICA_MAR2026.xlsx", "Tablero_Cierre_ALFA_SINTETICA.xlsx", "Dashboard_Cierre_ALFA_SINTETICA.html",
                          "PT-IVA_Papel_Trabajo_300_ALFA_SINTETICA_2026P01.xlsx", "PT-IVA_Papel_Trabajo_300_ALFA_SINTETICA_2026P02.xlsx"):
            self.assertNotIn(unchanged, cambiados)
        for nuevo in ("PT-P6_Inventarios_ALFA_SINTETICA.xlsx", "Informe_PT-P6_ALFA_SINTETICA.docx"):
            self.assertIn(nuevo, cambiados)
            self.assertNotIn(nuevo, self.huellas[NIT_A])
        for rehecho in ("PT-P9_Revision_Final_Cierre_ALFA_SINTETICA.xlsx", "Notas_EEFF_2026_ALFA_SINTETICA.docx", "Matriz_Hallazgos_Consolidada_ALFA_SINTETICA.xlsx",
                        "Balance_Ajustado_PRELIMINAR_ALFA_SINTETICA.xlsx", "Indice_Expediente_Cierre_2026.xlsx", "salida_cuadre.txt"):
            self.assertIn(rehecho, cambiados)
        tocados = {n for n in self.huellas_d[NIT_B] if self.huellas[NIT_B].get(n) != self.huellas_d[NIT_B][n]}
        self.assertEqual(tocados - {"estado.json", "ESTADO_EMPRESA.md"}, set(), "BETA no cambia ningún papel")  # la recepción solo reescribe el estado con la hora nueva
        self.assertEqual(self.estado_d[NIT_B]["modulos"], self.estado[NIT_B]["modulos"], "ni el estado de un solo módulo de BETA")

    def test_el_resultado_final_incorpora_el_documento_nuevo(self):
        d = self.carpeta[NIT_A]
        m = self.modulos(NIT_A, self.estado_d)
        self.assertEqual((m["P6"]["estado"], m["P6"]["hallazgos"]), ("PARCIAL", 1))  # le falta la política de inventarios: lo dice
        self.assertIn("politica_inventarios", m["P6"]["notas"])
        self.assertFalse([k for k, v in m.items() if v.get("reejecutar")])  # las marcas se limpian al volver a correr
        self.assertEqual(self.sig_d[NIT_A]["bloqueados"], ["P7", "P8", "P11"])
        ids = {h["id_hallazgo"] for h in tabla(unico(d, "Matriz_Hallazgos_Consolidada_*.xlsx"), "Matriz_hallazgos")}
        self.assertIn("H-P6-01", ids)
        self.assertEqual(len(ids), 10)
        b = LB.leer_balance(unico(d, "Balance_Ajustado_PRELIMINAR_*.xlsx"), usar_ajustado=True)
        self.assertEqual((b.saldo("14"), b.saldo("14999501"), b.saldo("51991002")), (8000, -2000, 2000))  # el deterioro del inventario entró al balance
        self.assertLess(abs(b.saldo()), 1)
        cifras = json.loads((d / "cifras_notas.json").read_text(encoding="utf-8"))
        self.assertEqual(cifras["totales_estados"], {"activo": 9228000, "pasivo": 3800000, "patrimonio": 5428000, "resultado": 1418000})
        self.assertIn("RESULTADO: TODO CUADRA", (d / "salida_cuadre.txt").read_text(encoding="utf-8"))
        filas = {f["Referencia"]: f["Estado"] for f in tabla(unico(d, "Indice_Expediente_Cierre_*.xlsx"), "Indice") if f["Referencia"]}
        self.assertEqual(filas["PT-P6"], "PARCIAL")
        self.assertEqual(self.global_d[0]["conteo"], {"PENDIENTE": 1, "EN_CURSO": 0, "COMPLETADO": 7, "PARCIAL": 6, "BLOQUEADO": 3, "NO_APLICA": 0})
        self.assertEqual(self.global_d[1]["conteo"], self.global_[1]["conteo"])

    # ---- E. sesion interrumpida
    def test_un_modulo_que_quedo_en_curso_porque_murio_su_agente_se_repite(self):
        self.assertEqual(self.sig_e0["en_curso"], ["M8"])
        self.assertEqual(self.estado_e0["modulos"]["REV"]["reejecutar"], True)  # lo que se apoyaba en M8 queda marcado: el revisor lo revisa todo
        self.assertEqual(self.corridas_e, [["M8"], ["REV"]])
        self.assertEqual((self.sig_e["en_curso"], self.sig_e["listos"], self.sig_e["esperando"], self.sig_e["reejecutar"]), ([], [], {}, []))
        self.assertEqual(self.estado_e["modulos"]["M8"]["estado"], "COMPLETADO")


if __name__ == "__main__":
    unittest.main()
