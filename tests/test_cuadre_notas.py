# -*- coding: utf-8 -*-
"""Pruebas de cuadre_notas.py (cuadre de las notas contra el balance ajustado). Datos sintéticos inventados para la prueba.

El script se corre como lo corre el agente de notas: en un proceso aparte, con python -I y rutas explícitas.
"""
import copy
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
SCRIPT = RAIZ / "scripts" / "cuadre_notas.py"

import openpyxl

RAYA = chr(0x2014)
ENC = ["Nivel", "Transaccional", "Código cuenta contable", "Nombre cuenta contable", "Identificación tercero", "Nombre tercero",
       "Saldo inicial", "Movimiento débito", "Movimiento crédito", "Saldo final"]
# (nivel, transaccional, código, nombre, nit, tercero, inicial, débito, crédito, final)
FILAS = [
    ("Clase", "No", "1", "Activo", None, None, 7500000, 2000000, 500000, 9000000),
    ("Auxiliar", "Sí", "11100501", "Bancos", "900000001", "ALFA SINTETICA", 3500000, 2000000, 500000, 5000000),
    ("Auxiliar", "Sí", "13050501", "Clientes nacionales", "800000011", "Cliente Uno", 3000000, 0, 0, 3000000),
    ("Auxiliar", "Sí", "13050501", "Clientes nacionales", "800000012", "Cliente Dos", 1000000, 0, 0, 1000000),
    ("Auxiliar", "Sí", "22050101", "Proveedores nacionales", "800000021", "Proveedor Uno", -2000000, 0, 0, -2000000),
    ("Auxiliar", "Sí", "22050101", "Proveedores nacionales", "800000022", "Proveedor Dos", -1500000, 0, 0, -1500000),
    ("Auxiliar", "Sí", "31050501", "Capital social", "900000001", "ALFA SINTETICA", -4000000, 0, 0, -4000000),
    ("Auxiliar", "Sí", "41350501", "Comercio al por mayor", "900000001", "ALFA SINTETICA", 0, 0, 2000000, -2000000),
    ("Auxiliar", "Sí", "51050501", "Gastos de personal", "900000001", "ALFA SINTETICA", 0, 500000, 0, 500000),
]
# Con una cuenta de la clase 7 (costos de producción): bancos baja 300.000 y el costo sube 300.000.
FILAS7 = [f if f[2] != "11100501" else f[:9] + (4700000,) for f in FILAS] + [
    ("Auxiliar", "Sí", "73050501", "Costos de producción", "900000001", "ALFA SINTETICA", 0, 300000, 0, 300000)]
ER_2025 = [["Ingresos de actividades ordinarias", 1800000], ["Gastos de administración", -400000]]


def crear_balance(ruta, filas=FILAS, enc=ENC, er=ER_2025, ajustado=None):
    """ajustado: {código: saldo final ajustado}; agrega la columna «Saldo final ajustado»."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Balance"
    ws["A1"], ws["A2"] = "ALFA SINTETICA S.A.S.", "Balance de prueba por terceros"
    encabezado = list(enc) + (["Saldo final ajustado"] if ajustado is not None else [])
    for j, h in enumerate(encabezado, 1):
        ws.cell(5, j, h)
    for i, f in enumerate(filas, 6):
        for j, v in enumerate(f, 1):
            ws.cell(i, j, v)
        if ajustado is not None:
            ws.cell(i, len(enc) + 1, ajustado.get(f[2], f[9]))
    if er:
        w2 = wb.create_sheet("ER_2025")
        for r in er:
            w2.append(r)
    wb.save(ruta)


def partida(id_, concepto, estado, naturaleza, cuentas, total, anterior=None, lineas=None, **extra):
    p = {"id": id_, "nota": int(id_[0]) if id_[0].isdigit() else 0, "concepto": concepto, "estado": estado, "naturaleza": naturaleza,
         "cuentas": cuentas, "cobertura": True, "total_nota": total}
    if anterior is not None:
        p["total_2025"] = anterior
    if lineas is not None:
        p["lineas"] = lineas
    p.update(extra)
    return p


def cifras_base():
    return {"empresa": "ALFA SINTETICA S.A.S.", "corte": "2026-12-31", "partidas": [
        partida("1", "Efectivo y equivalentes", "situacion", "debito", ["11"], 5000000, 3500000, [{"concepto": "Bancos", "cuentas": ["1110"], "valor": 5000000}]),
        partida("2", "Deudores comerciales", "situacion", "debito", ["13"], 4000000, 4000000, [{"concepto": "Clientes nacionales", "cuentas": ["1305"], "valor": 4000000}]),
        partida("3", "Proveedores", "situacion", "credito", ["22"], 3500000, 3500000),
        partida("4", "Patrimonio", "situacion", "credito", ["31", "41", "51"], 5500000, 4000000),
        partida("5", "Ingresos", "resultados", "credito", ["41"], 2000000, 1800000, rubro_2025=["Ingresos de actividades ordinarias"]),
        partida("6", "Gastos de administración", "resultados", "debito", ["51"], 500000, 400000, rubro_2025=["Gastos de administración"]),
    ], "totales_estados": {"activo": 9000000, "pasivo": 3500000, "patrimonio": 5500000, "resultado": 1500000}}


def cifras7():
    d = cifras_base()
    d["partidas"][0].update(total_nota=4700000, lineas=[{"concepto": "Bancos", "cuentas": ["1110"], "valor": 4700000}])
    d["partidas"][3].update(cuentas=["31", "41", "51", "73"], total_nota=5200000)
    d["partidas"].append(partida("7", "Costos de producción", "resultados", "debito", ["73"], 300000))
    d["totales_estados"] = {"activo": 8700000, "pasivo": 3500000, "patrimonio": 5200000, "resultado": 1200000}
    return d


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="cuadre_"))
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)
        self.balance = self.tmp / "Balance.xlsx"
        crear_balance(self.balance)

    def correr(self, cifras, balance=None, salida="salida.txt", escribir=True, extra=()):
        ruta = self.tmp / "cifras_notas.json"
        if escribir:
            ruta.write_text(cifras if isinstance(cifras, str) else json.dumps(cifras, ensure_ascii=False), encoding="utf-8")
        args = [sys.executable, "-I", str(SCRIPT), "--balance", str(balance or self.balance), "--cifras", str(ruta)]
        if salida:
            args += ["--salida", str(self.tmp / salida)]
        r = subprocess.run(args + list(extra), capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=str(self.tmp), timeout=120)
        return r

    def texto(self, salida="salida.txt"):
        return (self.tmp / salida).read_text(encoding="utf-8")

    def json_de(self, salida="salida.json"):
        return json.loads((self.tmp / salida).read_text(encoding="utf-8"))


class TestCuadre(Base):
    def test_todo_consistente_cuadra_y_sale_con_cero(self):
        r = self.correr(cifras_base())
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertIn("RESULTADO: TODO CUADRA", r.stdout)
        self.assertEqual(self.texto().strip(), r.stdout.split("\n\nGuardado en")[0].strip())
        self.assertNotIn("REVISAR", self.texto().replace("OK/REVISAR", "").replace("si dice REVISAR", ""))

    def test_un_total_de_nota_distinto_del_balance_queda_en_revisar_y_sale_con_uno(self):
        d = cifras_base()
        d["partidas"][1]["total_nota"] = 4100000
        d["partidas"][1]["lineas"][0]["valor"] = 4100000
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertIn("punto(s) en REVISAR", r.stdout)
        self.assertRegex(self.texto(), r"2 +\| +13 +\| +4\.000\.000 +\| +4\.100\.000 +\| +100\.000 +\| +REVISAR")

    def test_la_tolerancia_es_de_un_peso(self):
        d = cifras_base()
        d["partidas"][2]["total_nota"] = 3500001
        self.assertEqual(self.correr(d).returncode, 0)
        d["partidas"][2]["total_nota"] = 3500002
        self.assertEqual(self.correr(d).returncode, 1)

    def test_una_linea_que_no_coincide_con_su_cuenta_queda_en_revisar(self):
        d = cifras_base()
        d["partidas"][0]["lineas"] = [{"concepto": "Bancos", "cuentas": ["1110"], "valor": 4000000}, {"concepto": "Otros", "valor": 1000000}]
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertRegex(self.texto(), r"Bancos \[1110\] +\| +5\.000\.000 +\| +4\.000\.000 +\| +-1\.000\.000 +\| +REVISAR")

    def test_la_suma_de_las_lineas_debe_dar_el_total_de_la_nota(self):
        d = cifras_base()
        d["partidas"][0]["lineas"] = [{"concepto": "Bancos", "cuentas": ["1110"], "valor": 5000000}, {"concepto": "Caja", "valor": 700000}]
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertRegex(self.texto(), r"1 +\| +\(suma de líneas\) +\| +5\.700\.000 +\| +5\.000\.000 +\| +-700\.000 +\| +REVISAR")

    def test_una_cuenta_con_saldo_que_ninguna_nota_cubre_queda_en_revisar(self):
        d = cifras_base()
        d["partidas"] = [p for p in d["partidas"] if p["id"] != "5"]
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertIn("REVISAR · sin nota: 41350501", self.texto())

    def test_una_cuenta_en_dos_notas_principales_queda_en_revisar(self):
        d = cifras_base()
        d["partidas"].append(partida("5b", "Ingresos otra vez", "resultados", "credito", ["41"], 2000000))
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertIn("REVISAR · en dos notas (5, 5b): 41350501", self.texto())

    def test_una_partida_de_control_adicional_no_cuenta_para_la_cobertura(self):
        d = cifras_base()
        d["partidas"].append(partida("5b", "Control adicional de ingresos", "resultados", "credito", ["41"], 2000000, cobertura=False))
        self.assertEqual(self.correr(d).returncode, 0)

    def test_el_comparativo_del_ano_anterior_se_compara_con_el_saldo_inicial(self):
        d = cifras_base()
        d["partidas"][0]["total_2025"] = 3400000
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertRegex(self.texto(), r"1 +\| +Saldo Inicial +\| +3\.500\.000 +\| +3\.400\.000 +\| +-100\.000 +\| +REVISAR")

    def test_el_comparativo_de_resultados_sale_de_la_hoja_er_2025(self):
        d = cifras_base()
        d["partidas"][4]["total_2025"] = 1700000
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertRegex(self.texto(), r"5 +\| +ER_2025: Ingresos de actividades ordinarias +\| +1\.800\.000 +\| +1\.700\.000 +\| +-100\.000 +\| +REVISAR")

    def test_un_rubro_que_no_esta_en_er_2025_queda_en_revisar(self):
        d = cifras_base()
        d["partidas"][4]["rubro_2025"] = ["Rubro inexistente"]
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertIn("ER_2025: Rubro inexistente", self.texto())

    def test_un_comparativo_de_resultados_sin_rubro_queda_en_revisar(self):
        d = cifras_base()
        del d["partidas"][4]["rubro_2025"]
        self.assertEqual(self.correr(d).returncode, 1)

    def test_sin_total_del_ano_anterior_no_se_compara(self):
        d = cifras_base()
        for p in d["partidas"]:
            p.pop("total_2025", None)
            p.pop("rubro_2025", None)
        r = self.correr(d)
        self.assertEqual(r.returncode, 0)
        self.assertNotIn("C. COMPARATIVO", self.texto())

    def test_los_totales_de_los_estados_se_verifican_contra_el_balance(self):
        d = cifras_base()
        d["totales_estados"]["activo"] = 9100000
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertRegex(self.texto(), r"activo +\| +balance +\| +9\.000\.000 +\| +9\.100\.000 +\| +100\.000 +\| +REVISAR")

    def test_el_balance_cuadra_activo_igual_pasivo_mas_patrimonio(self):
        self.assertRegex(self.correr(cifras_base()).stdout, r"A − P − Pat +\| +balance +\| +0 +\| +0 +\| +0 +\| +OK")

    def test_un_total_de_estados_que_no_es_numero_queda_en_revisar(self):
        d = cifras_base()
        d["totales_estados"]["pasivo"] = "no sé"
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertRegex(self.texto(), r"pasivo +\| +balance +\| +3\.500\.000 +\| +n/d +\| +n/d +\| +REVISAR")

    def test_sin_totales_de_estados_no_se_hace_esa_verificacion(self):
        d = cifras_base()
        del d["totales_estados"]
        r = self.correr(d)
        self.assertEqual(r.returncode, 0)
        self.assertNotIn("E. TOTALES", self.texto())

    def test_los_numeros_se_aceptan_con_formato_colombiano_y_entre_parentesis(self):
        d = cifras_base()
        d["partidas"][1]["total_nota"] = "$ 4.000.000"
        d["partidas"][1]["lineas"][0]["valor"] = "4.000.000"
        d["partidas"][2]["total_nota"] = "3.500.000,00"
        self.assertEqual(self.correr(d).returncode, 0)

    def test_una_partida_sin_cuentas_o_sin_total_numerico_se_reporta(self):
        d = cifras_base()
        d["partidas"].append({"id": "9", "concepto": "Sin cuentas", "total_nota": 1})
        d["partidas"].append({"id": "10", "concepto": "Sin total", "cuentas": ["11"], "total_nota": "mucho"})
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertIn("REVISAR · formato: la partida 9 no trae cuentas", self.texto())
        self.assertIn("REVISAR · formato: la partida 10 no trae total_nota numérico", self.texto())

    def test_los_campos_que_faltan_se_asumen_y_se_avisa(self):
        d = cifras_base()
        for k in ("estado", "naturaleza"):
            del d["partidas"][2][k]
        r = self.correr(d)
        self.assertEqual(r.returncode, 0)
        self.assertIn("AVISO · partida 3: sin «estado» válido; se asume situacion", self.texto())
        self.assertIn("AVISO · partida 3: sin «naturaleza» válida; se asume credito", self.texto())

    def test_las_cuentas_pueden_venir_como_texto_separado_por_comas(self):
        d = cifras_base()
        d["partidas"][3]["cuentas"] = "31; 41, 51"
        self.assertEqual(self.correr(d).returncode, 0)

    def test_el_json_puede_ser_una_lista_de_partidas(self):
        r = self.correr(cifras_base()["partidas"])
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertIn("RESULTADO: TODO CUADRA", r.stdout)

    def test_las_notas_sin_cifras_se_listan(self):
        d = cifras_base()
        d["sin_cifras"] = [{"nota": 1, "titulo": "Entidad que informa"}]
        self.correr(d)
        self.assertIn("Notas sin cifra de balance (no se cuadran; revisión del contador): 1 Entidad que informa", self.texto())

    def test_sin_salida_el_resultado_queda_junto_al_json(self):
        r = self.correr(cifras_base(), salida=None)
        self.assertEqual(r.returncode, 0)
        self.assertTrue((self.tmp / "salida_cuadre.txt").is_file())

    def test_json_invalido_o_archivos_que_no_existen_dan_mensaje_claro(self):
        r = self.correr("{no es json")
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("El JSON de cifras no es válido", r.stderr)
        r = self.correr(cifras_base(), balance=self.tmp / "no_existe.xlsx")
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("No existe el balance", r.stderr)
        (self.tmp / "cifras_notas.json").unlink()
        r = self.correr(cifras_base(), escribir=False)
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("No existe el JSON de cifras", r.stderr)

    def test_sin_indicar_el_balance_o_las_cifras_no_busca_en_carpetas_por_defecto(self):
        """El script no adivina rutas: la carpeta de cada empresa la fija quien lo corre."""
        for falta, args in (("--balance", ["--cifras", str(self.tmp / "cifras_notas.json")]),
                            ("--cifras", ["--balance", str(self.balance)]),
                            ("--balance", [])):
            with self.subTest(falta=falta, args=args):
                r = subprocess.run([sys.executable, "-I", str(SCRIPT), *args], capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=str(self.tmp), timeout=120)
                self.assertEqual(r.returncode, 2, r.stdout + r.stderr)
                error = [l for l in r.stderr.splitlines() if "error:" in l]
                self.assertEqual(len(error), 1, r.stderr)
                self.assertIn(falta, error[0])
                self.assertNotIn("No existe", r.stderr)

    def test_usa_el_saldo_final_ajustado_cuando_el_balance_lo_trae(self):
        ajustado = self.tmp / "Ajustado.xlsx"
        crear_balance(ajustado, ajustado={"11100501": 4900000, "51050501": 600000})
        d = cifras_base()
        self.assertEqual(self.correr(d, balance=ajustado).returncode, 1)
        d["partidas"][0].update(total_nota=4900000, lineas=[{"concepto": "Bancos", "cuentas": ["1110"], "valor": 4900000}])
        d["partidas"][3]["total_nota"] = 5400000
        d["partidas"][5]["total_nota"] = 600000
        d["totales_estados"] = {"activo": 8900000, "pasivo": 3500000, "patrimonio": 5400000, "resultado": 1400000}
        r = self.correr(d, balance=ajustado)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertNotIn("sin ajustes", r.stdout)

    def test_sin_columna_ajustada_usa_saldo_final_y_lo_avisa(self):
        r = self.correr(cifras_base())
        self.assertIn("AVISO: el balance no trae «Saldo final ajustado»; se usa «Saldo final» (sin ajustes).", r.stdout)

    def test_una_fila_de_totales_sin_codigo_no_estorba(self):
        filas = list(FILAS) + [("", "", None, "TOTAL", None, None, 0, 2000000, 2000000, 0)]
        crear_balance(self.balance, filas=filas)
        self.assertEqual(self.correr(cifras_base()).returncode, 0)

    def test_una_hoja_que_no_se_llama_balance_se_lee_igual(self):
        wb = openpyxl.load_workbook(self.balance)
        wb["Balance"].title = "Hoja1"
        wb.save(self.balance)
        self.assertEqual(self.correr(cifras_base()).returncode, 0)

    def test_sin_el_encabezado_de_codigo_de_cuenta_dice_cual_falta(self):
        wb = openpyxl.load_workbook(self.balance)
        wb["Balance"]["C5"] = "Cuenta"
        wb.save(self.balance)
        r = self.correr(cifras_base())
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("Código cuenta contable", r.stderr)

    def test_la_salida_no_trae_raya_larga(self):
        r = self.correr(cifras_base())
        self.assertNotIn(RAYA, r.stdout)
        self.assertNotIn(RAYA, self.texto())


class TestCostosDeProduccion(Base):
    """La clase 7 (costos de producción u operación) es del estado de resultados: debe poder cubrirse y entrar al resultado."""

    def setUp(self):
        super().setUp()
        crear_balance(self.balance, filas=FILAS7)

    def test_una_cuenta_de_la_clase_7_con_su_nota_cuadra(self):
        r = self.correr(cifras7())
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertIn("RESULTADO: TODO CUADRA", r.stdout)

    def test_la_clase_7_sin_nota_queda_en_revisar(self):
        d = cifras7()
        d["partidas"] = [p for p in d["partidas"] if p["id"] != "7"]
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertIn("REVISAR · sin nota: 73050501", self.texto())

    def test_la_clase_7_entra_en_el_resultado_del_ejercicio_de_los_totales(self):
        d = cifras7()
        d["totales_estados"]["resultado"] = 1500000
        r = self.correr(d)
        self.assertEqual(r.returncode, 1)
        self.assertRegex(self.texto(), r"resultado +\| +balance +\| +1\.200\.000 +\| +1\.500\.000 +\| +300\.000 +\| +REVISAR")

    def test_la_naturaleza_por_defecto_de_la_clase_7_es_debito(self):
        d = cifras7()
        del d["partidas"][-1]["naturaleza"]
        r = self.correr(d)
        self.assertIn("AVISO · partida 7: sin «naturaleza» válida; se asume debito", self.texto())
        self.assertEqual(r.returncode, 0, r.stdout)


class TestResultadoEnJson(Base):
    """El índice del expediente lee el resultado por nota de salida_cuadre.json, junto al texto."""

    def test_cuando_todo_cuadra_el_json_lo_dice(self):
        self.correr(cifras_base())
        j = self.json_de()
        self.assertEqual((j["resultado"], j["revisar"], j["cobertura_ok"], j["totales_ok"]), ("TODO CUADRA", 0, True, True))
        self.assertEqual((j["empresa"], j["corte"], j["balance"], j["cifras"]), ("ALFA SINTETICA S.A.S.", "2026-12-31", "Balance.xlsx", "cifras_notas.json"))
        self.assertEqual({k: v["estado"] for k, v in j["notas"].items()}, {"1": "OK", "2": "OK", "3": "OK", "4": "OK", "5": "OK", "6": "OK"})
        self.assertEqual(j["notas"]["2"]["concepto"], "Deudores comerciales")
        self.assertEqual(j["notas"]["2"]["cuentas"], ["13"])

    def test_la_nota_que_no_cuadra_queda_en_revisar_y_las_demas_en_ok(self):
        d = cifras_base()
        d["partidas"][1]["total_nota"] = 4100000
        d["partidas"][1]["lineas"][0]["valor"] = 4100000
        self.correr(d)
        j = self.json_de()
        self.assertEqual({k: v["estado"] for k, v in j["notas"].items()}, {"1": "OK", "2": "REVISAR", "3": "OK", "4": "OK", "5": "OK", "6": "OK"})
        self.assertGreaterEqual(j["revisar"], 1)
        self.assertIn("REVISAR", j["resultado"])
        self.assertTrue(any(p["estado"] == "REVISAR" and p["control"] == "A" for p in j["notas"]["2"]["puntos"]))

    def test_un_comparativo_que_no_cuadra_marca_la_nota_en_revisar(self):
        d = cifras_base()
        d["partidas"][4]["total_2025"] = 1700000
        self.correr(d)
        j = self.json_de()
        self.assertEqual(j["notas"]["5"]["estado"], "REVISAR")
        self.assertTrue(any(p["control"] == "C" for p in j["notas"]["5"]["puntos"]))

    def test_la_cobertura_que_falla_lista_las_cuentas(self):
        d = cifras_base()
        d["partidas"] = [p for p in d["partidas"] if p["id"] != "5"]
        self.correr(d)
        j = self.json_de()
        self.assertIs(j["cobertura_ok"], False)
        self.assertEqual([c["cuenta"] for c in j["sin_nota"]], ["41350501"])
        self.assertEqual(j["dobles"], [])

    def test_las_cuentas_en_dos_notas_se_listan(self):
        d = cifras_base()
        d["partidas"].append(partida("5b", "Ingresos otra vez", "resultados", "credito", ["41"], 2000000))
        self.correr(d)
        j = self.json_de()
        self.assertIs(j["cobertura_ok"], False)
        self.assertEqual([(c["cuenta"], c["notas"]) for c in j["dobles"]], [("41350501", ["5", "5b"])])

    def test_sin_totales_de_estados_el_json_dice_que_no_se_verificaron(self):
        d = cifras_base()
        del d["totales_estados"]
        self.correr(d)
        self.assertIsNone(self.json_de()["totales_ok"])

    def test_totales_que_no_cuadran(self):
        d = cifras_base()
        d["totales_estados"]["activo"] = 9100000
        self.correr(d)
        self.assertIs(self.json_de()["totales_ok"], False)

    def test_las_notas_sin_cifras_y_los_avisos_quedan_en_el_json(self):
        d = cifras_base()
        d["sin_cifras"] = [{"nota": 7, "titulo": "Entidad que informa"}]
        del d["partidas"][2]["naturaleza"]
        self.correr(d)
        j = self.json_de()
        self.assertEqual(j["sin_cifras"], [{"nota": 7, "titulo": "Entidad que informa"}])
        self.assertTrue(any("naturaleza" in a for a in j["avisos"]))

    def test_una_partida_con_formato_invalido_deja_el_resultado_en_revisar(self):
        d = cifras_base()
        d["partidas"].append({"id": "9", "concepto": "Sin cuentas", "total_nota": 1})
        self.correr(d)
        j = self.json_de()
        self.assertIn("REVISAR", j["resultado"])
        self.assertGreaterEqual(j["revisar"], 1)
        self.assertTrue(any("la partida 9" in a for a in j["avisos"]))

    def test_el_json_queda_junto_al_texto_aunque_se_use_otro_nombre(self):
        self.correr(cifras_base(), salida="otra/cosa.txt")
        self.assertTrue((self.tmp / "otra" / "cosa.json").is_file())

    def test_sin_salida_el_json_queda_junto_al_json_de_cifras(self):
        self.correr(cifras_base(), salida=None)
        self.assertTrue((self.tmp / "salida_cuadre.json").is_file())

    def test_el_json_no_trae_raya_larga(self):
        self.correr(cifras_base())
        self.assertNotIn(RAYA, (self.tmp / "salida.json").read_text(encoding="utf-8"))

    def test_si_falla_la_lectura_no_queda_un_json_viejo_enganoso(self):
        self.correr(cifras_base())
        self.assertTrue((self.tmp / "salida.json").is_file())
        r = self.correr("{no es json")
        self.assertNotEqual(r.returncode, 0)
        self.assertFalse((self.tmp / "salida.json").exists())
        self.assertFalse((self.tmp / "salida.txt").exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
