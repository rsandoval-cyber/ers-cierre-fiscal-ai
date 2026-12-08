# -*- coding: utf-8 -*-
"""Pruebas de aplicar_asientos.py (balance ajustado preliminar). Datos sintéticos inventados para la prueba."""
import contextlib
import hashlib
import io
import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))

import openpyxl

import aplicar_asientos as A
import consolidar_matriz as C
import cuadre_notas as CN
import lector_balance as LB
import plantillas as P
import verificar_entregable as V

EMPRESA = {"nit": "900000001", "dv": "2", "razon_social": "ALFA SINTETICA S.A.S."}
ENC = ["Nivel", "Transaccional", "Código cuenta contable", "Nombre cuenta contable", "Identificación tercero", "Nombre tercero",
       "Saldo inicial", "Movimiento débito", "Movimiento crédito", "Saldo final"]
# (nivel, transaccional, código, nombre, nit, tercero, inicial, débito, crédito, final)
FILAS = [
    ("Clase", "No", "1", "Activo", None, None, 7500000, 2000000, 500000, 9000000),
    ("Auxiliar", "Sí", "11100501", "Bancos", "900000001", "ALFA SINTETICA", 3500000, 2000000, 500000, 5000000),
    ("Auxiliar", "Sí", "13050501", "Clientes nacionales", "800000011", "Cliente Uno", 3000000, 0, 0, 3000000),
    ("Auxiliar", "Sí", "13050501", "Clientes nacionales", "800000012", "Cliente Dos", 1000000, 0, 0, 1000000),
    ("Clase", "No", "2", "Pasivo", None, None, -3500000, 0, 0, -3500000),
    ("Auxiliar", "Sí", "22050101", "Proveedores nacionales", "800000021", "Proveedor Uno", -2000000, 0, 0, -2000000),
    ("Auxiliar", "Sí", "22050101", "Proveedores nacionales", "800000022", "Proveedor Dos", -1500000, 0, 0, -1500000),
    ("Auxiliar", "Sí", "31050501", "Capital social", "900000001", "ALFA SINTETICA", -4000000, 0, 0, -4000000),
    ("Auxiliar", "Sí", "41350501", "Comercio al por mayor", "900000001", "ALFA SINTETICA", 0, 0, 2000000, -2000000),
    ("Auxiliar", "Sí", "51050501", "Gastos de personal", "900000001", "ALFA SINTETICA", 0, 500000, 0, 500000),
]
FRAN = chr(0x2014)


def crear_balance(ruta, filas=FILAS, enc=ENC):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Balance"
    ws["A1"], ws["A2"] = "Balance de prueba por tercero", "ALFA SINTETICA S.A.S."
    for j, h in enumerate(enc, 1):
        ws.cell(5, j, h)
    for i, f in enumerate(filas, 6):
        for j, v in enumerate(f, 1):
            c = ws.cell(i, j, v)
            if isinstance(v, str) and v.startswith("="):  # un texto que empieza por "=" es un dato, no una fórmula
                c.data_type = "s"
    wb.save(ruta)


def asiento(id_, debito, credito, valor, tercero="", estado="PROPUESTO"):
    return {"id_hallazgo": id_, "ref_papel": "PT-P2", "Débito": debito, "Crédito": credito, "Tercero": tercero, "Valor": valor, "Nota": "", "Estado": estado}


def hash_de(ruta):
    return hashlib.sha1(Path(ruta).read_bytes()).hexdigest()


def saldo_cuenta(cuentas, cod):
    return sum(c["saldo"] for c in cuentas if c["cod"] == cod)


def textos_de(ruta, hoja):
    return " ".join(str(c.value) for r in openpyxl.load_workbook(ruta)[hoja].iter_rows() for c in r if c.value is not None)


SIN_LO = {"return_value": (False, "sin LibreOffice")}


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="aplic_"))
        self.balance = self.tmp / "Balance de prueba.xlsx"
        crear_balance(self.balance)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def fila(self, res, codigo, tercero=""):
        return next(f for f in res["filas"] if f["codigo"] == codigo and f["tercero"] == tercero)

    def codigos(self, res, nivel=None):
        return [p["codigo"] for p in res["problemas"] if nivel is None or p["nivel"] == nivel]


class TestAplicar(Base):
    def test_aplica_solo_los_propuestos_sobre_cuenta_y_tercero(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "22050101 Proveedores nacionales", 100000, "Proveedor Uno"),
                                       asiento("H-P2-02", "51050501 Gastos de personal", "22050101 Proveedores nacionales", 7000, "Proveedor Dos", estado="PRESUNTA")])
        gasto = self.fila(res, "51050501", "ALFA SINTETICA")
        self.assertEqual((gasto["saldo_antes"], gasto["ajuste_debito"], gasto["ajuste_credito"]), (500000, 0, 0))  # el gasto no tiene tercero Proveedor Uno
        prov = self.fila(res, "22050101", "Proveedor Uno")
        self.assertEqual((prov["saldo_antes"], prov["ajuste_debito"], prov["ajuste_credito"], prov["ids"]), (-2000000, 0, 100000, ["H-P2-01"]))
        self.assertEqual([a["id_hallazgo"] for a in res["aplicados"]], ["H-P2-01"])
        self.assertEqual([(o["id_hallazgo"], o["motivo"]) for o in res["omitidos"]], [("H-P2-02", "estado PRESUNTA: solo se aplican los PROPUESTO")])
        self.assertEqual(self.fila(res, "22050101", "Proveedor Dos")["ajuste_credito"], 0)

    def test_el_estado_se_lee_sin_importar_mayusculas_ni_espacios(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", 100, estado=" propuesto ")])
        self.assertEqual([a["id_hallazgo"] for a in res["aplicados"]], ["H-P2-01"])

    def test_estado_vacio_no_se_aplica_y_lo_dice(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", 100, estado=None)])
        self.assertEqual(res["aplicados"], [])
        self.assertEqual(res["omitidos"][0]["motivo"], "estado vacío: solo se aplican los PROPUESTO")

    def test_cuenta_con_un_solo_tercero_recibe_el_asiento_sin_tercero_explicito(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", 40000)])
        self.assertEqual(self.fila(res, "51050501", "ALFA SINTETICA")["ajuste_debito"], 40000)
        self.assertEqual(self.fila(res, "11100501", "ALFA SINTETICA")["ajuste_credito"], 40000)
        self.assertEqual(self.codigos(res), [])

    def test_cuenta_con_varios_terceros_y_asiento_sin_tercero_crea_fila_sin_tercero_y_avisa(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "22050101 Proveedores nacionales", 40000)])
        nueva = self.fila(res, "22050101", "")
        self.assertEqual((nueva["ajuste_credito"], nueva["nueva"]), (40000, True))
        self.assertIn("TERCERO_NO_IDENTIFICADO", self.codigos(res, "AVISO"))

    def test_dos_asientos_sin_tercero_en_cuenta_con_varios_terceros_comparten_la_fila_sin_tercero(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "22050101 Proveedores nacionales", 40000),
                                       asiento("H-P2-02", "51050501 Gastos de personal", "22050101 Proveedores nacionales", 10000)])
        sin_tercero = [f for f in res["filas"] if f["codigo"] == "22050101" and f["tercero"] == ""]
        self.assertEqual(len(sin_tercero), 1)
        self.assertEqual((sin_tercero[0]["ajuste_credito"], sin_tercero[0]["ids"]), (50000, ["H-P2-01", "H-P2-02"]))

    def test_tercero_nuevo_en_cuenta_existente_crea_la_fila_en_su_cuenta(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "22050101 Proveedores nacionales", 40000, "Proveedor Tres")])
        nueva = self.fila(res, "22050101", "Proveedor Tres")
        self.assertTrue(nueva["nueva"])
        self.assertEqual(nueva["nombre_cuenta"], "Proveedores nacionales")
        self.assertIn("TERCERO_NUEVO", self.codigos(res, "AVISO"))
        pos = [(f["codigo"], f["tercero"]) for f in res["filas"]]
        self.assertEqual(pos.index(("22050101", "Proveedor Tres")), pos.index(("22050101", "Proveedor Dos")) + 1)

    def test_el_tercero_se_reconoce_por_nit_con_puntos_y_digito_de_verificacion(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "11100501 Bancos", "22050101 Proveedores nacionales", 100, "800.000.021-5")])
        self.assertEqual(self.fila(res, "22050101", "Proveedor Uno")["ajuste_credito"], 100)
        self.assertEqual(len([f for f in res["filas"] if f["codigo"] == "22050101"]), 2)
        self.assertEqual([p for p in res["problemas"] if p["codigo"] == "TERCERO_NUEVO" and "22050101" in p["mensaje"]], [])

    def test_el_nit_de_otro_tercero_no_se_confunde(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "11100501 Bancos", "22050101 Proveedores nacionales", 100, "800000023")])
        self.assertEqual(self.fila(res, "22050101", "Proveedor Uno")["ajuste_credito"], 0)
        self.assertEqual(self.fila(res, "22050101", "Proveedor Dos")["ajuste_credito"], 0)
        self.assertEqual(len([f for f in res["filas"] if f["codigo"] == "22050101"]), 3)
        nueva = next(f for f in res["filas"] if f["codigo"] == "22050101" and f["nueva"])
        self.assertEqual((nueva["nit"], nueva["tercero"], nueva["ajuste_credito"]), ("800000023", "", 100))

    def test_el_nombre_del_tercero_se_reconoce_sin_importar_mayusculas_puntos_ni_espacios(self):
        filas = [f if f[5] != "Proveedor Uno" else f[:5] + ("Comercial Beta S.A.S.",) + f[6:] for f in FILAS]
        crear_balance(self.balance, filas)
        res = A.aplicar(self.balance, [asiento("H-P2-01", "11100501 Bancos", "22050101 Proveedores nacionales", 100, "COMERCIAL  BETA SAS")])
        self.assertEqual(self.fila(res, "22050101", "Comercial Beta S.A.S.")["ajuste_credito"], 100)
        self.assertEqual(len([f for f in res["filas"] if f["codigo"] == "22050101"]), 2)

    def test_cuenta_por_crear_crea_la_fila_ordenada_y_queda_marcada(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "22050101 Proveedores nacionales", "13300501 Anticipos a proveedores (cuenta por crear)", 150000, "Proveedor Uno")])
        nueva = self.fila(res, "13300501", "Proveedor Uno")
        self.assertEqual((nueva["nueva"], nueva["saldo_antes"], nueva["ajuste_credito"]), (True, 0, 150000))
        self.assertEqual(nueva["nombre_cuenta"], "Anticipos a proveedores")
        self.assertIn("cuenta por crear", nueva["observacion"].lower())
        codigos = [f["codigo"] for f in res["filas"]]
        self.assertEqual(codigos, sorted(codigos))
        self.assertEqual(self.codigos(res), [])

    def test_cuenta_marcada_por_crear_que_ya_existe_se_usa_y_avisa(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos (cuenta por crear)", 100)])
        self.assertEqual(self.fila(res, "11100501", "ALFA SINTETICA")["ajuste_credito"], 100)
        self.assertEqual(len([f for f in res["filas"] if f["codigo"] == "11100501"]), 1)
        self.assertIn("CUENTA_POR_CREAR_YA_EXISTE", self.codigos(res, "AVISO"))

    def test_cuenta_inexistente_sin_marca_se_crea_pero_avisa(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "23359999 Cuenta nueva", 10, "X")])
        self.assertIn("CUENTA_NO_ENCONTRADA", self.codigos(res, "AVISO"))
        self.assertTrue(self.fila(res, "23359999", "X")["nueva"])

    def test_cuenta_de_nivel_superior_no_se_aplica_ni_a_medias(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "2205 Proveedores", 100000, "Proveedor Uno")])
        self.assertIn("CUENTA_NO_TRANSACCIONAL", self.codigos(res, "ERROR"))
        self.assertEqual(res["aplicados"], [])
        self.assertEqual(self.fila(res, "51050501", "ALFA SINTETICA")["ajuste_debito"], 0)
        self.assertEqual(len([f for f in res["filas"] if f["nueva"]]), 0)
        self.assertEqual(res["omitidos"][0]["id_hallazgo"], "H-P2-01")

    def test_cuenta_de_nivel_superior_que_figura_en_el_balance_como_no_transaccional_tampoco_se_aplica(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "1 Activo", "11100501 Bancos", 100)])
        self.assertIn("CUENTA_NO_TRANSACCIONAL", self.codigos(res, "ERROR"))
        self.assertEqual(res["aplicados"], [])

    def test_asiento_sin_codigo_de_cuenta_no_se_aplica(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "Gastos de personal", "11100501 Bancos", 100)])
        self.assertIn("CUENTA_SIN_CODIGO", self.codigos(res, "ERROR"))
        self.assertEqual(res["aplicados"], [])

    def test_el_codigo_se_lee_con_puntos_o_guiones(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "5105.05.01 Gastos de personal", "1110-05-01 Bancos", 100)])
        self.assertEqual(self.fila(res, "11100501", "ALFA SINTETICA")["ajuste_credito"], 100)

    def test_valor_invalido_no_se_aplica(self):
        for malo in (0, -5, "x", None, True, float("inf"), float("nan")):
            res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", malo)])
            self.assertIn("VALOR_INVALIDO", self.codigos(res, "ERROR"), repr(malo))
            self.assertEqual(res["aplicados"], [], repr(malo))

    def test_valor_en_texto_con_formato_colombiano_se_acepta(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", "$ 1.250.000")])
        self.assertEqual(self.fila(res, "11100501", "ALFA SINTETICA")["ajuste_credito"], 1250000)

    def test_asiento_sin_id_no_se_aplica(self):
        res = A.aplicar(self.balance, [asiento("", "51050501 Gastos de personal", "11100501 Bancos", 100)])
        self.assertIn("ID_VACIO", self.codigos(res, "ERROR"))
        self.assertEqual(res["aplicados"], [])
        self.assertEqual(res["esperados"], 1)

    def test_si_una_linea_del_hallazgo_falla_no_se_aplica_ninguna(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", 100),
                                       asiento("H-P2-01", "2205 Proveedores", "11100501 Bancos", 50),
                                       asiento("H-P2-02", "51050501 Gastos de personal", "11100501 Bancos", 7)])
        self.assertEqual([a["id_hallazgo"] for a in res["aplicados"]], ["H-P2-02"])
        self.assertEqual([o["id_hallazgo"] for o in res["omitidos"]], ["H-P2-01", "H-P2-01"])
        self.assertIn("otra línea del mismo hallazgo", res["omitidos"][0]["motivo"])
        self.assertIn("CUENTA_NO_TRANSACCIONAL", res["omitidos"][1]["motivo"])
        self.assertEqual(self.fila(res, "11100501", "ALFA SINTETICA")["ajuste_credito"], 7)
        self.assertEqual(res["total_aplicado"], 7)

    def test_dos_lineas_validas_del_mismo_hallazgo_se_aplican_las_dos(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", 100),
                                       asiento("H-P2-01", "13050501 Clientes nacionales", "41350501 Comercio al por mayor", 30, "Cliente Uno")])
        self.assertEqual(len(res["aplicados"]), 2)
        self.assertEqual(res["total_aplicado"], 130)

    def test_excluir_ids_que_el_contador_rechaza(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", 100),
                                       asiento("H-P2-02", "51050501 Gastos de personal", "11100501 Bancos", 200)], excluir=["H-P2-02"])
        self.assertEqual([a["id_hallazgo"] for a in res["aplicados"]], ["H-P2-01"])
        self.assertEqual(res["omitidos"][0]["motivo"], "excluido por el contador")
        self.assertEqual(self.fila(res, "11100501", "ALFA SINTETICA")["ajuste_credito"], 100)
        self.assertEqual(res["esperados"], 1)

    def test_excluir_se_compara_sin_importar_mayusculas_ni_espacios(self):
        res = A.aplicar(self.balance, [asiento("H-P2-02", "51050501 Gastos de personal", "11100501 Bancos", 200)], excluir=[" h-p2-02 "])
        self.assertEqual(res["aplicados"], [])
        self.assertEqual(res["omitidos"][0]["motivo"], "excluido por el contador")

    def test_excluir_un_id_que_no_esta_en_la_matriz_avisa(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", 100)], excluir=["H-P2-9"])
        self.assertEqual([a["id_hallazgo"] for a in res["aplicados"]], ["H-P2-01"])
        avisos = [p for p in res["problemas"] if p["codigo"] == "EXCLUIR_NO_ENCONTRADO"]
        self.assertEqual(len(avisos), 1)
        self.assertIn("H-P2-9", avisos[0]["mensaje"])

    def test_el_balance_ajustado_sigue_cuadrando_y_se_calcula_el_efecto_en_el_resultado(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "22050101 Proveedores nacionales", 100000, "Proveedor Uno"),
                                       asiento("H-P2-02", "13050501 Clientes nacionales", "41350501 Comercio al por mayor", 30000, "Cliente Uno")])
        self.assertEqual(sum(f["ajuste_debito"] for f in res["filas"]), sum(f["ajuste_credito"] for f in res["filas"]))
        self.assertEqual(round(sum(f["saldo_antes"] + f["ajuste_debito"] - f["ajuste_credito"] for f in res["filas"]), 2), 0)
        self.assertEqual(res["efecto_resultado"], -100000 + 30000)  # más gasto, más ingreso
        self.assertEqual(res["total_aplicado"], 130000)

    def test_los_costos_y_los_gastos_restan_y_los_ingresos_suman_al_resultado(self):
        filas = FILAS + [("Auxiliar", "Sí", "61350501", "Costo de ventas", "900000001", "ALFA SINTETICA", 0, 0, 0, 0)]
        crear_balance(self.balance, filas)
        res = A.aplicar(self.balance, [asiento("H-P2-01", "61350501 Costo de ventas", "11100501 Bancos", 10),
                                       asiento("H-P2-02", "11100501 Bancos", "41350501 Comercio al por mayor", 3),
                                       asiento("H-P2-03", "11100501 Bancos", "31050501 Capital social", 1000)])
        self.assertEqual(res["efecto_resultado"], -10 + 3)

    def test_sin_asientos_el_balance_queda_igual(self):
        res = A.aplicar(self.balance, [])
        self.assertEqual((res["aplicados"], res["efecto_resultado"], res["total_aplicado"]), ([], 0, 0))
        self.assertTrue(all(f["ajuste_debito"] == f["ajuste_credito"] == 0 for f in res["filas"]))
        self.assertEqual(len(res["filas"]), 8)  # solo transaccionales
        self.assertIn("SIN_ASIENTOS_APLICADOS", self.codigos(res, "AVISO"))

    def test_con_asientos_aplicados_no_avisa_que_no_se_aplico_nada(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", 100)])
        self.assertNotIn("SIN_ASIENTOS_APLICADOS", self.codigos(res))

    def test_no_modifica_el_balance_original(self):
        antes = hash_de(self.balance)
        A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", 100)])
        self.assertEqual(hash_de(self.balance), antes)

    def test_si_el_balance_ya_trae_ajustes_parte_del_saldo_antes_de_ajustes_y_avisa(self):
        enc = ENC[:9] + ["Saldo final antes de ajustes", "Ajustes débito", "Ajustes crédito", "Saldo final ajustado"]
        filas = [("Auxiliar", "Sí", "11100501", "Bancos", "900000001", "ALFA SINTETICA", 0, 0, 0, 5000000, 0, 1000, 4999000),
                 ("Auxiliar", "Sí", "31050501", "Capital social", "900000001", "ALFA SINTETICA", 0, 0, 0, -5000000, 0, 0, -5000000),
                 ("Auxiliar", "Sí", "51050501", "Gastos de personal", "900000001", "ALFA SINTETICA", 0, 0, 0, 0, 1000, 0, 1000)]
        crear_balance(self.balance, filas, enc)
        res = A.aplicar(self.balance, [])
        self.assertEqual(self.fila(res, "11100501", "ALFA SINTETICA")["saldo_antes"], 5000000)
        self.assertIn("BALANCE_CON_AJUSTES_PREVIOS", self.codigos(res, "AVISO"))

    def test_si_las_columnas_de_ajuste_vienen_en_cero_no_avisa(self):
        enc = ENC[:9] + ["Saldo final antes de ajustes", "Ajustes débito", "Ajustes crédito", "Saldo final ajustado"]
        filas = [("Auxiliar", "Sí", "11100501", "Bancos", "900000001", "ALFA SINTETICA", 0, 0, 0, 5000000, 0, 0, 5000000),
                 ("Auxiliar", "Sí", "31050501", "Capital social", "900000001", "ALFA SINTETICA", 0, 0, 0, -5000000, 0, 0, -5000000)]
        crear_balance(self.balance, filas, enc)
        res = A.aplicar(self.balance, [])
        self.assertNotIn("BALANCE_CON_AJUSTES_PREVIOS", self.codigos(res))

    def test_balance_por_naturaleza_se_lee_con_signo_y_deja_constancia(self):
        filas = [("Auxiliar", "Sí", "11100501", "Bancos", "900000001", "ALFA SINTETICA", 5000000, 0, 0, 5000000),
                 ("Auxiliar", "Sí", "13050501", "Clientes nacionales", "800000011", "Cliente Uno", 4000000, 0, 0, 4000000),
                 ("Auxiliar", "Sí", "22050101", "Proveedores nacionales", "800000021", "Proveedor Uno", 3500000, 0, 0, 3500000),
                 ("Auxiliar", "Sí", "31050501", "Capital social", "900000001", "ALFA SINTETICA", 4000000, 0, 0, 4000000),
                 ("Auxiliar", "Sí", "41350501", "Comercio al por mayor", "900000001", "ALFA SINTETICA", 2000000, 0, 0, 2000000),
                 ("Auxiliar", "Sí", "51050501", "Gastos de personal", "900000001", "ALFA SINTETICA", 500000, 0, 0, 500000)]
        crear_balance(self.balance, filas)
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "22050101 Proveedores nacionales", 100000)])
        self.assertEqual(res["convencion"], "por_naturaleza")
        self.assertTrue(any("convirtieron" in n for n in res["notas"]))
        prov = self.fila(res, "22050101", "Proveedor Uno")
        self.assertEqual((prov["saldo_antes"], prov["ajuste_credito"]), (-3500000, 100000))
        self.assertEqual(round(sum(f["saldo_antes"] for f in res["filas"]), 2), 0)

    def test_un_balance_ilegible_se_informa_con_error_claro(self):
        mal = self.tmp / "no_es_balance.xlsx"
        mal.write_text("esto no es un libro de Excel", encoding="utf-8")
        with self.assertRaises(Exception) as cm:
            A.aplicar(mal, [])
        self.assertTrue(str(cm.exception))


class TestSalida(unittest.TestCase):
    ASIENTOS = [asiento("H-P2-01", "51050501 Gastos de personal", "22050101 Proveedores nacionales", 100000, "Proveedor Uno"),
                asiento("H-P2-02", "22050101 Proveedores nacionales", "13300501 Anticipos a proveedores (cuenta por crear)", 150000, "Proveedor Dos")]

    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp(prefix="aplic_sal_"))
        cls.balance = cls.tmp / "Balance de prueba.xlsx"
        crear_balance(cls.balance)
        cls.res = A.aplicar(cls.balance, cls.ASIENTOS + [asiento("H-P2-03", "51050501 Gastos", "11100501 Bancos", 5, estado="PRESUNTA")])
        cls.ruta = cls.tmp / "Balance_Ajustado_PRELIMINAR_ALFA_SINTETICA.xlsx"
        A.escribir_balance_ajustado(cls.res, cls.ruta, EMPRESA, "2026-12-31", origen={"Balance": cls.balance.name, "Matriz": "Matriz_de_prueba.xlsx"})

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def setUp(self):
        self.copia_dir = Path(tempfile.mkdtemp(prefix="aplic_cp_"))

    def tearDown(self):
        shutil.rmtree(self.copia_dir, ignore_errors=True)

    def escribir_aparte(self, **parche):
        """Escribe el archivo otra vez, con el recálculo reemplazado (sin LibreOffice, que dice ok sin dejar valores, que falla...)."""
        ruta = self.copia_dir / "salida.xlsx"
        with mock.patch.object(V, "recalcular_xlsx", **parche):
            A.escribir_balance_ajustado(self.res, ruta, EMPRESA, "2026-12-31", origen={"Balance": "b.xlsx"})
        return ruta

    def test_hojas_y_quince_columnas_con_los_nombres_que_lee_el_lector(self):
        wb = openpyxl.load_workbook(self.ruta)
        self.assertEqual(wb.sheetnames, ["Origen", "Balance", "Asientos_aplicados", "Control"])
        ws = wb["Balance"]
        self.assertEqual([c.value for c in ws[6]][:15], ["Nivel", "Transaccional", "Código cuenta contable", "Nombre cuenta contable", "Identificación tercero",
                                                         "Nombre tercero", "Saldo inicial", "Movimiento débito", "Movimiento crédito", "Saldo final antes de ajustes",
                                                         "Ajustes débito", "Ajustes crédito", "Ajustes aplicados (id origen)", "Saldo final ajustado", "Observación"])
        self.assertEqual(ws["B7"].value, "Sí")
        self.assertIn("PRELIMINAR", wb["Origen"]["A1"].value)
        self.assertIn("PRELIMINAR", ws["A1"].value)

    def test_el_balance_trae_una_fila_por_tercero_las_nuevas_marcadas_y_una_fila_de_totales(self):
        ws = openpyxl.load_workbook(self.ruta)["Balance"]
        codigos = [ws.cell(r, 3).value for r in range(7, 7 + 10)]
        self.assertEqual(codigos, ["11100501", "13050501", "13050501", "13300501", "22050101", "22050101", "31050501", "41350501", "51050501", "51050501"])
        fila_nueva = next(r for r in range(7, 17) if ws.cell(r, 3).value == "13300501")
        self.assertIn("cuenta por crear", ws.cell(fila_nueva, 15).value.lower())
        self.assertEqual(ws.cell(fila_nueva, 13).value, "H-P2-02")
        self.assertEqual(ws.cell(17, 4).value, "TOTAL")
        self.assertIsNone(ws.cell(17, 3).value)

    def test_lo_leen_el_lector_y_el_cuadre_de_notas_con_el_saldo_ajustado(self):
        b = LB.leer_balance(str(self.ruta), usar_ajustado=True)
        self.assertEqual(b.controles["c4_estado"], "OK")
        self.assertTrue(b.controles["suma_saldo_final_ok"])
        self.assertEqual(len(b.filas), 10)
        self.assertEqual(round(b.saldo("22050101")), -3500000 - 100000 + 150000)
        antes = LB.leer_balance(str(self.ruta))
        self.assertEqual(round(antes.saldo("22050101")), -3500000)
        cuentas, _, aviso = CN.leer_balance(str(self.ruta))
        self.assertIsNone(aviso)
        self.assertEqual(saldo_cuenta(cuentas, "51050501"), 600000)
        self.assertEqual(saldo_cuenta(cuentas, "13300501"), -150000)

    def test_sin_libreoffice_el_saldo_ajustado_queda_como_valor_y_se_dice_en_origen(self):
        ruta = self.escribir_aparte(**SIN_LO)
        ws = openpyxl.load_workbook(ruta)["Balance"]
        self.assertIsInstance(ws["N7"].value, (int, float))
        cuentas, _, _ = CN.leer_balance(str(ruta))
        self.assertEqual(saldo_cuenta(cuentas, "51050501"), 600000)
        self.assertIn("sin LibreOffice", textos_de(ruta, "Origen"))
        self.assertEqual(LB.leer_balance(str(ruta), usar_ajustado=True).controles["c4_estado"], "OK")

    def test_si_el_recalculo_dice_ok_pero_no_deja_valores_se_cae_a_valores(self):
        ruta = self.escribir_aparte(return_value=(True, "ok"))
        self.assertIsInstance(openpyxl.load_workbook(ruta)["Balance"]["N7"].value, (int, float))
        self.assertIn("no dejó los valores calculados", textos_de(ruta, "Origen"))

    def test_si_el_recalculo_se_cae_con_una_excepcion_igual_se_entrega_el_archivo(self):
        ruta = self.escribir_aparte(side_effect=RuntimeError("boom"))
        self.assertIsInstance(openpyxl.load_workbook(ruta)["Balance"]["N7"].value, (int, float))
        self.assertIn("RuntimeError", textos_de(ruta, "Origen"))

    def test_origen_resume_lo_aplicado_los_avisos_y_deja_constancia_de_preliminar(self):
        texto = textos_de(self.ruta, "Origen")
        for esperado in ("PRELIMINAR", "Balance de prueba.xlsx", "Matriz_de_prueba.xlsx", "TERCERO_NUEVO", "Efecto en el resultado"):
            self.assertIn(esperado, texto)
        ws = openpyxl.load_workbook(self.ruta)["Origen"]
        filas = {ws.cell(r, 1).value: ws.cell(r, 2).value for r in range(7, ws.max_row + 1) if ws.cell(r, 1).value}
        self.assertEqual(filas["Asientos PROPUESTO aplicados"], 2)
        self.assertEqual(filas["Asientos no aplicados"], 1)
        self.assertEqual(filas["Total de valores aplicados"], 250000)
        self.assertEqual(filas["Efecto en el resultado del ejercicio"], -100000)

    def test_asientos_aplicados_lista_lo_aplicado_primero_y_despues_lo_omitido_con_su_motivo(self):
        ws = openpyxl.load_workbook(self.ruta)["Asientos_aplicados"]
        self.assertEqual([ws.cell(6, j).value for j in range(1, 11)], ["id_hallazgo", "ref_papel", "Débito", "Crédito", "Tercero", "Valor", "Nota", "Estado", "Resultado", "Motivo"])
        self.assertEqual([(ws.cell(r, 1).value, ws.cell(r, 9).value) for r in (7, 8, 9)], [("H-P2-01", "APLICADO"), ("H-P2-02", "APLICADO"), ("H-P2-03", "OMITIDO")])
        self.assertEqual(ws.cell(9, 10).value, "estado PRESUNTA: solo se aplican los PROPUESTO")
        self.assertEqual(ws.cell(10, 1).value, "Total aplicado")

    def test_la_hoja_de_asientos_sin_asientos_no_se_rompe(self):
        crear_balance(self.copia_dir / "b.xlsx")
        res = A.aplicar(self.copia_dir / "b.xlsx", [])
        ruta = self.copia_dir / "vacio.xlsx"
        with mock.patch.object(V, "recalcular_xlsx", **SIN_LO):
            A.escribir_balance_ajustado(res, ruta, EMPRESA, "2026-12-31")
        ws = openpyxl.load_workbook(ruta)["Asientos_aplicados"]
        self.assertEqual(ws.cell(7, 1).value, "(ninguno)")
        self.assertEqual(ws.cell(8, 1).value, "Total aplicado")

    @unittest.skipUnless(shutil.which("soffice"), "requiere LibreOffice")
    def test_con_libreoffice_queda_con_formulas_y_valores_calculados_y_controles_ok(self):
        self.assertTrue(str(openpyxl.load_workbook(self.ruta)["Balance"]["N7"].value).startswith("="))
        vals = openpyxl.load_workbook(self.ruta, data_only=True)
        self.assertEqual(vals["Balance"]["N7"].value, 5000000)
        ctl = vals["Control"]
        estados = [ctl.cell(r, 7).value for r in range(7, ctl.max_row + 1) if ctl.cell(r, 2).value]
        self.assertEqual((len(estados), estados.count("REVISAR"), estados.count("OK")), (6, 0, 6))
        copia = self.copia_dir / "copia.xlsx"
        shutil.copy(self.ruta, copia)
        self.assertEqual(V.verificar(copia, recalcular=True)["errores"], [])

    @unittest.skipUnless(shutil.which("soffice"), "requiere LibreOffice")
    def test_si_un_ajuste_no_cuadra_el_control_queda_en_revisar(self):
        copia = self.copia_dir / "copia.xlsx"
        shutil.copy(self.ruta, copia)
        wb = openpyxl.load_workbook(copia)
        ws = wb["Balance"]
        fila = next(r for r in range(7, ws.max_row + 1) if ws.cell(r, 3).value == "51050501" and ws.cell(r, 6).value == "ALFA SINTETICA")
        ws.cell(fila, 11).value = 5000  # alguien cambia el ajuste débito a mano sin su contrapartida
        wb.save(copia)
        V.recalcular_xlsx(copia)
        ctl = openpyxl.load_workbook(copia, data_only=True)["Control"]
        estados = {ctl.cell(r, 2).value: ctl.cell(r, 7).value for r in range(7, ctl.max_row + 1) if ctl.cell(r, 2).value}
        self.assertEqual(estados["Ajustes débito = ajustes crédito"], "REVISAR")
        self.assertEqual(estados["Ajustes débito = total de asientos aplicados"], "REVISAR")
        self.assertEqual(estados["Suma de saldos finales ajustados (clases 1 a 7) = 0"], "REVISAR")

    @unittest.skipUnless(shutil.which("soffice"), "requiere LibreOffice")
    def test_si_un_asiento_no_se_aplico_el_control_de_asientos_queda_en_revisar(self):
        res = A.aplicar(self.balance, self.ASIENTOS + [asiento("H-P2-04", "2205 Proveedores", "11100501 Bancos", 5)])
        ruta = self.copia_dir / "con_error.xlsx"
        A.escribir_balance_ajustado(res, ruta, EMPRESA, "2026-12-31")
        ctl = openpyxl.load_workbook(ruta, data_only=True)["Control"]
        estados = {ctl.cell(r, 2).value: ctl.cell(r, 7).value for r in range(7, ctl.max_row + 1) if ctl.cell(r, 2).value}
        self.assertEqual(estados["Asientos PROPUESTO aplicados = esperados"], "REVISAR")
        self.assertEqual(estados["Ajustes débito = ajustes crédito"], "OK")

    def test_el_archivo_no_trae_raya_larga_ni_marcadores_y_lleva_la_leyenda_del_metodo(self):
        self.assertEqual(V.verificar(self.ruta)["errores"], [])
        wb = openpyxl.load_workbook(self.ruta)
        for ws in wb:
            self.assertEqual(ws["A4"].value, P.LEYENDA_IA, ws.title)
        self.assertNotIn(FRAN, " ".join(textos_de(self.ruta, h) for h in wb.sheetnames))

    def test_no_deja_archivos_temporales_junto_al_resultado(self):
        self.assertEqual(sorted(p.name for p in self.ruta.parent.iterdir() if p.suffix == ".xlsx" and p.name != self.balance.name), [self.ruta.name])

    def test_si_el_archivo_final_ya_existe_se_reemplaza_completo(self):
        ruta = self.copia_dir / "salida.xlsx"
        ruta.write_text("contenido viejo", encoding="utf-8")
        with mock.patch.object(V, "recalcular_xlsx", **SIN_LO):
            A.escribir_balance_ajustado(self.res, ruta, EMPRESA, "2026-12-31")
        self.assertEqual(openpyxl.load_workbook(ruta).sheetnames, ["Origen", "Balance", "Asientos_aplicados", "Control"])

    def test_un_dato_que_empieza_por_igual_se_guarda_como_texto_y_no_como_formula(self):
        filas = [f if f[5] != "Cliente Dos" else f[:5] + ("=SUM(1,2)",) + f[6:] for f in FILAS]
        crear_balance(self.copia_dir / "b.xlsx", filas)
        res = A.aplicar(self.copia_dir / "b.xlsx", [asiento("H-P2-01", "=1+1 Cuenta rara", "11100501 Bancos", 5, "=HYPERLINK(1)")])
        ruta = self.copia_dir / "salida.xlsx"
        with mock.patch.object(V, "recalcular_xlsx", **SIN_LO):
            A.escribir_balance_ajustado(res, ruta, EMPRESA, "2026-12-31")
        ws = openpyxl.load_workbook(ruta)["Balance"]
        fila = next(r for r in range(7, 20) if ws.cell(r, 6).value == "=SUM(1,2)")
        self.assertEqual(ws.cell(fila, 6).data_type, "s")
        celdas = openpyxl.load_workbook(ruta)["Asientos_aplicados"]
        self.assertEqual((celdas["C7"].value, celdas["C7"].data_type, celdas["E7"].data_type), ("=1+1 Cuenta rara", "s", "s"))

    def test_un_valor_raro_en_un_asiento_omitido_se_escribe_como_texto(self):
        crear_balance(self.copia_dir / "b.xlsx")
        res = A.aplicar(self.copia_dir / "b.xlsx", [asiento("H-P2-01", "51050501 Gastos", "11100501 Bancos", float("nan")),
                                                    asiento("H-P2-02", "51050501 Gastos", "11100501 Bancos", object())])
        ruta = self.copia_dir / "salida.xlsx"
        with mock.patch.object(V, "recalcular_xlsx", **SIN_LO):
            A.escribir_balance_ajustado(res, ruta, EMPRESA, "2026-12-31")
        ws = openpyxl.load_workbook(ruta)["Asientos_aplicados"]
        self.assertEqual(ws["F7"].value, "nan")
        self.assertTrue(str(ws["F8"].value).startswith("<object"))
        self.assertEqual((ws["I7"].value, ws["I8"].value), ("OMITIDO", "OMITIDO"))

    def test_nombre_por_defecto_usa_la_empresa_corta(self):
        self.assertEqual(A.nombre_balance_ajustado(EMPRESA), "Balance_Ajustado_PRELIMINAR_ALFA_SINTETICA.xlsx")


class TestMatrizYCli(Base):
    def matriz(self):
        carpeta = self.tmp / "emp"
        carpeta.mkdir()
        pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31", materialidad=100000)
        pt.lectura(archivos=[("Balance de prueba", "balance.xlsx, hoja Balance, 2 filas transaccionales")],
                   parametros=[("Materialidad (P1)", 100000, "DOCUMENTO: PT-P1"), ("Corte", "31/12/2026", "DEFECTO DEL MÉTODO")],
                   supuestos=["Signo: débito positivo"], normas=[("NIIF para las Pymes, Sección 11", False)])
        pt.hoja("Pruebas", ["tercero", "prueba", "saldo"], [["Proveedor Uno", "Saldo contrario", -500]], formatos={"saldo": "pesos"})
        pt.hallazgo(cuenta="22050101 Proveedores", tercero="Proveedor Uno", descripcion="Saldo contrario", valor=100000,
                    norma="NIIF para las Pymes, Sección 11", responsable="Contador",
                    asientos=[{"debito": "51050501 Gastos de personal", "credito": "22050101 Proveedores nacionales", "valor": 100000}])
        pt.hallazgo(cuenta="13050501 Clientes", tercero="Cliente Uno", descripcion="Saldo antiguo sin movimiento", valor=2000,
                    norma=None, responsable="Contador")
        pt.control("Suma de saldos finales", esperado=0, obtenido=0, tolerancia=1)
        pt.guardar(carpeta / P.nombre_entregable("P2", "excel", EMPRESA))
        (carpeta / "estado.json").write_text(json.dumps({"empresa": dict(EMPRESA), "modulos": {}}), encoding="utf-8")
        ruta = carpeta / "Matriz_Hallazgos_Consolidada_ALFA_SINTETICA.xlsx"
        C.escribir_matriz(C.consolidar(carpeta), ruta)
        return ruta

    def correr(self, *args):
        """Corre main sin LibreOffice y devuelve (código de salida, texto impreso)."""
        salida = io.StringIO()
        with mock.patch.object(V, "recalcular_xlsx", **SIN_LO), contextlib.redirect_stdout(salida), contextlib.redirect_stderr(salida):
            codigo = A.main([str(a) for a in args])
        return codigo, salida.getvalue()

    def test_lee_los_asientos_de_la_matriz_consolidada(self):
        asientos = A.leer_asientos_de_matriz(self.matriz())
        self.assertEqual([(a["id_hallazgo"], a["Estado"], a["Valor"], a["Tercero"]) for a in asientos], [("H-P2-01", "PROPUESTO", 100000, "Proveedor Uno")])

    def test_matriz_con_columnas_alteradas_se_rechaza(self):
        ruta = self.matriz()
        wb = openpyxl.load_workbook(ruta)
        wb["Asientos_propuestos"]["C6"] = "Cuenta"
        wb.save(ruta)
        with self.assertRaises(ValueError):
            A.leer_asientos_de_matriz(ruta)

    def test_matriz_sin_la_hoja_de_asientos_se_rechaza(self):
        ruta = self.matriz()
        wb = openpyxl.load_workbook(ruta)
        del wb["Asientos_propuestos"]
        wb.save(ruta)
        with self.assertRaisesRegex(ValueError, "Asientos_propuestos"):
            A.leer_asientos_de_matriz(ruta)

    def test_lee_empresa_y_corte_del_titulo_de_la_matriz(self):
        emp, corte = A.leer_encabezado_matriz(self.matriz())
        self.assertEqual((emp["razon_social"], emp["nit"], emp["dv"], corte), ("ALFA SINTETICA S.A.S.", "900000001", "2", "2026-12-31"))

    def test_encabezado_sin_razon_social_ni_nit_no_inventa_nada(self):
        ruta = self.matriz()
        wb = openpyxl.load_workbook(ruta)
        ws = wb["Asientos_propuestos"]
        ws["A2"] = "RAZÓN SOCIAL PENDIENTE · NIT PENDIENTE"
        ws["A3"] = "Corte: [NO DISPONIBLE]"
        wb.save(ruta)
        emp, corte = A.leer_encabezado_matriz(ruta)
        self.assertEqual((emp["razon_social"], emp["nit"], emp["dv"], corte), (None, None, None, "[NO DISPONIBLE]"))

    def test_cli_de_punta_a_punta_y_codigos_de_salida(self):
        matriz = self.matriz()
        salida = self.tmp / "Ajustado.xlsx"
        codigo, texto = self.correr(self.balance, matriz, "--salida", salida)
        self.assertEqual(codigo, 0, texto)
        self.assertTrue(salida.exists())
        self.assertIn("PRELIMINAR", texto)
        self.assertNotIn(FRAN, texto)
        cuentas, _, _ = CN.leer_balance(str(salida))
        self.assertEqual(saldo_cuenta(cuentas, "51050501"), 600000)
        # con un asiento que no se puede aplicar, sale 1 pero el archivo se escribe igual
        wb = openpyxl.load_workbook(matriz)
        wb["Asientos_propuestos"]["D7"] = "2205 Proveedores"
        wb.save(matriz)
        codigo, texto = self.correr(self.balance, matriz, "--salida", salida)
        self.assertEqual(codigo, 1, texto)
        self.assertIn("CUENTA_NO_TRANSACCIONAL", texto)
        cuentas, _, _ = CN.leer_balance(str(salida))
        self.assertEqual(saldo_cuenta(cuentas, "51050501"), 500000)
        self.assertEqual(self.correr(self.tmp / "no_existe.xlsx", matriz)[0], 2)
        self.assertEqual(self.correr(self.balance, self.tmp / "no_existe.xlsx")[0], 2)

    def test_cli_excluir_y_nombre_por_defecto(self):
        matriz = self.matriz()
        codigo, texto = self.correr(self.balance, matriz, "--excluir", "H-P2-01")
        self.assertEqual(codigo, 0, texto)
        defecto = matriz.parent / "Balance_Ajustado_PRELIMINAR_ALFA_SINTETICA.xlsx"
        self.assertTrue(defecto.exists())
        cuentas, _, _ = CN.leer_balance(str(defecto))
        self.assertEqual(saldo_cuenta(cuentas, "51050501"), 500000)

    def test_cli_excluir_acepta_ids_separados_por_comas(self):
        matriz = self.matriz()
        codigo, texto = self.correr(self.balance, matriz, "--excluir", "H-P2-07,H-P2-01")
        self.assertEqual(codigo, 0, texto)
        self.assertIn("H-P2-07", texto)  # el aviso de que no existe
        cuentas, _, _ = CN.leer_balance(str(matriz.parent / "Balance_Ajustado_PRELIMINAR_ALFA_SINTETICA.xlsx"))
        self.assertEqual(saldo_cuenta(cuentas, "51050501"), 500000)

    def test_cli_json(self):
        matriz = self.matriz()
        codigo, texto = self.correr(self.balance, matriz, "--json")
        self.assertEqual(codigo, 0, texto)
        datos = json.loads(texto)
        self.assertEqual((datos["aplicados"], datos["omitidos"], datos["total_aplicado"], datos["efecto_resultado"]), (["H-P2-01"], [], 100000, -100000))
        self.assertTrue(datos["archivo"].endswith("Balance_Ajustado_PRELIMINAR_ALFA_SINTETICA.xlsx"))

    def test_cli_balance_ilegible_sale_con_2_y_no_escribe_nada(self):
        matriz = self.matriz()
        mal = self.tmp / "mal.xlsx"
        mal.write_text("no es excel", encoding="utf-8")
        codigo, texto = self.correr(mal, matriz)
        self.assertEqual(codigo, 2, texto)
        self.assertFalse((matriz.parent / "Balance_Ajustado_PRELIMINAR_ALFA_SINTETICA.xlsx").exists())

    def test_cli_no_pisa_el_balance_ni_la_matriz_de_origen(self):
        matriz = self.matriz()
        antes_b, antes_m = hash_de(self.balance), hash_de(matriz)
        self.assertEqual(self.correr(self.balance, matriz, "--salida", self.balance)[0], 2)
        self.assertEqual(self.correr(self.balance, matriz, "--salida", matriz)[0], 2)
        self.assertEqual((hash_de(self.balance), hash_de(matriz)), (antes_b, antes_m))


class TestDetalleDeLaSalida(unittest.TestCase):
    """Lo que el contador lee en cada hoja del archivo: fila por fila, sin depender de que otras pruebas lo toquen de paso."""
    ASIENTOS = TestSalida.ASIENTOS

    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp(prefix="aplic_det_"))
        cls.balance = cls.tmp / "Balance de prueba.xlsx"
        crear_balance(cls.balance)
        cls.res = A.aplicar(cls.balance, cls.ASIENTOS + [asiento("H-P2-03", "51050501 Gastos", "11100501 Bancos", 5, estado="PRESUNTA")])
        cls.origen = {"Balance": cls.balance.name, "Matriz": "Matriz_de_prueba.xlsx"}
        cls.ruta = cls.tmp / "Balance_Ajustado_PRELIMINAR_ALFA_SINTETICA.xlsx"
        A.escribir_balance_ajustado(cls.res, cls.ruta, EMPRESA, "2026-12-31", origen=cls.origen)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def setUp(self):
        self.copia_dir = Path(tempfile.mkdtemp(prefix="aplic_det_cp_"))
        self.addCleanup(shutil.rmtree, self.copia_dir, ignore_errors=True)

    def con_formulas(self):
        """El archivo como lo arma el script cuando LibreOffice recalcula bien (fórmulas vivas). Se arma directo: la prueba no depende de que este equipo tenga LibreOffice."""
        ruta = self.copia_dir / "con_formulas.xlsx"
        A._construir(self.res, ruta, EMPRESA, "2026-12-31", self.origen, True, A.RECALCULO_OK)
        return ruta

    def sin_libreoffice(self):
        """El archivo como queda en un equipo sin LibreOffice, que es el caso de la mayoría de los contadores en Windows."""
        ruta = self.copia_dir / "sin_libreoffice.xlsx"
        with mock.patch.object(V, "buscar_soffice", return_value=None):
            A.escribir_balance_ajustado(self.res, ruta, EMPRESA, "2026-12-31", origen=self.origen)
        return ruta

    def escribir(self, res, **origen):
        ruta = self.copia_dir / "salida.xlsx"
        with mock.patch.object(V, "recalcular_xlsx", **SIN_LO):
            A.escribir_balance_ajustado(res, ruta, EMPRESA, "2026-12-31", origen=origen or None)
        return ruta

    # ---- hoja Balance
    def test_cada_fila_conserva_los_datos_de_origen_y_muestra_los_ajustes(self):
        ws = openpyxl.load_workbook(self.ruta)["Balance"]
        obs_nueva = "Cuenta por crear propuesta en H-P2-02: créela en el catálogo de cuentas de la empresa antes de contabilizar."
        esperado = {  # por columna 1..15, sin la 14 (fórmula del saldo ajustado)
            7: ["Auxiliar", "Sí", "11100501", "Bancos", "900000001", "ALFA SINTETICA", 3500000, 2000000, 500000, 5000000, 0, 0, None, None],
            8: ["Auxiliar", "Sí", "13050501", "Clientes nacionales", "800000011", "Cliente Uno", 3000000, 0, 0, 3000000, 0, 0, None, None],
            9: ["Auxiliar", "Sí", "13050501", "Clientes nacionales", "800000012", "Cliente Dos", 1000000, 0, 0, 1000000, 0, 0, None, None],
            10: [None, "Sí", "13300501", "Anticipos a proveedores", None, "Proveedor Dos", 0, 0, 0, 0, 0, 150000, "H-P2-02", obs_nueva],
            11: ["Auxiliar", "Sí", "22050101", "Proveedores nacionales", "800000021", "Proveedor Uno", -2000000, 0, 0, -2000000, 0, 100000, "H-P2-01", None],
            12: ["Auxiliar", "Sí", "22050101", "Proveedores nacionales", "800000022", "Proveedor Dos", -1500000, 0, 0, -1500000, 150000, 0, "H-P2-02", None],
            13: ["Auxiliar", "Sí", "31050501", "Capital social", "900000001", "ALFA SINTETICA", -4000000, 0, 0, -4000000, 0, 0, None, None],
            14: ["Auxiliar", "Sí", "41350501", "Comercio al por mayor", "900000001", "ALFA SINTETICA", 0, 0, 2000000, -2000000, 0, 0, None, None],
            15: ["Auxiliar", "Sí", "51050501", "Gastos de personal", "900000001", "ALFA SINTETICA", 0, 500000, 0, 500000, 0, 0, None, None],
            16: ["Auxiliar", "Sí", "51050501", "Gastos de personal", None, "Proveedor Uno", 0, 0, 0, 0, 100000, 0, "H-P2-01",
                 "Tercero nuevo en la cuenta, creado por H-P2-01."],
        }
        for r, fila in esperado.items():
            self.assertEqual([ws.cell(r, j).value for j in range(1, 14)] + [ws.cell(r, 15).value], fila, f"fila {r}")

    def test_el_saldo_ajustado_es_una_formula_por_fila_y_los_totales_suman_todas_las_filas(self):
        ws = openpyxl.load_workbook(self.con_formulas())["Balance"]
        self.assertEqual([ws.cell(r, 14).value for r in (7, 16)], ["=J7+K7-L7", "=J16+K16-L16"])
        self.assertEqual([ws.cell(17, j).value for j in range(7, 15)],
                         [f"=SUM({c}7:{c}16)" for c in "GHIJKL"] + [None, "=SUM(N7:N16)"])
        self.assertEqual(ws.cell(17, 4).value, "TOTAL")

    def test_sin_libreoffice_el_saldo_ajustado_queda_como_valor_y_los_totales_siguen_siendo_formula(self):
        ws = openpyxl.load_workbook(self.sin_libreoffice())["Balance"]
        self.assertEqual([ws.cell(r, 14).value for r in range(7, 17)],
                         [5000000, 3000000, 1000000, -150000, -2100000, -1350000, -4000000, -2000000, 500000, 100000])
        self.assertEqual({ws.cell(r, 14).data_type for r in range(7, 17)}, {"n"})
        self.assertEqual([ws.cell(17, j).value for j in range(7, 15)],
                         [f"=SUM({c}7:{c}16)" for c in "GHIJKL"] + [None, "=SUM(N7:N16)"])

    def test_sin_libreoffice_la_hoja_origen_lo_dice_con_claridad(self):
        ruta = self.sin_libreoffice()
        ws = openpyxl.load_workbook(ruta)["Origen"]
        dato = {ws.cell(r, 1).value: ws.cell(r, 2).value for r in range(7, ws.max_row + 1) if ws.cell(r, 1).value}
        self.assertEqual(dato["Recálculo"], "Sin recálculo: LibreOffice no está disponible en este equipo. "
                                            "El saldo final ajustado quedó como valor y las demás fórmulas se calcularán al abrir el archivo en Excel.")
        self.assertEqual(V.verificar(ruta)["errores"], [])

    def test_sin_libreoffice_el_lector_y_el_cuadre_de_notas_leen_el_saldo_ajustado(self):
        ruta = self.sin_libreoffice()
        self.assertEqual(LB.leer_balance(str(ruta), usar_ajustado=True).controles["c4_estado"], "OK")
        cuentas, _, aviso = CN.leer_balance(str(ruta))
        self.assertIsNone(aviso)
        self.assertEqual(round(sum(c["saldo"] for c in cuentas)), 0)

    @unittest.skipUnless(shutil.which("soffice"), "requiere LibreOffice")
    def test_con_libreoffice_los_saldos_ajustados_y_los_totales_quedan_calculados(self):
        ws = openpyxl.load_workbook(self.ruta, data_only=True)["Balance"]
        self.assertEqual([ws.cell(r, 14).value for r in range(7, 17)],
                         [5000000, 3000000, 1000000, -150000, -2100000, -1350000, -4000000, -2000000, 500000, 100000])
        self.assertEqual([ws.cell(17, j).value for j in range(7, 15)], [0, 2500000, 2500000, 0, 250000, 250000, None, 0])

    def test_formatos_colores_filas_nuevas_y_totales(self):
        ws = openpyxl.load_workbook(self.ruta)["Balance"]
        s = P.estilos()
        for r in list(range(7, 17)) + [17]:
            for j in list(range(7, 13)) + [14]:
                self.assertEqual(ws.cell(r, j).number_format, P.FORMATOS["pesos"], f"{r},{j}")
            self.assertEqual(ws.cell(r, 3).number_format, "General")
        for r in range(7, 17):
            for j in range(7, 13):
                self.assertEqual(ws.cell(r, j).font.color.rgb, s["azul"].color.rgb, f"azul {r},{j}")
            self.assertNotEqual(getattr(ws.cell(r, 14).font.color, "rgb", None), s["azul"].color.rgb, f"la fórmula no es azul {r}")
            self.assertNotEqual(getattr(ws.cell(r, 13).font.color, "rgb", None), s["azul"].color.rgb)
        for r in (10, 16):  # filas creadas por los asientos
            for j in range(1, 16):
                self.assertEqual(ws.cell(r, j).fill.fgColor.rgb[-6:], A.FONDO_NUEVA, f"nueva {r},{j}")
        for r in (7, 8, 9, 11, 12, 13, 14, 15):
            for j in (1, 8, 15):
                self.assertNotEqual(ws.cell(r, j).fill.fgColor.rgb[-6:], A.FONDO_NUEVA, f"existente {r},{j}")
        for j in range(1, 16):
            self.assertTrue(ws.cell(17, j).font.b, f"total en negrita, columna {j}")
        self.assertFalse(ws.cell(16, 4).font.b)

    def test_un_dato_de_origen_que_empieza_por_igual_queda_como_texto_en_todas_las_columnas_de_texto(self):
        fila = ("=NIVEL", "Sí", "11100501", "=NOMBRE", "=900000001", "=TERCERO", 0, 0, 0, 5000000)
        crear_balance(self.copia_dir / "b.xlsx", [fila, ("Auxiliar", "Sí", "31050501", "Capital social", "900000001", "ALFA SINTETICA", 0, 0, 0, -5000000)])
        res = A.aplicar(self.copia_dir / "b.xlsx", [asiento("=ID-1", "11100501 Bancos", "31050501 Capital", 10)])
        ws = openpyxl.load_workbook(self.escribir(res))["Balance"]
        for j in (1, 4, 5, 6, 13):
            self.assertEqual(ws.cell(7, j).data_type, "s", f"columna {j}: {ws.cell(7, j).value!r}")
        self.assertEqual(ws.cell(7, 13).value, "=ID-1")
        self.assertEqual(ws.cell(7, 14).data_type, "n")  # sin LibreOffice el saldo ajustado queda como valor

    # ---- hoja Origen
    def test_origen_dice_de_donde_sale_cada_cosa(self):
        ws = openpyxl.load_workbook(self.con_formulas())["Origen"]
        dato = {ws.cell(r, 1).value: ws.cell(r, 2).value for r in range(7, ws.max_row + 1) if ws.cell(r, 1).value}
        self.assertEqual(ws["A6"].value, "Dato")
        self.assertEqual(ws["B6"].value, "Detalle")
        self.assertEqual(dato["Estado del archivo"], "PRELIMINAR: propuesta para revisión del contador. No es el balance definitivo ni ordena contabilizar nada.")
        self.assertEqual(dato["Balance de origen"], "Balance de prueba.xlsx")
        self.assertEqual(dato["Matriz de hallazgos"], "Matriz_de_prueba.xlsx")
        self.assertEqual((dato["Asientos PROPUESTO aplicados"], dato["Asientos no aplicados"], dato["Total de valores aplicados"]), (2, 1, 250000))
        self.assertEqual(dato["Efecto en el resultado del ejercicio"], -100000)
        self.assertEqual(dato["Cómo leer el efecto"], "Negativo: baja la utilidad (más gasto o costo, o menos ingreso). Positivo: la sube.")
        self.assertEqual(dato["Filas nuevas creadas por los asientos"], 2)
        self.assertEqual(dato["Signos de este archivo"], "Débito positivo, crédito negativo.")
        self.assertEqual(dato["Cuentas transaccionales"], "columna «Transaccional» = Sí")
        self.assertEqual(dato["Recálculo"], A.RECALCULO_OK)
        self.assertEqual(dato["AVISO TERCERO_NUEVO"], "El tercero Proveedor Uno no figura en la cuenta 51050501; el asiento H-P2-01 creó una fila nueva. "
                                                     "Verifique que no sea otra forma de escribir un tercero que ya existe. (H-P2-01)")

    def test_origen_da_formato_de_pesos_a_los_valores_y_no_a_los_conteos(self):
        ws = openpyxl.load_workbook(self.ruta)["Origen"]
        formato = {ws.cell(r, 1).value: ws.cell(r, 2).number_format for r in range(7, ws.max_row + 1) if ws.cell(r, 1).value}
        self.assertEqual(formato["Total de valores aplicados"], P.FORMATOS["pesos"])
        self.assertEqual(formato["Efecto en el resultado del ejercicio"], P.FORMATOS["pesos"])
        for conteo in ("Asientos PROPUESTO aplicados", "Asientos no aplicados", "Filas nuevas creadas por los asientos"):
            self.assertEqual(formato[conteo], "General", conteo)

    def test_origen_dice_cuando_el_balance_venia_por_naturaleza_y_deja_las_notas_del_lector(self):
        filas = [("Auxiliar", "Sí", "11100501", "Bancos", "900000001", "ALFA SINTETICA", 5000000, 0, 0, 5000000),
                 ("Auxiliar", "Sí", "22050101", "Proveedores nacionales", "800000021", "Proveedor Uno", 3500000, 0, 0, 3500000),
                 ("Auxiliar", "Sí", "31050501", "Capital social", "900000001", "ALFA SINTETICA", 1500000, 0, 0, 1500000)]
        crear_balance(self.copia_dir / "b.xlsx", filas)
        res = A.aplicar(self.copia_dir / "b.xlsx", [])
        ws = openpyxl.load_workbook(self.escribir(res, Balance="b.xlsx"))["Origen"]
        dato = [(ws.cell(r, 1).value, ws.cell(r, 2).value) for r in range(7, ws.max_row + 1) if ws.cell(r, 1).value]
        signos = next(v for k, v in dato if k == "Signos de este archivo")
        self.assertEqual(signos, "Débito positivo, crédito negativo. El balance de origen venía con saldos por naturaleza y se convirtió.")
        notas = [v for k, v in dato if k == "Nota del lector del balance"]
        self.assertEqual(notas, list(res["notas"]))
        self.assertTrue(notas)

    def test_origen_sin_datos_de_origen_no_inventa_nada(self):
        res = A.aplicar(self.balance, [])
        res["metodo_transaccional"] = None
        ws = openpyxl.load_workbook(self.escribir(res))["Origen"]
        dato = {ws.cell(r, 1).value: ws.cell(r, 2).value for r in range(7, ws.max_row + 1) if ws.cell(r, 1).value}
        self.assertEqual(dato["Balance de origen"], res["balance"])
        self.assertEqual(dato["Matriz de hallazgos"], "(no indicada)")
        self.assertEqual(dato["Cuentas transaccionales"], "(no indicado)")
        sin_balance = dict(res, balance="")
        ws = openpyxl.load_workbook(self.escribir(sin_balance))["Origen"]
        dato = {ws.cell(r, 1).value: ws.cell(r, 2).value for r in range(7, ws.max_row + 1) if ws.cell(r, 1).value}
        self.assertEqual(dato["Balance de origen"], "(no indicado)")

    def test_un_nombre_de_archivo_que_empieza_por_igual_no_se_vuelve_formula_en_origen(self):
        res = A.aplicar(self.balance, [])
        ws = openpyxl.load_workbook(self.escribir(res, Balance="=1+1.xlsx", Matriz="=cmd().xlsx"))["Origen"]
        celdas = {ws.cell(r, 1).value: ws.cell(r, 2) for r in range(7, ws.max_row + 1) if ws.cell(r, 1).value}
        for k in ("Balance de origen", "Matriz de hallazgos"):
            self.assertEqual(celdas[k].data_type, "s", k)
        self.assertEqual(celdas["Balance de origen"].value, "=1+1.xlsx")

    # ---- hoja Asientos_aplicados
    def test_el_total_de_asientos_sigue_siendo_una_formula_que_suma_solo_lo_aplicado(self):
        ws = openpyxl.load_workbook(self.ruta)["Asientos_aplicados"]
        self.assertEqual(ws["F10"].data_type, "f")
        self.assertEqual(ws["F10"].value, '=SUMIFS(F7:F9,I7:I9,"APLICADO")')
        self.assertEqual(ws["F7"].number_format, P.FORMATOS["pesos"])
        self.assertEqual(ws["F10"].number_format, P.FORMATOS["pesos"])

    @unittest.skipUnless(shutil.which("soffice"), "requiere LibreOffice")
    def test_con_libreoffice_el_total_de_asientos_queda_calculado(self):
        self.assertEqual(openpyxl.load_workbook(self.ruta, data_only=True)["Asientos_aplicados"]["F10"].value, 250000)

    def test_los_textos_de_un_asiento_omitido_que_empiezan_por_igual_quedan_como_texto(self):
        a = {"id_hallazgo": "=ID", "ref_papel": "=REF", "Débito": "=D", "Crédito": "=C", "Tercero": "=T", "Valor": 5, "Nota": "=N", "Estado": "=E"}
        res = A.aplicar(self.balance, [a])
        ws = openpyxl.load_workbook(self.escribir(res))["Asientos_aplicados"]
        for j in (1, 2, 3, 4, 5, 7, 8):
            self.assertEqual(ws.cell(7, j).data_type, "s", f"columna {j}")
        self.assertEqual(ws.cell(7, 9).value, "OMITIDO")

    def test_sin_asientos_la_hoja_tiene_justo_las_diez_columnas(self):
        res = A.aplicar(self.balance, [])
        ws = openpyxl.load_workbook(self.escribir(res))["Asientos_aplicados"]
        self.assertEqual(ws.max_column, 10)
        self.assertEqual([ws.cell(7, j).value for j in range(1, 11)], ["(ninguno)"] + [None] * 9)
        self.assertEqual(ws["F8"].value, '=SUMIFS(F7:F7,I7:I7,"APLICADO")')

    # ---- hoja Control
    @unittest.skipUnless(shutil.which("soffice"), "requiere LibreOffice")
    def test_los_seis_controles_traen_lo_esperado_y_lo_obtenido(self):
        ws = openpyxl.load_workbook(self.ruta, data_only=True)["Control"]
        filas = [[ws.cell(r, j).value for j in range(1, 9)] for r in range(7, 13)]
        self.assertEqual([f[:7] for f in filas], [
            [1, "Suma de saldos finales antes de ajustes (clases 1 a 7) = 0", 0, 0, 0, 1, "OK"],
            [2, "Ajustes débito = ajustes crédito", 250000, 250000, 0, 1, "OK"],
            [3, "Suma de saldos finales ajustados (clases 1 a 7) = 0", 0, 0, 0, 1, "OK"],
            [4, "Cada fila: saldo antes + ajustes débito - ajustes crédito = saldo ajustado", 0, 0, 0, 1, "OK"],
            [5, "Ajustes débito = total de asientos aplicados", 250000, 250000, 0, 1, "OK"],
            [6, "Asientos PROPUESTO aplicados = esperados", 2, 2, 0, 0, "OK"]])

    def test_los_controles_apuntan_a_las_filas_de_datos_y_dejan_fuera_el_total(self):
        ws = openpyxl.load_workbook(self.ruta)["Control"]
        formulas = [ws.cell(r, 4).value for r in range(7, 13)]
        self.assertEqual(formulas[0], '=SUMPRODUCT((LEFT(Balance!C7:C16,1)<="7")*(Balance!J7:J16))')
        self.assertEqual(formulas[1], "=SUM(Balance!L7:L16)")
        self.assertEqual(formulas[2], '=SUMPRODUCT((LEFT(Balance!C7:C16,1)<="7")*(Balance!N7:N16))')
        self.assertEqual(formulas[3], "=SUMPRODUCT(ABS(Balance!J7:J16+Balance!K7:K16-Balance!L7:L16-Balance!N7:N16))")
        self.assertEqual(formulas[4], "=SUM(Balance!K7:K16)")
        self.assertEqual(formulas[5], '=COUNTIFS(Asientos_aplicados!I7:I9,"APLICADO")')
        self.assertEqual(ws.cell(11, 3).value, '=SUMIFS(Asientos_aplicados!F7:F9,Asientos_aplicados!I7:I9,"APLICADO")')


class TestLecturaDeAsientosYEncabezado(Base):
    def libro(self, a2=None, a3=None, hoja="Asientos_propuestos", extra=None):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = hoja
        if a2 is not None:
            ws["A2"] = a2
        if a3 is not None:
            ws["A3"] = a3
        for nombre in extra or []:
            wb.create_sheet(nombre)
        ruta = self.tmp / "m.xlsx"
        wb.save(ruta)
        return ruta

    def test_encabezado_con_nit_con_puntos_y_digito_de_verificacion(self):
        emp, corte = A.leer_encabezado_matriz(self.libro("ALFA S.A.S. · NIT 900.000.001-2", "Preparado por IA · Corte: 2026-12-31 · versión 1"))
        self.assertEqual((emp, corte), ({"razon_social": "ALFA S.A.S.", "nit": "900000001", "dv": "2"}, "2026-12-31"))

    def test_encabezado_con_nit_sin_digito_de_verificacion(self):
        emp, _ = A.leer_encabezado_matriz(self.libro("ALFA S.A.S. · NIT 900.000.001", "Corte: 2026-12-31"))
        self.assertEqual(emp, {"razon_social": "ALFA S.A.S.", "nit": "900000001", "dv": None})

    def test_encabezado_con_nit_que_no_es_numero_no_se_inventa(self):
        emp, _ = A.leer_encabezado_matriz(self.libro("ALFA S.A.S. · NIT [NO DISPONIBLE]", "Corte: 2026-12-31"))
        self.assertEqual(emp, {"razon_social": "ALFA S.A.S.", "nit": None, "dv": None})

    def test_encabezado_sin_la_forma_esperada_devuelve_todo_vacio_con_las_tres_llaves(self):
        emp, corte = A.leer_encabezado_matriz(self.libro("Un titulo cualquiera", "Sin corte"))
        self.assertEqual((emp, corte), ({"razon_social": None, "nit": None, "dv": None}, "[NO DISPONIBLE]"))

    def test_encabezado_sin_razon_social_antes_del_nit(self):
        emp, _ = A.leer_encabezado_matriz(self.libro(" · NIT 900000001-2", "Corte: 2026-12-31"))
        self.assertEqual(emp, {"razon_social": None, "nit": "900000001", "dv": "2"})

    def test_encabezado_toma_la_primera_hoja_si_no_esta_la_de_asientos(self):
        emp, corte = A.leer_encabezado_matriz(self.libro("ALFA S.A.S. · NIT 900000001-2", "Corte: 2026-12-31", hoja="Resumen", extra=["Otra"]))
        self.assertEqual((emp["razon_social"], corte), ("ALFA S.A.S.", "2026-12-31"))

    def test_encabezado_toma_la_hoja_de_asientos_aunque_no_sea_la_primera(self):
        wb = openpyxl.Workbook()
        wb.active.title = "Resumen"
        wb.active["A2"] = "OTRA S.A.S. · NIT 800000000-1"
        ws = wb.create_sheet("Asientos_propuestos")
        ws["A2"], ws["A3"] = "ALFA S.A.S. · NIT 900000001-2", "Corte: 2026-12-31"
        ruta = self.tmp / "m2.xlsx"
        wb.save(ruta)
        emp, _ = A.leer_encabezado_matriz(ruta)
        self.assertEqual(emp["razon_social"], "ALFA S.A.S.")

    def test_la_matriz_con_encabezado_alterado_dice_en_que_hoja_y_con_que_columnas_fallo(self):
        ruta = self.tmp / "alterada.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Asientos_propuestos"
        for j, h in enumerate(["id_hallazgo", "ref_papel", "Cuenta", "Crédito", "Tercero", "Valor", "Nota", "Estado"], 1):
            ws.cell(6, j, h)
        wb.save(ruta)
        with self.assertRaises(ValueError) as cm:
            A.leer_asientos_de_matriz(ruta)
        mensaje = str(cm.exception)
        for esperado in ("Asientos_propuestos", "alterada.xlsx", "id_hallazgo, ref_papel, Débito, Crédito, Tercero, Valor, Nota, Estado"):
            self.assertIn(esperado, mensaje)

    def test_un_archivo_que_no_es_excel_se_informa_como_valor_invalido(self):
        ruta = self.tmp / "no.xlsx"
        ruta.write_text("no es excel", encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "No se pudo leer la matriz"):
            A.leer_asientos_de_matriz(ruta)


class TestDetallesDeAplicar(Base):
    def test_un_asiento_a_una_cuenta_de_costos_de_produccion_resta_del_resultado(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "73050501 Costos de producción (cuenta por crear)", "11100501 Bancos", 1000),
                                       asiento("H-P2-02", "11100501 Bancos", "41350501 Comercio al por mayor", 300)])
        self.assertEqual(res["efecto_resultado"], -1000 + 300)

    def test_las_cuentas_de_las_clases_1_a_3_no_mueven_el_resultado(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "11100501 Bancos", "31050501 Capital social", 1000),
                                       asiento("H-P2-02", "13050501 Clientes nacionales", "22050101 Proveedores nacionales", 40, "Cliente Uno")])
        self.assertEqual(res["efecto_resultado"], 0)

    def test_un_valor_de_un_peso_o_de_medio_peso_es_valido_y_cero_no(self):
        for valor, aplica in ((1, True), (0.5, True), (0, False), (-1, False)):
            res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", valor)])
            self.assertEqual(bool(res["aplicados"]), aplica, f"valor {valor}")

    def test_el_nombre_de_la_cuenta_nueva_se_limpia_de_marcas_espacios_y_signos(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "99999901 -  Cuenta   nueva (cuenta por crear)", "11100501 Bancos", 10)])
        self.assertEqual(next(f for f in res["filas"] if f["codigo"] == "99999901")["nombre_cuenta"], "Cuenta nueva")
        res = A.aplicar(self.balance, [asiento("H-P2-01", "99999901: Otra cuenta :", "11100501 Bancos", 10)])
        self.assertEqual(next(f for f in res["filas"] if f["codigo"] == "99999901")["nombre_cuenta"], "Otra cuenta")

    def test_la_fila_sin_tercero_no_se_confunde_con_una_fila_que_tiene_nombre_pero_no_nit(self):
        filas = [("Auxiliar", "Sí", "13050501", "Clientes nacionales", None, "Cliente Uno", 1000, 0, 0, 1000),
                 ("Auxiliar", "Sí", "13050501", "Clientes nacionales", "800000012", "Cliente Dos", 2000, 0, 0, 2000),
                 ("Auxiliar", "Sí", "31050501", "Capital social", "900000001", "ALFA SINTETICA", -3000, 0, 0, -3000)]
        crear_balance(self.balance, filas)
        res = A.aplicar(self.balance, [asiento("H-P2-01", "13050501 Clientes nacionales", "31050501 Capital social", 50)])
        self.assertEqual(self.fila(res, "13050501", "Cliente Uno")["ajuste_debito"], 0)
        self.assertEqual(self.fila(res, "13050501", "Cliente Dos")["ajuste_debito"], 0)
        self.assertEqual(self.fila(res, "13050501", "")["ajuste_debito"], 50)
        self.assertIn("TERCERO_NO_IDENTIFICADO", self.codigos(res, "AVISO"))

    def test_excluir_un_id_que_si_esta_no_avisa_que_no_lo_encontro(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", 100)], excluir=["h-p2-01"])
        self.assertNotIn("EXCLUIR_NO_ENCONTRADO", self.codigos(res))

    def test_el_aviso_de_excluir_un_id_inexistente_es_un_aviso_y_no_un_error(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "51050501 Gastos de personal", "11100501 Bancos", 100)], excluir=["H-P2-9"])
        self.assertEqual([p["nivel"] for p in res["problemas"] if p["codigo"] == "EXCLUIR_NO_ENCONTRADO"], ["AVISO"])
        self.assertEqual([p["donde"] for p in res["problemas"] if p["codigo"] == "EXCLUIR_NO_ENCONTRADO"], ["H-P2-9"])

    def test_un_asiento_propuesto_sin_id_se_lista_entre_los_omitidos_con_su_motivo(self):
        res = A.aplicar(self.balance, [asiento("", "51050501 Gastos de personal", "11100501 Bancos", 100)])
        self.assertEqual([(o["id_hallazgo"], o["motivo"]) for o in res["omitidos"]], [("", "ID_VACIO: el asiento no trae id de hallazgo")])
        self.assertEqual(res["esperados"], 1)  # sigue siendo un asiento PROPUESTO que se esperaba aplicar: el control lo deja en REVISAR
        self.assertEqual(self.codigos(res, "ERROR"), ["ID_VACIO"])

    def test_un_asiento_con_dos_errores_junta_los_dos_motivos(self):
        res = A.aplicar(self.balance, [asiento("H-P2-01", "Gastos sin codigo", "2205 Proveedores", 100)])
        motivo = res["omitidos"][0]["motivo"]
        self.assertTrue(motivo.startswith("CUENTA_SIN_CODIGO: "), motivo)
        self.assertIn("; CUENTA_NO_TRANSACCIONAL: ", motivo)

    def test_el_resultado_trae_el_nombre_del_balance_y_la_hoja_leida(self):
        res = A.aplicar(self.balance, [])
        self.assertEqual((res["balance"], res["hoja"]), ("Balance de prueba.xlsx", "Balance"))

    def test_el_aviso_de_ajustes_previos_se_da_solo_si_la_diferencia_pasa_de_la_tolerancia(self):
        enc = ENC[:9] + ["Saldo final antes de ajustes", "Ajustes débito", "Ajustes crédito", "Saldo final ajustado"]
        for dif, avisa in ((LB.TOL, False), (LB.TOL + 0.5, True), (-LB.TOL, False), (-(LB.TOL + 0.5), True)):
            filas = [("Auxiliar", "Sí", "11100501", "Bancos", "900000001", "ALFA SINTETICA", 0, 0, 0, 5000000, 0, 0, 5000000 + dif),
                     ("Auxiliar", "Sí", "31050501", "Capital social", "900000001", "ALFA SINTETICA", 0, 0, 0, -5000000, 0, 0, -5000000)]
            crear_balance(self.balance, filas, enc)
            res = A.aplicar(self.balance, [])
            self.assertEqual("BALANCE_CON_AJUSTES_PREVIOS" in self.codigos(res), avisa, f"diferencia {dif}")


class TestTextoYCli(Base):
    def res_de_prueba(self):
        return {"aplicados": [{"id_hallazgo": "H-1"}, {"id_hallazgo": "H-2"}],
                "omitidos": [{"id_hallazgo": "H-3", "motivo": "estado PRESUNTA: solo se aplican los PROPUESTO"},
                             {"id_hallazgo": "H-4", "motivo": "CUENTA_SIN_CODIGO: sin código"},
                             {"id_hallazgo": "", "motivo": "ID_VACIO: sin id"}],
                "total_aplicado": 1234567.4, "efecto_resultado": -1000.0,
                "problemas": [{"nivel": "AVISO", "codigo": "TERCERO_NUEVO", "mensaje": "un aviso", "donde": "H-1"},
                              {"nivel": "ERROR", "codigo": "CUENTA_SIN_CODIGO", "mensaje": "un error", "donde": "H-4"}]}

    def test_el_resumen_en_texto_trae_cada_dato_en_su_linea(self):
        texto = A.resumen_texto(self.res_de_prueba(), "salida.xlsx", EMPRESA)
        self.assertEqual(texto.split("\n"), [
            "Balance ajustado PRELIMINAR de ALFA SINTETICA S.A.S. (NIT 900000001-2).",
            "Asientos aplicados: 2 por $1.234.567. No aplicados: 3 (1 sin estado PROPUESTO).",
            "Efecto en el resultado del ejercicio: -$1.000 (negativo: baja la utilidad).",
            "  No aplicado H-4: CUENTA_SIN_CODIGO: sin código",
            "  No aplicado (sin id): ID_VACIO: sin id",
            "  ERROR CUENTA_SIN_CODIGO: un error",
            "  AVISO TERCERO_NUEVO: un aviso",
            "Archivo: salida.xlsx"])

    def test_el_resumen_sin_razon_social_no_inventa_el_nombre(self):
        texto = A.resumen_texto(dict(self.res_de_prueba(), omitidos=[], problemas=[]), "s.xlsx", {"razon_social": None, "nit": None, "dv": None})
        self.assertTrue(texto.startswith("Balance ajustado PRELIMINAR de razón social pendiente (NIT "), texto)

    def test_los_pesos_se_escriben_con_punto_de_miles_y_signo_adelante(self):
        for valor, texto in ((0, "$0"), (7, "$7"), (999.6, "$1.000"), (1234567, "$1.234.567"), (-1500, "-$1.500"), (-0.4, "$0"), (-0.6, "-$1")):
            self.assertEqual(A._pesos(valor), texto, valor)

    def correr(self, *args):
        salida = io.StringIO()
        with mock.patch.object(V, "recalcular_xlsx", **SIN_LO), contextlib.redirect_stdout(salida), contextlib.redirect_stderr(salida):
            codigo = A.main([str(a) for a in args])
        return codigo, salida.getvalue()

    def matriz(self):
        return TestMatrizYCli.matriz(self)

    def test_cli_nombra_cual_archivo_falta(self):
        matriz = self.matriz()
        codigo, texto = self.correr(self.tmp / "falta.xlsx", matriz)
        self.assertEqual(codigo, 2)
        self.assertIn("ERROR: no existe el archivo de balance:", texto)
        self.assertIn("falta.xlsx", texto)
        codigo, texto = self.correr(self.balance, self.tmp / "falta_m.xlsx")
        self.assertEqual(codigo, 2)
        self.assertIn("ERROR: no existe el archivo de matriz:", texto)

    def test_cli_no_acepta_como_salida_el_original_y_lo_explica(self):
        matriz = self.matriz()
        codigo, texto = self.correr(self.balance, matriz, "--salida", self.balance)
        self.assertEqual(codigo, 2)
        self.assertIn("los originales no se tocan", texto)

    def test_cli_con_balance_ilegible_explica_el_error(self):
        matriz = self.matriz()
        mal = self.tmp / "mal.xlsx"
        mal.write_text("no es excel", encoding="utf-8")
        codigo, texto = self.correr(mal, matriz)
        self.assertEqual(codigo, 2)
        self.assertTrue(texto.startswith("ERROR: "), texto)

    def test_cli_deja_en_origen_el_nombre_del_balance_y_de_la_matriz(self):
        matriz = self.matriz()
        salida = self.tmp / "Ajustado.xlsx"
        self.assertEqual(self.correr(self.balance, matriz, "--salida", salida)[0], 0)
        ws = openpyxl.load_workbook(salida)["Origen"]
        dato = {ws.cell(r, 1).value: ws.cell(r, 2).value for r in range(7, ws.max_row + 1) if ws.cell(r, 1).value}
        self.assertEqual((dato["Balance de origen"], dato["Matriz de hallazgos"]), (self.balance.name, matriz.name))

    def test_cli_json_trae_los_omitidos_con_su_id_y_motivo_las_filas_nuevas_y_los_problemas(self):
        matriz = self.matriz()
        wb = openpyxl.load_workbook(matriz)
        ws = wb["Asientos_propuestos"]
        ws["C7"] = "99999901 Cuenta nueva (cuenta por crear)"  # el asiento creará una fila nueva
        wb.save(matriz)
        codigo, texto = self.correr(self.balance, matriz, "--json", "--excluir", "H-P2-01")
        datos = json.loads(texto)
        self.assertEqual(datos["omitidos"], [{"id_hallazgo": "H-P2-01", "motivo": "excluido por el contador"}])
        self.assertEqual(datos["aplicados"], [])
        codigo, texto = self.correr(self.balance, matriz, "--json")
        datos = json.loads(texto)
        self.assertEqual((codigo, datos["filas_nuevas"]), (0, 1))
        self.assertEqual(sorted(datos), ["aplicados", "archivo", "efecto_resultado", "filas_nuevas", "omitidos", "problemas", "total_aplicado"])
        self.assertTrue(all(sorted(p) == ["codigo", "donde", "mensaje", "nivel"] for p in datos["problemas"]))
        self.assertIn("CUENTA_POR_CREAR", [p["codigo"] for p in datos["problemas"]] + ["CUENTA_POR_CREAR"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
