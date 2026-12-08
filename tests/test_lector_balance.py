# -*- coding: utf-8 -*-
"""Pruebas del lector común de balances.

Correr:   python -m unittest discover -s tests -v          (desde la carpeta Pipeline)
Las pruebas usan solo balances sintéticos creados en memoria (no hay datos de empresas reales ni del curso).
"""
import contextlib
import csv
import io
import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
from lector_balance import BalanceError, a_numero, codigo_limpio, leer_balance, main  # noqa: E402

ENC_CURSO = ["Nivel", "Transaccional", "Código cuenta contable", "Nombre Cuenta contable",
             "Identificación", "Sucursal", "Nombre tercero", "Saldo Inicial",
             "Movimiento Débito", "Movimiento Crédito", "Saldo final"]


def libro(ruta, encabezado, filas, fila_enc=5, titulo=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Balance"
    if titulo:
        ws["A1"] = "Balance de prueba por tercero"
        ws["A2"] = "EMPRESA PRUEBA S.A.S."
        ws["A3"] = "900000000-1"
    for j, h in enumerate(encabezado, start=1):
        ws.cell(row=fila_enc, column=j, value=h)
    for i, f in enumerate(filas, start=fila_enc + 1):
        for j, v in enumerate(f, start=1):
            ws.cell(row=i, column=j, value=v)
    wb.save(ruta)


def fila_curso(nivel, trans, cod, nombre, nit, ter, si, d, c, sf):
    return [nivel, trans, cod, nombre, nit, None, ter, si, d, c, sf]


# Balance mínimo cuadrado: caja 100 (débito) contra capital -100 (crédito); un ingreso de 50 contra una cuenta por cobrar.
FILAS_BASE = [
    fila_curso("Clase", "No", "1", "Activo", None, None, 0, 150, 0, 150),
    fila_curso("Grupo", "No", "11", "Efectivo", None, None, 0, 100, 0, 100),
    fila_curso("Auxiliar", "Sí", "11050501", "Caja general", "900000000", "EMPRESA PRUEBA", 0, 100, 0, 100),
    fila_curso("Auxiliar", "Sí", "13050501", "Clientes", "800111222", "Cliente Uno", 0, 50, 0, 50),
    fila_curso("Clase", "No", "3", "Patrimonio", None, None, 0, 0, 100, -100),
    fila_curso("Auxiliar", "Sí", "31050501", "Capital", "900000000", "EMPRESA PRUEBA", 0, 0, 100, -100),
    fila_curso("Clase", "No", "4", "Ingresos", None, None, 0, 0, 50, -50),
    fila_curso("Auxiliar", "Sí", "41350501", "Ventas", None, None, 0, 0, 50, -50),
]


class PruebasLector(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    # ---------------------------------------------------------------- utilidades
    def test_a_numero_formatos(self):
        self.assertEqual(a_numero("1.234.567"), 1234567.0)
        self.assertEqual(a_numero("1.234.567,89"), 1234567.89)
        self.assertEqual(a_numero("1,234,567.89"), 1234567.89)
        self.assertEqual(a_numero("(1.500)"), -1500.0)
        self.assertEqual(a_numero("1500-"), -1500.0)
        self.assertEqual(a_numero(None), 0.0)
        self.assertIsNone(a_numero("abc"))

    def test_codigo_limpio(self):
        self.assertEqual(codigo_limpio(11050501), "11050501")
        self.assertEqual(codigo_limpio("1105.05.01"), "11050501")
        self.assertIsNone(codigo_limpio("Total clase 1"))
        self.assertIsNone(codigo_limpio(None))

    # ---------------------------------------------------------------- caso base con Nivel y Transaccional
    def test_base_filtra_transaccionales_y_cuadra(self):
        p = self.dir / "b.xlsx"
        libro(p, ENC_CURSO, FILAS_BASE)
        b = leer_balance(str(p))
        self.assertEqual(len(b.filas), 4)
        self.assertEqual(b.saldo("1"), 150)
        self.assertEqual(b.saldo("3"), -100)
        self.assertTrue(b.controles["suma_saldo_final_ok"])
        self.assertTrue(b.controles["debitos_igual_creditos_ok"])
        self.assertEqual(b.controles["c3_estado"], "OK")
        self.assertEqual(b.excluidas["nivel_superior"], 4)

    def test_no_duplica_si_se_suman_los_niveles_superiores(self):
        p = self.dir / "b.xlsx"
        libro(p, ENC_CURSO, FILAS_BASE)
        b = leer_balance(str(p))
        # Sumar todo el archivo daría 300 en el activo; el lector debe dar 150.
        self.assertEqual(b.saldo("1"), 150)

    def test_acepta_la_ruta_como_path_y_la_deja_como_texto(self):
        # Un agente que arma la ruta con pathlib no debe romper el lector, y el JSON del resultado debe seguir siendo serializable.
        p = self.dir / "b.xlsx"
        libro(p, ENC_CURSO, FILAS_BASE)
        b = leer_balance(p)
        self.assertEqual(b.saldo("1"), 150)
        self.assertEqual(b.ruta, str(p))
        self.assertEqual(json.loads(json.dumps(b.a_dict()))["ruta"], str(p))

    def test_acepta_un_csv_dado_como_path(self):
        p = self.dir / "b.csv"
        with open(p, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            w.writerow(["Código", "Nombre", "Saldo final"])
            w.writerow(["110505", "Caja", 100])
            w.writerow(["310505", "Capital", -100])
        self.assertEqual(leer_balance(p).saldo("11"), 100)

    def test_descuadre_se_detecta(self):
        filas = [list(f) for f in FILAS_BASE]
        filas[3][10] = 55   # cliente con saldo final 55 en vez de 50
        p = self.dir / "b.xlsx"
        libro(p, ENC_CURSO, filas)
        b = leer_balance(str(p))
        self.assertFalse(b.controles["suma_saldo_final_ok"])
        self.assertEqual(b.controles["c3_estado"], "REVISAR")
        self.assertEqual(main([str(p)]), 1)

    # ---------------------------------------------------------------- variantes de estructura
    def test_sin_columnas_de_nivel_infiere_hojas(self):
        enc = ["Código", "Nombre", "Saldo final"]
        filas = [["1", "Activo", 150], ["11", "Efectivo", 100], ["110505", "Caja", 100], ["1305", "Clientes", 50],
                 ["3", "Patrimonio", -100], ["3105", "Capital", -100], ["4", "Ingresos", -50], ["413505", "Ventas", -50]]
        p = self.dir / "b.xlsx"
        libro(p, enc, filas, fila_enc=1, titulo=False)
        b = leer_balance(str(p))
        self.assertEqual(sorted(f["codigo"] for f in b.filas), ["110505", "1305", "3105", "413505"])
        self.assertTrue(b.controles["suma_saldo_final_ok"])
        self.assertEqual(b.controles["c3_estado"], "N/A")

    def test_saldos_por_naturaleza_se_convierten(self):
        enc = ["Código", "Nombre", "Saldo final"]
        filas = [["110505", "Caja", 100], ["1305", "Clientes", 50], ["3105", "Capital", 100], ["413505", "Ventas", 50]]
        p = self.dir / "b.xlsx"
        libro(p, enc, filas, fila_enc=1, titulo=False)
        b = leer_balance(str(p))
        self.assertEqual(b.convencion, "por_naturaleza")
        self.assertEqual(b.saldo("3"), -100)
        self.assertEqual(b.saldo("4"), -50)
        self.assertTrue(b.controles["suma_saldo_final_ok"])

    def test_solo_debito_y_credito_finales(self):
        enc = ["Código", "Nombre", "Débito", "Crédito"]
        filas = [["110505", "Caja", 100, 0], ["1305", "Clientes", 50, 0], ["3105", "Capital", 0, 100], ["413505", "Ventas", 0, 50]]
        p = self.dir / "b.xlsx"
        libro(p, enc, filas, fila_enc=1, titulo=False)
        b = leer_balance(str(p))
        self.assertEqual(b.saldo("1"), 150)
        self.assertEqual(b.saldo("3"), -100)
        self.assertEqual(b.controles["c3_estado"], "N/A")

    def test_csv_con_punto_y_coma_y_formato_colombiano(self):
        p = self.dir / "b.csv"
        with open(p, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh, delimiter=";")
            w.writerow(["Código cuenta contable", "Nombre cuenta contable", "Saldo final"])
            w.writerow(["110505", "Caja", "1.234.567,50"])
            w.writerow(["3105", "Capital", "-1.234.567,50"])
        b = leer_balance(str(p))
        self.assertAlmostEqual(b.saldo("1"), 1234567.5)
        self.assertTrue(b.controles["suma_saldo_final_ok"])

    def test_archivo_sin_encabezados_da_error_limpio(self):
        p = self.dir / "x.xlsx"
        libro(p, ["a", "b", "c"], [[1, 2, 3]], fila_enc=1, titulo=False)
        with self.assertRaises(BalanceError):
            leer_balance(str(p))
        self.assertEqual(main([str(p)]), 2)

    def test_un_archivo_que_no_se_puede_abrir_da_error_limpio_y_no_un_traceback(self):
        """Ausente, carpeta, vacío, dañado, un zip que no es un libro o binario: todos salen como BalanceError y el CLI responde 2 (el 1 es «un control pide revisión»)."""
        falso = self.dir / "falso.xlsx"
        falso.write_text("esto no es un excel", encoding="utf-8")
        vacio = self.dir / "vacio.xlsx"
        vacio.write_bytes(b"")
        carpeta = self.dir / "carpeta.xlsx"
        carpeta.mkdir()
        ajeno = self.dir / "ajeno.xlsx"
        with zipfile.ZipFile(ajeno, "w") as z:
            z.writestr("hola.txt", "soy un zip, no un libro de Excel")
        binario = self.dir / "binario.csv"
        binario.write_bytes(bytes(range(0x80, 0x100)) * 40)
        casos = {"xlsx ausente": self.dir / "no_existe.xlsx", "csv ausente": self.dir / "no_existe.csv", "carpeta": carpeta,
                 "texto con extension xlsx": falso, "vacio": vacio, "zip que no es un libro": ajeno, "csv binario": binario}
        for nombre, ruta in casos.items():
            with self.subTest(caso=nombre):
                with self.assertRaises(BalanceError):
                    leer_balance(str(ruta))
                salida = io.StringIO()
                with contextlib.redirect_stdout(salida):
                    codigo = main([str(ruta)])
                self.assertEqual(codigo, 2)
                self.assertIn("ERROR de lectura", salida.getvalue())

    def test_el_error_de_un_archivo_ausente_dice_cual_es(self):
        with self.assertRaises(BalanceError) as cm:
            leer_balance(str(self.dir / "Balance_Marzo.xlsx"))
        self.assertIn("Balance_Marzo.xlsx", str(cm.exception))

    def test_csv_en_ansi_de_windows_se_lee_igual_que_el_utf8(self):
        """Los ERP de Windows suelen exportar el CSV en cp1252 (la «ó» de Código sale como un solo byte, que no es UTF-8 válido)."""
        p = self.dir / "ansi.csv"
        with open(p, "w", newline="", encoding="cp1252") as fh:
            w = csv.writer(fh, delimiter=";")
            w.writerow(["Código cuenta contable", "Nombre cuenta contable", "Saldo final"])
            w.writerow(["110505", "Depreciación acumulada", "1.234.567,50"])
            w.writerow(["3105", "Capital", "-1.234.567,50"])
        b = leer_balance(str(p))
        self.assertAlmostEqual(b.saldo("1"), 1234567.5)
        self.assertTrue(b.controles["suma_saldo_final_ok"])

    # ---------------------------------------------------------------- balance ajustado (el bug del OK vacío)
    ENC_AJ = ["Nivel", "Transaccional", "Código cuenta contable", "Nombre Cuenta contable", "Identificación",
              "Sucursal", "Nombre tercero", "Saldo Inicial", "Movimiento Débito", "Movimiento Crédito",
              "Saldo final antes de ajustes", "Ajustes débito", "Ajustes crédito", "Saldo final ajustado",
              "Ajustes aplicados (id_origen)"]

    def _filas_aj(self, previo_cliente=50, ajustado_cliente=45):
        # Cliente: 50 antes de ajustes, ajuste crédito 5 -> 45. Gasto: 0 antes, ajuste débito 5 -> 5; todo cuadra a cero.
        return [
            ["Auxiliar", "Sí", "11050501", "Caja", "900", "", "EMPRESA", 0, 100, 0, 100, 0, 0, 100, None],
            ["Auxiliar", "Sí", "13050501", "Clientes", "800", "", "Cliente Uno", 0, 50, 0, previo_cliente, 0, 5, ajustado_cliente, "H-P5-01"],
            ["Auxiliar", "Sí", "31050501", "Capital", "900", "", "EMPRESA", 0, 0, 100, -100, 0, 0, -100, None],
            ["Auxiliar", "Sí", "41350501", "Ventas", "", "", "", 0, 0, 50, -50, 0, 0, -50, None],
            ["Auxiliar", "Sí", "51991001", "Gasto deterioro", "", "", "", 0, 0, 0, 0, 5, 0, 5, "H-P5-01"],
        ]

    def test_ajustado_control3_y_control4_se_evaluan_de_verdad(self):
        p = self.dir / "aj.xlsx"
        libro(p, self.ENC_AJ, self._filas_aj())
        b = leer_balance(str(p), usar_ajustado=True)
        self.assertEqual(b.campo_saldo, "saldo_final_ajustado")
        self.assertEqual(b.controles["c3_estado"], "OK")
        self.assertEqual(b.controles["c4_estado"], "OK")
        self.assertEqual(b.saldo("13"), 45)

    def test_ajustado_detecta_fila_que_no_concilia_con_los_ajustes(self):
        p = self.dir / "aj.xlsx"
        libro(p, self.ENC_AJ, self._filas_aj(previo_cliente=50, ajustado_cliente=47))  # 50 + 0 - 5 != 47
        b = leer_balance(str(p), usar_ajustado=True)
        self.assertEqual(b.controles["c4_estado"], "REVISAR")

    def test_ajustado_detecta_fila_que_no_concilia_con_el_movimiento(self):
        p = self.dir / "aj.xlsx"
        libro(p, self.ENC_AJ, self._filas_aj(previo_cliente=60, ajustado_cliente=55))  # 0 + 50 - 0 != 60
        b = leer_balance(str(p), usar_ajustado=True)
        self.assertEqual(b.controles["c3_estado"], "REVISAR")

    def test_solo_ajustado_sin_columna_previa_el_control3_es_na_no_ok(self):
        enc = ["Nivel", "Transaccional", "Código cuenta contable", "Nombre Cuenta contable", "Identificación",
               "Sucursal", "Nombre tercero", "Saldo Inicial", "Movimiento Débito", "Movimiento Crédito", "Saldo final ajustado"]
        filas = [["Auxiliar", "Sí", "11050501", "Caja", "", "", "", 0, 100, 0, 100],
                 ["Auxiliar", "Sí", "31050501", "Capital", "", "", "", 0, 0, 100, -100]]
        p = self.dir / "aj.xlsx"
        libro(p, enc, filas)
        b = leer_balance(str(p))
        self.assertEqual(b.controles["c3_estado"], "N/A")
        self.assertEqual(b.controles["c4_estado"], "N/A")

    # ---------------------------------------------------------------- materialidad
    def test_bases_de_materialidad_sobre_balance_minimo(self):
        enc = ["Código", "Nombre", "Saldo final"]
        filas = [["110505", "Caja", 1000], ["3105", "Capital", -400], ["413505", "Ventas", -1000],
                 ["4175", "Devoluciones", 100], ["510506", "Sueldos", 300], ["540505", "Renta", 50],
                 ["613535", "Costo", 250], ["240801", "IVA", -0], ["2205", "Proveedores", -550]]
        # Armar un balance que cuadre: activo 1000 + devoluciones 100 + sueldos 300 + renta 50 + costo 250 = 1700
        # pasivo+patrimonio+ingresos = 400 + 1000 + 550 = 1950 -> ajuste con una cuenta de 250 en el activo
        filas.append(["1305", "Clientes", 250])
        p = self.dir / "b.xlsx"
        libro(p, enc, filas, fila_enc=1, titulo=False)
        b = leer_balance(str(p))
        self.assertTrue(b.controles["suma_saldo_final_ok"])
        m = b.bases_materialidad()
        self.assertEqual(m["activo_total"], 1250)
        self.assertEqual(m["ingresos_ordinarios_netos"], 900)           # 1000 - 100 de devoluciones
        self.assertEqual(m["gasto_renta_grupo_54"], 50)
        self.assertEqual(m["resultado_antes_de_impuestos"], 900 - 550)  # ingresos 900 - (300 + 250)
        self.assertEqual(m["materialidad_5pct_resultado"], round(0.05 * 350))


if __name__ == "__main__":
    unittest.main()
