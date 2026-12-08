# -*- coding: utf-8 -*-
"""Pruebas de parametros_cierre.py: los parámetros que comparten los módulos (materialidad, corte, grupo NIIF...) con su fuente."""
import contextlib
import io
import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))

import parametros_cierre as PC

RAYA = chr(0x2014)
AHORA = "2026-03-01T10:00:00"


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="params_"))
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)
        self.carpeta = self.tmp / "900000001_alfa-sintetica"
        self.carpeta.mkdir()

    def reg(self, pares, fuente="PT-P1", **kw):
        return PC.registrar(self.carpeta, pares, fuente=fuente, ahora=AHORA, **kw)

    def cli(self, *args):
        salida, error = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(salida), contextlib.redirect_stderr(error):
            codigo = PC.main([str(a) for a in args])
        return codigo, salida.getvalue(), error.getvalue()


class TestRegistrar(Base):
    def test_registra_el_valor_con_su_fuente_el_modulo_y_la_fecha(self):
        self.reg({"materialidad": "123456789"}, fuente="PT-P1: 5 % del resultado antes de impuestos", modulo="P1")
        e = PC.leer(self.carpeta)["materialidad"]
        self.assertEqual(e["valor"], 123456789)
        self.assertEqual(e["fuente"], "PT-P1: 5 % del resultado antes de impuestos")
        self.assertEqual(e["modulo"], "P1")
        self.assertEqual(e["fecha"], AHORA)

    def test_un_valor_nuevo_reemplaza_al_anterior(self):
        self.reg({"materialidad": "100"})
        self.reg({"materialidad": "250"}, fuente="Decision del contador")
        e = PC.leer(self.carpeta)["materialidad"]
        self.assertEqual((e["valor"], e["fuente"]), (250, "Decision del contador"))

    def test_registrar_uno_no_borra_los_otros(self):
        self.reg({"materialidad": "100"})
        self.reg({"grupo_niif": "1"}, fuente="Ficha de la empresa")
        self.assertEqual(sorted(PC.leer(self.carpeta)), ["grupo_niif", "materialidad"])

    def test_la_fuente_es_obligatoria(self):
        for fuente in ("", "   ", None):
            with self.assertRaises(PC.ParametroError) as cm:
                self.reg({"materialidad": "100"}, fuente=fuente)
            self.assertIn("fuente", str(cm.exception).lower())
        self.assertFalse((self.carpeta / "parametros_cierre.json").exists())

    def test_un_nombre_desconocido_se_rechaza_y_dice_cuales_hay(self):
        with self.assertRaises(PC.ParametroError) as cm:
            self.reg({"materialidd": "100"})
        self.assertIn("materialidd", str(cm.exception))
        self.assertIn("materialidad", str(cm.exception))

    def test_si_uno_de_varios_es_invalido_no_se_escribe_ninguno(self):
        with self.assertRaises(PC.ParametroError):
            self.reg({"materialidad": "100", "grupo_niif": "7"})
        self.assertFalse((self.carpeta / "parametros_cierre.json").exists())

    def test_la_carpeta_inexistente_es_un_error_claro(self):
        with self.assertRaises(PC.ParametroError) as cm:
            PC.registrar(self.tmp / "no_existe", {"materialidad": "1"}, fuente="x", ahora=AHORA)
        self.assertIn("no_existe", str(cm.exception))

    def test_el_archivo_queda_como_json_valido_sin_raya_larga(self):
        self.reg({"base_materialidad": "resultado antes de impuestos " + RAYA + " positivo"})
        texto = (self.carpeta / "parametros_cierre.json").read_text(encoding="utf-8")
        self.assertNotIn(RAYA, texto)
        self.assertEqual(json.loads(texto)["parametros"]["base_materialidad"]["valor"], "resultado antes de impuestos - positivo")

    def test_quitar_borra_solo_lo_pedido_y_avisa_si_no_estaba(self):
        self.reg({"materialidad": "100", "grupo_niif": "2"})
        PC.quitar(self.carpeta, ["materialidad"])
        self.assertEqual(list(PC.leer(self.carpeta)), ["grupo_niif"])
        with self.assertRaises(PC.ParametroError) as cm:
            PC.quitar(self.carpeta, ["materialidad"])
        self.assertIn("materialidad", str(cm.exception))


class TestValidacion(Base):
    def malo(self, nombre, valor):
        with self.assertRaises(PC.ParametroError, msg=f"{nombre}={valor!r}") as cm:
            self.reg({nombre: valor})
        self.assertIn(nombre, str(cm.exception))

    def bueno(self, nombre, valor, esperado):
        self.reg({nombre: valor})
        self.assertEqual(PC.leer(self.carpeta)[nombre]["valor"], esperado, f"{nombre}={valor!r}")

    def test_la_materialidad_es_un_numero_positivo_sin_formato(self):
        for v in ("0", "-5", "abc", "", "1e3", "1.234.567", "12,5", "$100"):
            self.malo("materialidad", v)
        self.bueno("materialidad", "1500000", 1500000)
        self.bueno("materialidad", "1500000.5", 1500000.5)

    def test_las_fechas_se_aceptan_en_iso_o_dia_mes_anio_y_se_guardan_en_iso(self):
        self.bueno("corte", "2026-12-31", "2026-12-31")
        self.bueno("corte", "31/12/2026", "2026-12-31")
        self.bueno("inicio_cierre", "5/1/2027", "2027-01-05")
        for v in ("2026-02-30", "31/02/2026", "2026/12/31", "diciembre", "2026-13-01", ""):
            self.malo("corte", v)

    def test_el_grupo_niif_es_1_2_o_3(self):
        for v in ("0", "4", "dos", ""):
            self.malo("grupo_niif", v)
        self.bueno("grupo_niif", "3", "3")

    def test_la_tarifa_de_renta_es_una_fraccion_o_un_porcentaje(self):
        for v in ("0", "1.5", "-0.1", "35 por ciento", "150%"):
            self.malo("tarifa_renta", v)
        self.bueno("tarifa_renta", "0.35", 0.35)
        self.bueno("tarifa_renta", "35%", 0.35)
        self.bueno("tarifa_renta", "1", 1.0)

    def test_uvt_redondeo_y_semanas(self):
        for nombre, v in (("uvt", "0"), ("uvt", "x"), ("redondeo", "0"), ("redondeo", "1.5"), ("semanas_cierre", "0"), ("semanas_cierre", "13"),
                          ("semanas_cierre", "2.5")):
            self.malo(nombre, v)
        self.bueno("uvt", "49799", 49799)
        self.bueno("redondeo", "1000", 1000)
        self.bueno("semanas_cierre", "4", 4)

    def test_el_texto_de_la_base_no_puede_ir_vacio(self):
        self.malo("base_materialidad", "   ")
        self.bueno("base_materialidad", " ingresos ", "ingresos")


class TestVigentes(Base):
    def test_sin_nada_registrado_trae_los_defectos_del_metodo_y_lo_demas_pendiente(self):
        v = PC.vigentes(self.carpeta, anio_probable=2026)
        self.assertEqual((v["grupo_niif"]["valor"], v["redondeo"]["valor"], v["corte"]["valor"]), ("2", 1000, "2026-12-31"))
        for nombre in ("grupo_niif", "redondeo", "corte"):
            self.assertTrue(v[nombre]["fuente"].startswith("DEFECTO DEL MÉTODO"), v[nombre]["fuente"])
            self.assertFalse(v[nombre]["registrado"])
        for nombre in ("materialidad", "uvt", "tarifa_renta", "inicio_cierre", "semanas_cierre", "base_materialidad"):
            self.assertIsNone(v[nombre]["valor"])
            self.assertEqual(v[nombre]["fuente"], "PENDIENTE")

    def test_sin_anio_el_corte_queda_pendiente(self):
        v = PC.vigentes(self.carpeta)
        self.assertIsNone(v["corte"]["valor"])
        self.assertEqual(v["corte"]["fuente"], "PENDIENTE")

    def test_lo_registrado_manda_sobre_el_defecto(self):
        self.reg({"corte": "30/11/2026", "grupo_niif": "1"}, fuente="Ficha de la empresa", modulo="REC")
        v = PC.vigentes(self.carpeta, anio_probable=2026)
        self.assertEqual((v["corte"]["valor"], v["corte"]["fuente"], v["corte"]["registrado"]), ("2026-11-30", "Ficha de la empresa", True))
        self.assertEqual(v["grupo_niif"]["valor"], "1")

    def test_trae_todos_los_nombres_del_catalogo_con_su_descripcion(self):
        v = PC.vigentes(self.carpeta)
        self.assertEqual(sorted(v), sorted(PC.CATALOGO))
        self.assertTrue(all(e["descripcion"] for e in v.values()))

    def test_la_uvt_y_la_tarifa_pendientes_se_marcan_por_verificar_en_su_descripcion(self):
        v = PC.vigentes(self.carpeta)
        self.assertIn("[POR VERIFICAR]", v["uvt"]["descripcion"])
        self.assertIn("[POR VERIFICAR]", v["tarifa_renta"]["descripcion"])


class TestArchivoDanado(Base):
    def test_un_archivo_que_no_es_json_es_un_error_claro(self):
        (self.carpeta / "parametros_cierre.json").write_text("{no es json", encoding="utf-8")
        for f in (lambda: PC.leer(self.carpeta), lambda: self.reg({"materialidad": "1"}), lambda: PC.vigentes(self.carpeta)):
            with self.assertRaises(PC.ParametroError) as cm:
                f()
            self.assertIn("parametros_cierre.json", str(cm.exception))

    def test_una_estructura_inesperada_no_se_pisa(self):
        (self.carpeta / "parametros_cierre.json").write_text('{"otra_cosa": 1}', encoding="utf-8")
        with self.assertRaises(PC.ParametroError):
            self.reg({"materialidad": "1"})
        self.assertEqual((self.carpeta / "parametros_cierre.json").read_text(encoding="utf-8"), '{"otra_cosa": 1}')


class TestCli(Base):
    def test_set_registra_varios_con_una_sola_fuente(self):
        codigo, salida, error = self.cli(self.carpeta, "--set", "materialidad=1500000", "--set", "grupo_niif=2", "--fuente", "PT-P1", "--modulo", "P1")
        self.assertEqual((codigo, error), (0, ""))
        self.assertIn("materialidad", salida)
        self.assertEqual(sorted(PC.leer(self.carpeta)), ["grupo_niif", "materialidad"])

    def test_set_sin_fuente_es_error_y_no_escribe(self):
        codigo, _, error = self.cli(self.carpeta, "--set", "materialidad=1500000")
        self.assertEqual(codigo, 2)
        self.assertIn("fuente", error.lower())
        self.assertFalse((self.carpeta / "parametros_cierre.json").exists())

    def test_set_sin_igual_es_error(self):
        codigo, _, error = self.cli(self.carpeta, "--set", "materialidad", "--fuente", "x")
        self.assertEqual(codigo, 2)
        self.assertIn("nombre=valor", error)

    def test_mostrar_lista_cada_parametro_con_valor_y_fuente(self):
        self.reg({"materialidad": "1500000"}, fuente="PT-P1")
        codigo, salida, _ = self.cli(self.carpeta, "--mostrar", "--anio", "2026")
        self.assertEqual(codigo, 0)
        self.assertIn("materialidad", salida)
        self.assertIn("1500000", salida)
        self.assertIn("PT-P1", salida)
        self.assertIn("PENDIENTE", salida)
        self.assertNotIn(RAYA, salida)

    def test_mostrar_en_json(self):
        self.reg({"materialidad": "1500000"}, fuente="PT-P1")
        codigo, salida, _ = self.cli(self.carpeta, "--mostrar", "--json")
        d = json.loads(salida)
        self.assertEqual(d["materialidad"]["valor"], 1500000)
        self.assertTrue(d["materialidad"]["registrado"])

    def test_quitar_por_linea_de_comandos(self):
        self.reg({"materialidad": "1500000"})
        codigo, _, _ = self.cli(self.carpeta, "--quitar", "materialidad")
        self.assertEqual(codigo, 0)
        self.assertEqual(PC.leer(self.carpeta), {})

    def test_sin_accion_es_error_de_uso(self):
        codigo, _, error = self.cli(self.carpeta)
        self.assertEqual(codigo, 2)
        self.assertIn("--set", error)

    def test_el_error_de_validacion_sale_con_2_y_sin_traceback(self):
        codigo, _, error = self.cli(self.carpeta, "--set", "grupo_niif=9", "--fuente", "x")
        self.assertEqual(codigo, 2)
        self.assertIn("grupo_niif", error)
        self.assertNotIn("Traceback", error)


if __name__ == "__main__":
    unittest.main(verbosity=2)
