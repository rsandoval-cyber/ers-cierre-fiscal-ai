# -*- coding: utf-8 -*-
"""Pruebas de insumos_modulo.py: qué archivos de la empresa usa cada módulo y qué le falta. Datos sintéticos inventados."""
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

import insumos_modulo as I

RAYA = chr(0x2014)


class Base(unittest.TestCase):
    """Una carpeta cargada (base), su _Cierre_Salidas con la recepción y la carpeta de una empresa, todo inventado."""

    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="insumos_"))
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)
        self.base = self.tmp / "carga"
        self.salidas = self.base / "_Cierre_Salidas"
        (self.salidas / "_recepcion").mkdir(parents=True)
        self.carpeta = self.salidas / "900000001_alfa-sintetica"
        self.carpeta.mkdir()
        self.archivos = []
        self.contador = 0

    def agregar(self, nombre, tipos, empresa="900000001", confianza="alta", anio=2026, periodo=None, periodos_datos=(), crear=True,
                ruta_abs=None, bytes_=100):
        self.contador += 1
        ruta = self.base / nombre
        if crear:
            ruta.parent.mkdir(parents=True, exist_ok=True)
            ruta.write_bytes(b"x" * bytes_)
        self.archivos.append({"id": f"F{self.contador:03d}", "nombre": ruta.name, "ruta_rel": nombre,
                              "ruta_abs": str(ruta) if ruta_abs is None else ruta_abs, "ext": ruta.suffix, "bytes": bytes_,
                              "tipo": tipos[0], "tipos": list(tipos), "confianza": confianza, "anio": anio, "periodo": periodo,
                              "periodos_datos": list(periodos_datos), "empresa_nit": empresa})
        return ruta

    def cerrar(self, empresa_id="900000001", nit="900000001", carpeta_inv=None, modulos=None, anio_probable=2026):
        inv = {"carpeta": str(self.base) if carpeta_inv is None else carpeta_inv, "archivos": self.archivos,
               "empresas": [{"id": empresa_id, "nit": nit, "anio_probable": anio_probable}]}
        (self.salidas / "_recepcion" / "inventario.json").write_text(json.dumps(inv, ensure_ascii=False), encoding="utf-8")
        estado = {"empresa": {"id": empresa_id, "nit": nit, "razon_social": "ALFA SINTETICA S.A.S.", "slug": self.carpeta.name, "dv": "2"},
                  "actualizado": "2026-01-01T00:00:00", "modulos": modulos or {}}
        (self.carpeta / "estado.json").write_text(json.dumps(estado, ensure_ascii=False), encoding="utf-8")

    def correr(self, modulo, **kw):
        self.cerrar(**kw)
        return I.insumos(self.carpeta, modulo)

    def cli(self, *args):
        salida, error = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(salida), contextlib.redirect_stderr(error):
            codigo = I.main([str(a) for a in args])
        return codigo, salida.getvalue(), error.getvalue()


class TestGrupos(Base):
    def test_un_insumo_unico_presente_queda_listo_con_su_ruta(self):
        ruta = self.agregar("Balance.xlsx", ["balance_prueba_terceros"])
        r = self.correr("P2")
        self.assertEqual(r["modulo"], "P2")
        self.assertTrue(r["puede_correr"])
        self.assertTrue(r["completo"])
        grupo = r["requeridos"][0]
        self.assertEqual(grupo["alternativas"], ["balance_prueba_terceros"])
        self.assertEqual(grupo["estado"], "LISTO")
        self.assertEqual(grupo["archivos"][0]["ruta_abs"], str(ruta))
        self.assertEqual(grupo["archivos"][0]["id"], "F001")
        self.assertEqual(grupo["archivos"][0]["origen"], "recibido")

    def test_si_falta_un_minimo_el_modulo_no_puede_correr(self):
        self.agregar("Balance.xlsx", ["balance_prueba_terceros"])
        r = self.correr("P5")
        self.assertFalse(r["puede_correr"])
        self.assertFalse(r["completo"])
        self.assertEqual(r["faltan_minimos"], ["cartera_edades"])

    def test_con_los_minimos_corre_aunque_falte_un_requerido_y_lo_dice(self):
        self.agregar("Balance.xlsx", ["balance_prueba_terceros"])
        self.agregar("Cartera.xlsx", ["cartera_edades"])
        r = self.correr("P5")
        self.assertTrue(r["puede_correr"])
        self.assertFalse(r["completo"])
        self.assertEqual(r["faltan_requeridos"], ["politica_cxc_deterioro | manual_politicas"])
        politica = next(g for g in r["requeridos"] if "manual_politicas" in g["alternativas"])
        self.assertEqual(politica["estado"], "FALTA")
        self.assertEqual(politica["archivos"], [])

    def test_un_grupo_de_alternativas_se_satisface_con_cualquiera_y_dice_cual(self):
        self.agregar("Balance.xlsx", ["balance_prueba_terceros"])
        self.agregar("Cartera.xlsx", ["cartera_edades"])
        self.agregar("Manual.docx", ["manual_politicas", "politica_cxc_deterioro"])
        r = self.correr("P5")
        self.assertTrue(r["completo"])
        politica = next(g for g in r["requeridos"] if "manual_politicas" in g["alternativas"])
        self.assertEqual(politica["estado"], "LISTO")
        self.assertEqual(politica["archivos"][0]["nombre"], "Manual.docx")
        self.assertEqual(politica["archivos"][0]["cubre"], ["politica_cxc_deterioro", "manual_politicas"])

    def test_los_opcionales_se_listan_aparte_y_no_cuentan_como_faltantes(self):
        self.agregar("Cartera.xlsx", ["cartera_edades"])
        self.agregar("Proveedores.xlsx", ["cxp_proveedores"])
        r = self.correr("P4")
        self.assertTrue(r["puede_correr"])
        por_tipo = {o["tipo"]: o for o in r["opcionales"]}
        self.assertEqual(por_tipo["cxp_proveedores"]["archivos"][0]["nombre"], "Proveedores.xlsx")
        self.assertEqual(por_tipo["respuestas_circularizacion"]["archivos"], [])
        self.assertEqual(r["faltan_requeridos"], [])

    def test_un_modulo_sin_insumos_como_la_revision_independiente_siempre_puede_correr(self):
        r = self.correr("REV")
        self.assertTrue(r["puede_correr"])
        self.assertTrue(r["completo"])
        self.assertEqual(r["requeridos"], [])


class TestSeleccion(Base):
    def test_solo_cuenta_lo_que_pertenece_a_la_empresa(self):
        self.agregar("Balance_otra.xlsx", ["balance_prueba_terceros"], empresa="900000002")
        r = self.correr("P2")
        self.assertFalse(r["puede_correr"])
        self.assertEqual(r["requeridos"][0]["archivos"], [])

    def test_una_empresa_sin_nit_se_reconoce_por_el_id_de_la_recepcion(self):
        self.agregar("Balance.xlsx", ["balance_prueba_terceros"], empresa="SIN-NIT-1")
        r = self.correr("P2", empresa_id="SIN-NIT-1", nit=None)
        self.assertTrue(r["puede_correr"])

    def test_varios_archivos_del_mismo_insumo_van_por_confianza_y_se_avisa(self):
        self.agregar("Balance_dudoso.xlsx", ["balance_prueba_terceros"], confianza="baja")
        self.agregar("Balance_bueno.xlsx", ["balance_prueba_terceros"], confianza="alta")
        r = self.correr("P2")
        nombres = [a["nombre"] for a in r["requeridos"][0]["archivos"]]
        self.assertEqual(nombres, ["Balance_bueno.xlsx", "Balance_dudoso.xlsx"])
        self.assertTrue(any("2" in a and "balance_prueba_terceros" in a for a in r["avisos"]), r["avisos"])

    def test_a_igual_confianza_gana_el_anio_mas_reciente_y_luego_el_mas_grande(self):
        self.agregar("Balance_2025.xlsx", ["balance_prueba_terceros"], anio=2025, bytes_=900)
        self.agregar("Balance_2026_chico.xlsx", ["balance_prueba_terceros"], anio=2026, bytes_=10)
        self.agregar("Balance_2026_grande.xlsx", ["balance_prueba_terceros"], anio=2026, bytes_=500)
        r = self.correr("P2")
        nombres = [a["nombre"] for a in r["requeridos"][0]["archivos"]]
        self.assertEqual(nombres, ["Balance_2026_grande.xlsx", "Balance_2026_chico.xlsx", "Balance_2025.xlsx"])

    def test_un_insumo_que_admite_muchos_archivos_no_genera_aviso(self):
        self.agregar("Libro_ene.xlsx", ["libro_bancos"], periodo="2026-01")
        self.agregar("Libro_feb.xlsx", ["libro_bancos"], periodo="2026-02")
        r = self.correr("BANCOS")
        self.assertEqual(r["avisos"], [])

    def test_un_archivo_que_ya_no_existe_no_cuenta_y_se_avisa(self):
        self.agregar("Balance.xlsx", ["balance_prueba_terceros"], crear=False)
        r = self.correr("P2")
        self.assertFalse(r["puede_correr"])
        self.assertEqual(r["requeridos"][0]["estado"], "FALTA")
        self.assertTrue(any("Balance.xlsx" in a and "recepcion" in a.lower().replace("ó", "o") for a in r["avisos"]), r["avisos"])

    def test_si_cambio_la_ruta_absoluta_lo_busca_por_la_ruta_relativa_desde_la_carpeta_cargada(self):
        self.agregar("sub/Balance.xlsx", ["balance_prueba_terceros"], ruta_abs="Z:/otra_maquina/sub/Balance.xlsx")
        r = self.correr("P2", carpeta_inv="Z:/otra_maquina")
        self.assertTrue(r["puede_correr"])
        self.assertEqual(r["requeridos"][0]["archivos"][0]["ruta_abs"], str((self.base / "sub" / "Balance.xlsx").resolve()))

    def test_trae_periodo_y_periodos_en_los_datos_de_cada_archivo(self):
        self.agregar("FE_emitidos.xlsx", ["fe_emitidos"], periodos_datos=["2026-01", "2026-02"])
        r = self.correr("P12")
        archivo = r["minimos"][0]["archivos"][0]
        self.assertEqual(archivo["periodos_datos"], ["2026-01", "2026-02"])
        self.assertIn("periodo", archivo)


class TestGenerados(Base):
    def test_la_matriz_consolidada_se_busca_en_la_carpeta_de_la_empresa(self):
        self.agregar("Balance.xlsx", ["balance_prueba_terceros"])
        r = self.correr("P9")
        matriz = next(g for g in r["minimos"] if g["alternativas"] == ["matriz_hallazgos"])
        self.assertEqual(matriz["estado"], "FALTA")
        self.assertIn("consolidar_matriz.py", matriz["como_generarlo"])
        self.assertFalse(r["puede_correr"])
        ruta = self.carpeta / "Matriz_Hallazgos_Consolidada_ALFA.xlsx"
        ruta.write_bytes(b"x")
        r = I.insumos(self.carpeta, "P9")
        matriz = next(g for g in r["minimos"] if g["alternativas"] == ["matriz_hallazgos"])
        self.assertEqual(matriz["estado"], "LISTO")
        self.assertEqual(matriz["archivos"][0]["ruta_abs"], str(ruta))
        self.assertEqual(matriz["archivos"][0]["origen"], "generado")
        self.assertTrue(r["puede_correr"])

    def test_el_balance_ajustado_preliminar_complementa_al_que_envie_la_empresa(self):
        self.agregar("Balance.xlsx", ["balance_prueba_terceros"])
        ajustado = self.carpeta / "Balance_Ajustado_PRELIMINAR_ALFA.xlsx"
        ajustado.write_bytes(b"x")
        r = self.correr("M9")
        grupo = next(g for g in r["minimos"] if "balance_ajustado" in g["alternativas"])
        self.assertEqual(grupo["estado"], "LISTO")
        origenes = [(a["origen"], a["tipo"]) for a in grupo["archivos"]]
        self.assertEqual(origenes, [("generado", "balance_ajustado"), ("recibido", "balance_prueba_terceros")])

    def test_el_ajustado_que_envia_la_empresa_va_antes_que_el_preliminar(self):
        self.agregar("Balance_ajustado_firmado.xlsx", ["balance_ajustado"])
        (self.carpeta / "Balance_Ajustado_PRELIMINAR_ALFA.xlsx").write_bytes(b"x")
        r = self.correr("M9")
        grupo = next(g for g in r["minimos"] if "balance_ajustado" in g["alternativas"])
        self.assertEqual([a["origen"] for a in grupo["archivos"]], ["recibido", "generado"])

    def test_un_papel_ajeno_en_la_carpeta_no_se_toma_por_la_matriz(self):
        (self.carpeta / "Matriz_Hallazgos_Consolidada_ALFA.txt").write_text("x", encoding="utf-8")
        (self.carpeta / "PT-P2_Depuracion_Saldos_ALFA.xlsx").write_bytes(b"x")
        r = self.correr("P9")
        matriz = next(g for g in r["minimos"] if g["alternativas"] == ["matriz_hallazgos"])
        self.assertEqual(matriz["estado"], "FALTA")


class TestPeriodos(Base):
    def test_bancos_agrupa_libro_y_extracto_por_mes_y_marca_los_incompletos(self):
        self.agregar("Libro_ene.xlsx", ["libro_bancos"], periodo="2026-01")
        self.agregar("Extracto_ene.xlsx", ["extracto_bancario"], periodo="2026-01")
        self.agregar("Libro_feb.xlsx", ["libro_bancos"], periodo="2026-02")
        self.agregar("Libro_sin_mes.xlsx", ["libro_bancos"], periodo=None)
        r = self.correr("BANCOS")
        por_mes = {p["periodo"]: p for p in r["periodos"]}
        self.assertEqual(sorted(por_mes), ["2026-01", "2026-02"])
        self.assertTrue(por_mes["2026-01"]["completo"])
        self.assertEqual([a["nombre"] for a in por_mes["2026-01"]["libros"]], ["Libro_ene.xlsx"])
        self.assertEqual([a["nombre"] for a in por_mes["2026-01"]["extractos"]], ["Extracto_ene.xlsx"])
        self.assertFalse(por_mes["2026-02"]["completo"])
        self.assertEqual([a["nombre"] for a in r["sin_periodo"]], ["Libro_sin_mes.xlsx"])

    def test_los_demas_modulos_no_traen_periodos(self):
        self.agregar("Balance.xlsx", ["balance_prueba_terceros"])
        self.assertNotIn("periodos", self.correr("P2"))


class TestPrevios(Base):
    def test_los_papeles_de_los_modulos_previos_vienen_con_su_ruta_y_si_existen(self):
        papel = self.carpeta / "PT-P1_Planeacion_Cierre_ALFA.xlsx"
        papel.write_bytes(b"x")
        self.agregar("Balance.xlsx", ["balance_prueba_terceros"])
        modulos = {"P1": {"estado": "COMPLETADO", "insumos": "LISTO", "entregables": [papel.name, "Memorando_Planeacion_ALFA.docx"]}}
        r = self.correr("P2", modulos=modulos)
        previo = next(p for p in r["previos"] if p["modulo"] == "P1")
        self.assertEqual((previo["relacion"], previo["estado"]), ("depende", "COMPLETADO"))
        por_nombre = {e["nombre"]: e for e in previo["entregables"]}
        self.assertEqual(por_nombre[papel.name]["ruta_abs"], str(papel.resolve()))
        self.assertTrue(por_nombre[papel.name]["existe"])
        self.assertFalse(por_nombre["Memorando_Planeacion_ALFA.docx"]["existe"])

    def test_los_que_se_usan_si_existen_se_marcan_asi_y_los_pendientes_no_traen_papeles(self):
        r = self.correr("P4")
        relaciones = {p["modulo"]: (p["relacion"], p["estado"]) for p in r["previos"]}
        self.assertEqual(relaciones, {"P1": ("depende", "PENDIENTE"), "P2": ("usa_si_existe", "PENDIENTE"),
                                      "P3": ("usa_si_existe", "PENDIENTE"), "P5": ("usa_si_existe", "PENDIENTE")})
        self.assertTrue(all(p["entregables"] == [] for p in r["previos"]))

    def test_un_modulo_sin_dependencias_no_trae_previos(self):
        self.assertEqual(self.correr("BANCOS")["previos"], [])


class TestParametros(Base):
    def test_trae_los_parametros_con_su_fuente_y_los_defectos_del_metodo(self):
        import parametros_cierre as PC
        self.agregar("Balance.xlsx", ["balance_prueba_terceros"])
        self.cerrar()
        PC.registrar(self.carpeta, {"materialidad": "123456789"}, fuente="PT-P1", modulo="P1")
        p = I.insumos(self.carpeta, "P2")["parametros"]
        self.assertEqual((p["materialidad"]["valor"], p["materialidad"]["fuente"]), (123456789, "PT-P1"))
        self.assertEqual(p["corte"]["valor"], "2026-12-31")
        self.assertTrue(p["corte"]["fuente"].startswith("DEFECTO DEL MÉTODO"))
        self.assertEqual(p["uvt"]["fuente"], "PENDIENTE")

    def test_sin_anio_probable_el_corte_queda_pendiente(self):
        r = self.correr("P2", anio_probable=None)
        self.assertIsNone(r["parametros"]["corte"]["valor"])

    def test_un_archivo_de_parametros_danado_es_error_claro(self):
        self.cerrar()
        (self.carpeta / "parametros_cierre.json").write_text("{no es json", encoding="utf-8")
        codigo, _, error = self.cli(self.carpeta, "--modulo", "P2")
        self.assertEqual(codigo, 2)
        self.assertIn("parametros_cierre.json", error)


class TestCli(Base):
    def test_texto_legible_con_el_veredicto_y_las_rutas(self):
        ruta = self.agregar("Balance.xlsx", ["balance_prueba_terceros"])
        self.cerrar()
        codigo, salida, _ = self.cli(self.carpeta, "--modulo", "P2")
        self.assertEqual(codigo, 0)
        self.assertIn("P2", salida)
        self.assertIn("LISTO", salida)
        self.assertIn(str(ruta), salida)
        self.assertIn("Puede correr: SI", salida.replace("Í", "I"))
        self.assertNotIn(RAYA, salida)

    def test_sale_con_1_si_no_puede_correr_pero_igual_dice_que_falta(self):
        self.agregar("Balance.xlsx", ["balance_prueba_terceros"])
        self.cerrar()
        codigo, salida, _ = self.cli(self.carpeta, "--modulo", "P5")
        self.assertEqual(codigo, 1)
        self.assertIn("cartera_edades", salida)
        self.assertIn("NO", salida)

    def test_json_valido_con_las_llaves_del_contrato(self):
        self.agregar("Balance.xlsx", ["balance_prueba_terceros"])
        self.cerrar()
        codigo, salida, _ = self.cli(self.carpeta, "--modulo", "P2", "--json")
        d = json.loads(salida)
        for llave in ("modulo", "nombre", "empresa", "puede_correr", "completo", "requeridos", "minimos", "opcionales",
                      "faltan_requeridos", "faltan_minimos", "avisos"):
            self.assertIn(llave, d)
        self.assertEqual(d["empresa"]["nit"], "900000001")
        self.assertNotIn(RAYA, salida)

    def test_modulo_desconocido_es_error_de_uso(self):
        self.cerrar()
        codigo, salida, error = self.cli(self.carpeta, "--modulo", "P99")
        self.assertEqual(codigo, 2)
        self.assertIn("P99", error)

    def test_sin_recepcion_dice_que_hay_que_correrla(self):
        codigo, _, error = self.cli(self.carpeta, "--modulo", "P2")
        self.assertEqual(codigo, 2)
        self.assertIn("recepcion", error.lower().replace("ó", "o"))

    def test_sin_inventario_dice_que_hay_que_correr_la_recepcion(self):
        self.cerrar()
        (self.salidas / "_recepcion" / "inventario.json").unlink()
        codigo, _, error = self.cli(self.carpeta, "--modulo", "P2")
        self.assertEqual(codigo, 2)
        self.assertIn("inventario", error.lower())

    def test_inventario_danado_es_error_claro_y_no_un_traceback(self):
        self.cerrar()
        (self.salidas / "_recepcion" / "inventario.json").write_text("{no es json", encoding="utf-8")
        codigo, _, error = self.cli(self.carpeta, "--modulo", "P2")
        self.assertEqual(codigo, 2)
        self.assertIn("inventario", error.lower())
        self.assertNotIn("Traceback", error)

    def test_el_modulo_es_obligatorio(self):
        self.cerrar()
        with self.assertRaises(SystemExit) as cm, contextlib.redirect_stderr(io.StringIO()):
            I.main([str(self.carpeta)])
        self.assertEqual(cm.exception.code, 2)


if __name__ == "__main__":
    unittest.main(verbosity=2)
