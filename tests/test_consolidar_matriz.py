# -*- coding: utf-8 -*-
"""Pruebas de consolidar_matriz.py. Los papeles de prueba se generan con plantillas.py (datos inventados)."""
import contextlib
import hashlib
import io
import json
import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))

import openpyxl

import consolidar_matriz as C
import plantillas as P

EMPRESA = {"nit": "900000001", "dv": "2", "razon_social": "ALFA SINTETICA S.A.S."}
ASIENTO = {"debito": "22050101 Proveedores", "credito": "13300501 Anticipos a proveedores (cuenta por crear)", "valor": 150000}


def hallazgo(descripcion="Saldo contrario", valor=150000, asientos=True, tercero="Proveedor Uno"):
    return dict(cuenta="22050101 Proveedores", tercero=tercero, descripcion=descripcion, valor=valor,
                norma="NIIF para las Pymes, Sección 11", responsable="Contador", asientos=[dict(ASIENTO, valor=valor)] if asientos else None)


def papel(carpeta, modulo, hallazgos, empresa=EMPRESA, nombre=None, primer_id=None):
    extra = {} if primer_id is None else {"primer_id": primer_id}
    pt = P.PapelTrabajo(modulo, empresa, "2026-12-31", materialidad=100000, **extra)
    pt.lectura(archivos=[("Insumo", "x")], parametros=[("Materialidad", 100000, "DOCUMENTO: PT-P1")])
    for hoja in pt.m["hojas_minimas"]:
        if hoja not in ("Lectura", pt.m["hoja_hallazgos"], "Ajustes_propuestos", "Control"):
            pt.hoja(hoja, ["dato", "valor"], [["x", 1]])
    for h in hallazgos:
        pt.hallazgo(**h)
    pt.control("Cuadre", esperado=0, obtenido=0)
    ruta = Path(carpeta) / (nombre or P.nombre_entregable(modulo, "excel", empresa))
    pt.guardar(ruta)
    return ruta


def papel_iva(carpeta, periodo, hallazgos, primer_id=None, empresa=EMPRESA):
    """Papel del IVA (P12) de un período: el nombre lleva el sufijo AAAAPNN."""
    nombre = P.con_sufijo(P.nombre_entregable("P12", "excel", empresa), periodo)
    return papel(carpeta, "P12", hallazgos, empresa=empresa, nombre=nombre, primer_id=primer_id)


def con_fecha(ruta, segundos):
    """Fija la fecha de modificación del archivo (para saber cuál es el más reciente sin depender del reloj)."""
    os.utime(ruta, (segundos, segundos))
    return ruta


def hash_de(ruta):
    return hashlib.sha1(Path(ruta).read_bytes()).hexdigest()


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="cons_"))
        self.emp = self.tmp / "900000001_alfa-sintetica"
        self.emp.mkdir()
        self.p2 = papel(self.emp, "P2", [hallazgo(), hallazgo("Saldo antiguo sin movimiento", 2000, asientos=False, tercero="Cliente Uno")])
        self.p5 = papel(self.emp, "P5", [hallazgo("Deterioro de cartera", 80000, tercero="Cliente Dos")])

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def tocar(self, ruta, hoja, celda, valor):
        wb = openpyxl.load_workbook(ruta)
        wb[hoja][celda] = valor
        wb.save(ruta)

    def codigos(self, res, nivel=None):
        return [p["codigo"] for p in res["problemas"] if nivel is None or p["nivel"] == nivel]


class TestCorte(Base):
    """El corte de la matriz sale de los papeles; un papel que no lo conoce no aporta corte y no lo estropea."""

    def corte_de_matriz(self, res):
        ruta = self.tmp / "matriz.xlsx"
        C.escribir_matriz(res, ruta)
        return str(openpyxl.load_workbook(ruta)["Matriz_hallazgos"]["A3"].value)

    def test_un_papel_con_corte_no_disponible_no_aporta_corte(self):
        self.tocar(self.p5, "Hallazgos", "A3", "Corte: [NO DISPONIBLE]")
        res = C.consolidar(self.emp)
        self.assertEqual(res["corte"], "2026-12-31")
        self.assertEqual(self.codigos(res), [])

    def test_si_todos_los_papeles_dicen_no_disponible_el_corte_queda_pendiente(self):
        for ruta in (self.p2, self.p5):
            self.tocar(ruta, "Hallazgos", "A3", "Corte: [NO DISPONIBLE] · Periodo: 2026")
        res = C.consolidar(self.emp)
        self.assertIsNone(res["corte"])
        self.assertEqual(self.corte_de_matriz(res), "Corte: [NO DISPONIBLE]")

    def test_el_corte_mayoritario_gana_y_las_marcas_no_cuentan_como_votos(self):
        p9 = papel(self.emp, "P3", [hallazgo("Gasto atípico", 5000, asientos=False)])
        self.tocar(self.p2, "Hallazgos", "A3", "Corte: [NO DISPONIBLE]")
        self.tocar(self.p5, "Hallazgos", "A3", "Corte: [NO DISPONIBLE]")
        self.tocar(p9, "Hallazgos", "A3", "Corte: 2025-12-31")
        self.assertEqual(C.consolidar(self.emp)["corte"], "2025-12-31")

    def test_un_corte_normal_sigue_leyendose_completo(self):
        self.assertEqual(C.consolidar(self.emp)["corte"], "2026-12-31")


class TestLectura(Base):
    def test_junta_hallazgos_y_asientos_de_varios_papeles_en_orden_de_modulo(self):
        res = C.consolidar(self.emp)
        self.assertEqual([h["id_hallazgo"] for h in res["hallazgos"]], ["H-P2-01", "H-P2-02", "H-P5-01"])
        self.assertEqual([a["id_hallazgo"] for a in res["asientos"]], ["H-P2-01", "H-P5-01"])
        self.assertEqual([h["_modulo"] for h in res["hallazgos"]], ["P2", "P2", "P5"])
        self.assertEqual(res["hallazgos"][0]["valor"], 150000)
        self.assertEqual(res["asientos"][0]["Débito"], "22050101 Proveedores")
        self.assertEqual(self.codigos(res), [])

    def test_resumen_por_modulo_incluye_los_que_no_tienen_papel(self):
        res = C.consolidar(self.emp)
        m = res["modulos"]
        self.assertEqual((m["P2"]["archivo"], m["P2"]["hallazgos"], m["P2"]["propuestos"], m["P2"]["presuntas"]), (self.p2.name, 2, 1, 1))
        self.assertIsNone(m["P3"]["archivo"])
        self.assertEqual(m["P3"]["hallazgos"], 0)
        self.assertNotIn("P9", m)       # P9 consume la matriz, no entra en ella
        self.assertNotIn("BANCOS", m)   # sin hallazgos en el método

    def test_empresa_sale_de_los_papeles_o_del_estado(self):
        self.assertEqual(C.consolidar(self.emp)["empresa"], {"nit": "900000001", "dv": "2", "razon_social": "ALFA SINTETICA S.A.S."})
        (self.emp / "estado.json").write_text(json.dumps({"empresa": {"nit": "900000001", "dv": "2", "razon_social": "ALFA DEL ESTADO"}, "modulos": {}}), encoding="utf-8")
        self.assertEqual(C.consolidar(self.emp)["empresa"]["razon_social"], "ALFA DEL ESTADO")

    def test_no_modifica_los_papeles_de_origen(self):
        antes = (hash_de(self.p2), hash_de(self.p5))
        res = C.consolidar(self.emp)
        C.escribir_matriz(res, self.emp / "Matriz.xlsx")
        self.assertEqual((hash_de(self.p2), hash_de(self.p5)), antes)

    def test_p9_solo_entra_si_se_pide(self):
        papel(self.emp, "P9", [hallazgo("Hecho posterior", 5000, tercero="X")])
        self.assertNotIn("P9", C.consolidar(self.emp)["modulos"])
        res = C.consolidar(self.emp, incluir_p9=True)
        self.assertEqual(res["modulos"]["P9"]["hallazgos"], 1)

    def test_dos_versiones_del_mismo_papel_se_avisan_y_se_usa_la_mas_reciente(self):
        import os
        vieja = papel(self.emp, "P5", [hallazgo("Versión vieja", 1000)], nombre="PT-P5_Deterioro_Cartera_ALFA_SINTETICA_v0.xlsx")
        os.utime(vieja, (1, 1))
        res = C.consolidar(self.emp)
        self.assertIn("VARIAS_VERSIONES", self.codigos(res, "AVISO"))
        self.assertEqual(res["modulos"]["P5"]["archivo"], self.p5.name)
        self.assertEqual([h["id_hallazgo"] for h in res["hallazgos"]].count("H-P5-01"), 1)


class TestSinMaterialidad(Base):
    """Un módulo que corrió sin materialidad deja sus hallazgos «Sin definir»: la matriz los junta igual y el cuadre de IDs y asientos sigue valiendo."""

    def papel_sin_materialidad(self):
        pt = P.PapelTrabajo("P3", EMPRESA, "2026-12-31")  # sin materialidad
        pt.lectura(archivos=[("Insumo", "x")], parametros=[("Materialidad", None, "PENDIENTE")])
        for hoja in pt.m["hojas_minimas"]:
            if hoja not in ("Lectura", pt.m["hoja_hallazgos"], "Ajustes_propuestos", "Control"):
                pt.hoja(hoja, ["dato", "valor"], [["x", 1]])
        pt.hallazgo(**dict(hallazgo("Ingreso sin causar", 90000, tercero="Cliente Tres"), prioridad=P.SIN_DEFINIR))
        pt.control("Cuadre", esperado=0, obtenido=0)
        pt.guardar(self.emp / P.nombre_entregable("P3", "excel", EMPRESA))

    def test_los_hallazgos_sin_definir_entran_a_la_matriz_con_su_marca(self):
        self.papel_sin_materialidad()
        r = C.consolidar(self.emp)
        h = next(x for x in r["hallazgos"] if x["ref_papel"] == "PT-P3")
        self.assertEqual(h["prioridad"], "Sin definir")
        self.assertEqual(h["estado"], "PROPUESTO")
        self.assertEqual([p for p in r["problemas"] if p["nivel"] == "ERROR"], [])
        self.assertEqual(len(r["asientos"]), 3)  # los de P2 y P5 (2) y el de P3


class TestProblemas(Base):
    def test_columnas_alteradas_no_se_adivinan(self):
        self.tocar(self.p5, "Hallazgos", "G6", "detalle")
        res = C.consolidar(self.emp)
        self.assertIn("COLUMNAS_HALLAZGO", self.codigos(res, "ERROR"))
        self.assertEqual([h["_modulo"] for h in res["hallazgos"]], ["P2", "P2"])

    def test_columnas_de_asientos_alteradas(self):
        self.tocar(self.p5, "Ajustes_propuestos", "C6", "Cuenta débito")
        res = C.consolidar(self.emp)
        self.assertIn("COLUMNAS_ASIENTO", self.codigos(res, "ERROR"))
        self.assertEqual([a["_modulo"] for a in res["asientos"]], ["P2"])

    def test_id_duplicado_entre_papeles(self):
        self.tocar(self.p5, "Hallazgos", "A7", "H-P2-01")
        self.assertIn("ID_DUPLICADO", self.codigos(C.consolidar(self.emp), "ERROR"))

    def test_nit_distinto_en_un_papel(self):
        self.tocar(self.p5, "Hallazgos", "B7", "900000002-1")
        res = C.consolidar(self.emp)
        self.assertIn("NIT_DISTINTO", self.codigos(res, "ERROR"))

    def test_mismo_nit_con_otro_formato_no_es_error(self):
        self.tocar(self.p5, "Hallazgos", "B7", "900.000.001-2")
        self.assertNotIn("NIT_DISTINTO", self.codigos(C.consolidar(self.emp)))

    def test_asiento_sin_hallazgo_y_propuesto_sin_asiento(self):
        self.tocar(self.p5, "Ajustes_propuestos", "A7", "H-P5-77")
        res = C.consolidar(self.emp)
        self.assertIn("ASIENTO_SIN_HALLAZGO", self.codigos(res, "ERROR"))
        self.assertIn("PROPUESTO_SIN_ASIENTO", self.codigos(res, "ERROR"))

    def test_estado_del_asiento_distinto_al_del_hallazgo(self):
        self.tocar(self.p5, "Ajustes_propuestos", "H7", "PRESUNTA")
        self.assertIn("ESTADO_INCONSISTENTE", self.codigos(C.consolidar(self.emp), "AVISO"))

    def test_posible_duplicado_de_asientos_entre_hallazgos(self):
        papel(self.emp, "P3", [hallazgo("Mismo asiento que P2"), hallazgo("Otro", 3000, asientos=False, tercero="Z")])
        res = C.consolidar(self.emp)
        self.assertIn("ASIENTO_POSIBLE_DUPLICADO", self.codigos(res, "AVISO"))

    def test_formula_sin_valor_calculado(self):
        self.tocar(self.p5, "Hallazgos", "H7", "=100000+5")
        res = C.consolidar(self.emp)
        self.assertIn("SIN_VALOR_CALCULADO", self.codigos(res, "ERROR"))

    def test_papel_sin_la_hoja_de_hallazgos(self):
        wb = openpyxl.load_workbook(self.p5)
        del wb["Hallazgos"]
        wb.save(self.p5)
        self.assertIn("HOJA_NO_ENCONTRADA", self.codigos(C.consolidar(self.emp), "ERROR"))

    def test_papel_sin_la_hoja_de_asientos(self):
        wb = openpyxl.load_workbook(self.p5)
        del wb["Ajustes_propuestos"]
        wb.save(self.p5)
        res = C.consolidar(self.emp)
        self.assertIn("HOJA_NO_ENCONTRADA", self.codigos(res, "ERROR"))
        self.assertIn("PROPUESTO_SIN_ASIENTO", self.codigos(res, "ERROR"))

    def test_modulo_sin_plantilla_de_excel_no_se_confunde_con_cualquier_archivo(self):
        reg = P.cargar_registro()
        for m in reg["modulos"]:
            if m["id"] == "P2":
                m["entregables"] = dict(m["entregables"], excel=None)
        res = C.consolidar(self.emp, registro=reg)
        self.assertIsNone(res["modulos"]["P2"]["archivo"])
        self.assertEqual([h["_modulo"] for h in res["hallazgos"]], ["P5"])

    def test_archivo_ilegible(self):
        self.p5.write_bytes(b"esto no es un xlsx")
        res = C.consolidar(self.emp)
        self.assertIn("ARCHIVO_ILEGIBLE", self.codigos(res, "ERROR"))
        self.assertEqual([h["_modulo"] for h in res["hallazgos"]], ["P2", "P2"])

    def test_papel_faltante_solo_es_error_si_el_estado_dice_que_se_corrio(self):
        (self.emp / "estado.json").write_text(json.dumps({"empresa": {"nit": "900000001"}, "modulos": {
            "P2": {"estado": "COMPLETADO", "insumos": "LISTO"}, "P3": {"estado": "COMPLETADO", "insumos": "LISTO"},
            "P6": {"estado": "PENDIENTE", "insumos": "SIN_INSUMOS"}, "P5": {"estado": "PARCIAL", "insumos": "PARCIAL"}}}), encoding="utf-8")
        res = C.consolidar(self.emp)
        faltantes = [p["donde"] for p in res["problemas"] if p["codigo"] == "PAPEL_FALTANTE"]
        self.assertEqual(faltantes, ["P3"])
        self.assertEqual(res["modulos"]["P3"]["estado_pipeline"], "COMPLETADO")


class TestSalida(Base):
    def escribir(self, res=None):
        ruta = self.tmp / "Matriz_Hallazgos_Consolidada_ALFA_SINTETICA.xlsx"
        C.escribir_matriz(res or C.consolidar(self.emp), ruta)
        return ruta

    def test_formato_del_curso_catorce_y_ocho_columnas_desde_la_fila_6(self):
        wb = openpyxl.load_workbook(self.escribir())
        self.assertEqual(wb.sheetnames, ["Resumen", "Matriz_hallazgos", "Asientos_propuestos", "Control", "Problemas"])
        ws = wb["Matriz_hallazgos"]
        self.assertEqual([c.value for c in ws[6]][:14], ["id_hallazgo", "nit", "empresa", "ref_papel", "cuenta", "tercero", "descripcion",
                                                         "valor", "norma", "prioridad", "asiento_propuesto", "estado", "responsable", "fecha_limite"])
        self.assertEqual([ws.cell(r, 1).value for r in (7, 8, 9)], ["H-P2-01", "H-P2-02", "H-P5-01"])
        self.assertEqual(ws.cell(9, 8).value, 80000)
        self.assertIn("NIT 900000001-2", ws["A2"].value)
        wa = wb["Asientos_propuestos"]
        self.assertEqual([c.value for c in wa[6]][:8], ["id_hallazgo", "ref_papel", "Débito", "Crédito", "Tercero", "Valor", "Nota", "Estado"])
        self.assertEqual([wa.cell(r, 1).value for r in (7, 8)], ["H-P2-01", "H-P5-01"])
        self.assertEqual(wa.cell(7, 8).value, "PROPUESTO")

    def test_sin_raya_larga_ni_marcadores_sueltos_y_pasa_el_verificador(self):
        import verificar_entregable as V
        ruta = self.escribir()
        self.assertEqual(V.verificar(ruta)["errores"], [])

    @unittest.skipUnless(shutil.which("soffice"), "requiere LibreOffice")
    def test_resumen_y_controles_se_calculan_con_formulas(self):
        import verificar_entregable as V
        ruta = self.escribir()
        ok, _ = V.recalcular_xlsx(ruta)
        self.assertTrue(ok)
        wb = openpyxl.load_workbook(ruta, data_only=True)
        res = {wb["Resumen"].cell(r, 1).value: [wb["Resumen"].cell(r, j).value for j in range(2, 10)] for r in range(7, wb["Resumen"].max_row + 1)}
        self.assertEqual(res["P2"][2:7], [2, 1, 1, 0, 150000])  # hallazgos, PROPUESTO, PRESUNTA, otros, valor PROPUESTO
        self.assertEqual(res["P5"][2:7], [1, 1, 0, 0, 80000])
        self.assertEqual(res["P3"][1], "SIN PAPEL")
        ctl = wb["Control"]
        estados = [ctl.cell(r, 7).value for r in range(7, ctl.max_row + 1) if ctl.cell(r, 2).value]
        self.assertEqual((estados.count("OK"), estados.count("N/A"), estados.count("REVISAR")), (5, 1, 0))  # sin estado.json el último control es N/A
        wa = wb["Asientos_propuestos"]
        etiquetas = {wa.cell(r, 1).value: wa.cell(r, 6).value for r in range(9, 14) if wa.cell(r, 1).value}
        self.assertEqual((etiquetas["Total débitos (PROPUESTO)"], etiquetas["Total créditos (PROPUESTO)"], etiquetas["Diferencia"]), (230000, 230000, 0))
        r = V.verificar(ruta, recalcular=True)
        self.assertEqual(r["errores"], [])

    @unittest.skipUnless(shutil.which("soffice"), "requiere LibreOffice")
    def test_un_propuesto_sin_asiento_deja_el_control_en_revisar(self):
        import verificar_entregable as V
        self.tocar(self.p5, "Ajustes_propuestos", "A7", "H-P5-77")
        ruta = self.escribir()
        V.recalcular_xlsx(ruta)
        ctl = openpyxl.load_workbook(ruta, data_only=True)["Control"]
        filas = {ctl.cell(r, 2).value: ctl.cell(r, 7).value for r in range(7, ctl.max_row + 1) if ctl.cell(r, 2).value}
        self.assertEqual(filas["Hallazgos PROPUESTO sin asiento"], "REVISAR")

    def test_problemas_quedan_en_su_hoja_y_sin_problemas_dice_ninguno(self):
        wb = openpyxl.load_workbook(self.escribir())
        self.assertEqual(wb["Problemas"].cell(7, 1).value, "(ninguno)")
        self.tocar(self.p5, "Hallazgos", "A7", "H-P2-01")
        wb = openpyxl.load_workbook(self.escribir())
        self.assertEqual(wb["Problemas"].cell(7, 2).value, "ID_DUPLICADO")

    def test_sin_hallazgos_se_escribe_la_matriz_vacia_sin_formulas_rotas(self):
        vacia = self.tmp / "vacia"
        vacia.mkdir()
        papel(vacia, "P2", [])
        res = C.consolidar(vacia)
        self.assertEqual(res["hallazgos"], [])
        ruta = C.escribir_matriz(res, self.tmp / "m_vacia.xlsx")
        self.assertEqual(openpyxl.load_workbook(ruta)["Matriz_hallazgos"].max_row, 6)


class TestSiguienteNumeroId(Base):
    """El IVA se corre una vez por período: los IDs H-IVA-NN no se pueden repetir entre períodos de la misma carpeta."""

    def setUp(self):
        super().setUp()
        self.iva1 = papel_iva(self.emp, "2026P01", [hallazgo("Uno", 1000, tercero="A"), hallazgo("Dos", 2000, tercero="B"), hallazgo("Tres", 3000, tercero="C")])
        self.iva2 = papel_iva(self.emp, "2026P02", [hallazgo("Cuatro", 4000, tercero="D"), hallazgo("Cinco", 5000, tercero="E")], primer_id=4)

    def test_sin_papeles_del_modulo_empieza_en_uno(self):
        vacia = self.tmp / "vacia"
        vacia.mkdir()
        self.assertEqual(C.siguiente_numero_id(vacia, "P12"), 1)
        self.assertEqual(C.siguiente_numero_id(self.emp, "P3"), 1)  # hay papeles de otros módulos, de este no

    def test_sigue_al_mayor_numero_de_los_papeles_del_modulo(self):
        self.assertEqual(C.siguiente_numero_id(self.emp, "P12"), 6)

    def test_el_archivo_excluido_no_cuenta(self):
        self.assertEqual(C.siguiente_numero_id(self.emp, "P12", excluir=self.iva2.name), 4)
        self.assertEqual(C.siguiente_numero_id(self.emp, "P12", excluir=self.iva1.name), 6)
        self.assertEqual(C.siguiente_numero_id(self.emp, "P12", excluir=self.iva2), 4)  # también acepta la ruta
        self.assertEqual(C.siguiente_numero_id(self.emp, "P12", excluir="otro_nombre.xlsx"), 6)

    def test_cuenta_el_mayor_numero_y_no_la_cantidad_de_hallazgos(self):
        papel_iva(self.emp, "2026P03", [hallazgo("Siete", 7000, tercero="G")], primer_id=7)
        self.assertEqual(C.siguiente_numero_id(self.emp, "P12"), 8)

    def test_cada_modulo_numera_aparte(self):
        self.assertEqual(C.siguiente_numero_id(self.emp, "P2"), 3)  # H-P2-01 y H-P2-02 de la base
        self.assertEqual(C.siguiente_numero_id(self.emp, "P5"), 2)

    def test_un_id_que_no_sigue_el_formato_del_modulo_no_cuenta(self):
        for raro in ("H-IVA-XX", "H-P2-99", "IVA-9"):
            self.tocar(self.iva1, "Hallazgos", "A8", raro)
            self.assertEqual(C.siguiente_numero_id(self.emp, "P12", excluir=self.iva2.name), 4, raro)

    def test_una_formula_sin_valor_calculado_en_otra_columna_no_impide_numerar(self):
        self.tocar(self.iva1, "Hallazgos", "H7", "=1+1")
        self.assertEqual(C.siguiente_numero_id(self.emp, "P12"), 6)
        self.assertIn("SIN_VALOR_CALCULADO", self.codigos(C.consolidar(self.emp), "ERROR"))  # la matriz sí lo reclama

    def test_un_papel_ilegible_no_se_ignora_porque_podria_traer_ids_mayores(self):
        malo = self.emp / P.con_sufijo(P.nombre_entregable("P12", "excel", EMPRESA), "2026P03")
        malo.write_bytes(b"esto no es un excel")
        with self.assertRaises(ValueError) as cm:
            C.siguiente_numero_id(self.emp, "P12")
        self.assertIn(malo.name, str(cm.exception))
        self.assertEqual(C.siguiente_numero_id(self.emp, "P12", excluir=malo.name), 6)  # el que se está reescribiendo no estorba

    def test_un_papel_con_las_columnas_alteradas_no_se_adivina(self):
        self.tocar(self.iva1, "Hallazgos", "B6", "otra_columna")
        with self.assertRaises(ValueError) as cm:
            C.siguiente_numero_id(self.emp, "P12")
        self.assertIn(self.iva1.name, str(cm.exception))

    def test_no_modifica_los_papeles(self):
        papeles = (self.iva1, self.iva2, self.p2, self.p5)
        antes = {p: hash_de(p) for p in papeles}
        C.siguiente_numero_id(self.emp, "P12")
        self.assertEqual({p: hash_de(p) for p in papeles}, antes)

    def test_modulo_desconocido_o_sin_hallazgos_falla(self):
        for modulo in ("ZZ", "BANCOS"):
            with self.assertRaises(ValueError, msg=modulo):
                C.siguiente_numero_id(self.emp, modulo)

    def test_una_carpeta_que_no_existe_falla_en_vez_de_empezar_en_uno(self):
        with self.assertRaises(ValueError):
            C.siguiente_numero_id(self.tmp / "no_existe", "P12")


class TestPorPeriodo(Base):
    """Un módulo que se corre por período (el IVA) aporta a la matriz el papel de cada período, no solo el más reciente."""

    def setUp(self):
        super().setUp()
        self.iva1 = con_fecha(papel_iva(self.emp, "2026P01", [hallazgo("IVA descontable de otro período", 30000, tercero="Proveedor A"),
                                                              hallazgo("Nota crédito mal llevada", 12000, asientos=False, tercero="Cliente A")]), 1000)
        self.iva2 = con_fecha(papel_iva(self.emp, "2026P02", [hallazgo("Retención mal tomada", 45000, tercero="Cliente B")], primer_id=3), 2000)

    def test_lee_el_papel_de_cada_periodo_en_orden_de_periodo(self):
        res = C.consolidar(self.emp)
        iva = res["modulos"]["P12"]
        self.assertEqual(iva["archivos"], [self.iva1.name, self.iva2.name])  # el del primer período es el más viejo y aun así va primero
        self.assertEqual((iva["hallazgos"], iva["propuestos"], iva["presuntas"]), (3, 2, 1))
        self.assertEqual([h["id_hallazgo"] for h in res["hallazgos"] if h["_modulo"] == "P12"], ["H-IVA-01", "H-IVA-02", "H-IVA-03"])
        self.assertEqual([(a["id_hallazgo"], a["_archivo"]) for a in res["asientos"] if a["_modulo"] == "P12"],
                         [("H-IVA-01", self.iva1.name), ("H-IVA-03", self.iva2.name)])
        self.assertEqual(self.codigos(res), [])  # ni versiones repetidas ni IDs duplicados

    def test_el_archivo_del_modulo_lista_todos_los_periodos_y_el_de_los_demas_sigue_igual(self):
        res = C.consolidar(self.emp)
        self.assertEqual(res["modulos"]["P12"]["archivo"], f"{self.iva1.name}; {self.iva2.name}")
        self.assertEqual((res["modulos"]["P2"]["archivo"], res["modulos"]["P2"]["archivos"]), (self.p2.name, [self.p2.name]))
        self.assertEqual((res["modulos"]["P3"]["archivo"], res["modulos"]["P3"]["archivos"]), (None, []))

    def test_los_ids_repetidos_entre_periodos_se_marcan_como_error(self):
        papel_iva(self.emp, "2026P03", [hallazgo("Otro caso", 7000, tercero="Z")])  # sin primer_id: vuelve a empezar en H-IVA-01
        self.assertIn("ID_DUPLICADO", self.codigos(C.consolidar(self.emp), "ERROR"))

    def test_dos_versiones_del_mismo_periodo_se_avisan_y_se_usa_la_mas_reciente(self):
        vieja = con_fecha(papel(self.emp, "P12", [hallazgo("Versión vieja", 1000, tercero="Z")], nombre=self.iva2.name.replace(".xlsx", "_v0.xlsx"), primer_id=3), 1)
        res = C.consolidar(self.emp)
        avisos = [p for p in res["problemas"] if p["codigo"] == "VARIAS_VERSIONES"]
        self.assertEqual(len(avisos), 1)
        self.assertIn("2026P02", avisos[0]["mensaje"])
        self.assertIn(f"se usa el más reciente ({self.iva2.name})", avisos[0]["mensaje"])
        self.assertIn(vieja.name, avisos[0]["mensaje"])
        self.assertEqual(res["modulos"]["P12"]["archivos"], [self.iva1.name, self.iva2.name])
        self.assertNotIn("Versión vieja", [h["descripcion"] for h in res["hallazgos"]])
        self.assertNotIn("ID_DUPLICADO", self.codigos(res))

    def test_los_papeles_sin_periodo_en_el_nombre_van_al_final_y_son_versiones_entre_si(self):
        sin = papel(self.emp, "P12", [hallazgo("Sin período", 9000, tercero="Y")], primer_id=4)  # nombre estándar, sin sufijo
        con_fecha(papel(self.emp, "P12", [hallazgo("Sin período, vieja", 9000, tercero="Y")], nombre=sin.name.replace(".xlsx", "_v0.xlsx"), primer_id=4), 1)
        res = C.consolidar(self.emp)
        self.assertEqual(res["modulos"]["P12"]["archivos"], [self.iva1.name, self.iva2.name, sin.name])
        avisos = [p for p in res["problemas"] if p["codigo"] == "VARIAS_VERSIONES"]
        self.assertEqual(len(avisos), 1)
        self.assertIn("sin período", avisos[0]["mensaje"])

    def test_el_resumen_de_la_matriz_lista_los_archivos_de_todos_los_periodos(self):
        ruta = C.escribir_matriz(C.consolidar(self.emp), self.tmp / "m.xlsx")
        ws = openpyxl.load_workbook(ruta)["Resumen"]
        fila = next(r for r in range(7, ws.max_row + 1) if ws.cell(r, 1).value == "P12")
        self.assertEqual(ws.cell(fila, 3).value, f"{self.iva1.name}; {self.iva2.name}")

    def test_el_json_de_la_linea_de_comandos_trae_los_archivos_de_cada_modulo(self):
        salida = io.StringIO()
        with contextlib.redirect_stdout(salida):
            self.assertEqual(C.main([str(self.emp), "--json", "--salida", str(self.tmp / "m.xlsx")]), 0)
        datos = json.loads(salida.getvalue())
        self.assertEqual(datos["modulos"]["P12"]["archivos"], [self.iva1.name, self.iva2.name])
        self.assertEqual(datos["hallazgos"], 6)


class TestPapelesPorPeriodo(unittest.TestCase):
    def modulo(self, id_):
        return next(m for m in P.cargar_registro()["modulos"] if m["id"] == id_)

    def test_agrupa_por_periodo_en_orden_cronologico_y_deja_al_final_los_que_no_lo_traen(self):
        nombres = ["Conciliacion_Bancaria_X_ENE2027.xlsx", "Conciliacion_Bancaria_X_DIC2026.xlsx", "Conciliacion_Bancaria_X_NOV2026_v0.xlsx",
                   "Conciliacion_Bancaria_X_NOV2026.xlsx", "Conciliacion_Bancaria_X.xlsx"]
        grupos = C.papeles_por_periodo([Path(n) for n in nombres], self.modulo("BANCOS"))
        self.assertEqual([(periodo, [p.name for p in archivos]) for periodo, archivos in grupos],
                         [("NOV2026", ["Conciliacion_Bancaria_X_NOV2026_v0.xlsx", "Conciliacion_Bancaria_X_NOV2026.xlsx"]),  # dentro del período, el orden de llegada
                          ("DIC2026", ["Conciliacion_Bancaria_X_DIC2026.xlsx"]),
                          ("ENE2027", ["Conciliacion_Bancaria_X_ENE2027.xlsx"]),
                          (None, ["Conciliacion_Bancaria_X.xlsx"])])

    def test_un_modulo_que_no_se_corre_por_periodo_es_un_solo_grupo_aunque_el_nombre_traiga_uno(self):
        archivos = [Path("PT-P2_Depuracion_Saldos_X_2026P01.xlsx"), Path("PT-P2_Depuracion_Saldos_X.xlsx")]
        grupos = C.papeles_por_periodo(archivos, self.modulo("P2"))
        self.assertEqual([(periodo, [p.name for p in g]) for periodo, g in grupos], [(None, [a.name for a in archivos])])


class TestCli(Base):
    def test_codigos_de_salida_y_archivo_por_defecto(self):
        self.assertEqual(C.main([str(self.emp)]), 0)
        self.assertTrue((self.emp / "Matriz_Hallazgos_Consolidada_ALFA_SINTETICA.xlsx").exists())
        self.tocar(self.p5, "Hallazgos", "A7", "H-P2-01")
        self.assertEqual(C.main([str(self.emp), "--salida", str(self.tmp / "otra.xlsx")]), 1)
        self.assertTrue((self.tmp / "otra.xlsx").exists())  # se escribe igual, con la hoja Problemas
        vacia = self.tmp / "sin_papeles"
        vacia.mkdir()
        self.assertEqual(C.main([str(vacia)]), 2)
        self.assertEqual(C.main([str(self.tmp / "no_existe")]), 2)

    def test_la_matriz_ya_generada_no_se_vuelve_a_leer_como_papel(self):
        C.main([str(self.emp)])
        res = C.consolidar(self.emp)
        self.assertEqual(len(res["hallazgos"]), 3)


if __name__ == "__main__":
    unittest.main(verbosity=2)
