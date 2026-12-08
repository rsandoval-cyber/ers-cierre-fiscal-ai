# -*- coding: utf-8 -*-
"""Pruebas de indice_expediente.py (fase 4 de las notas: índice del expediente de cierre). Datos sintéticos inventados para la prueba.

El índice sale de lo que EXISTE en la carpeta de la empresa: papeles de trabajo, balance ajustado, cuadre de notas, documentos recibidos.
Lo que no consta queda como pendiente o [NO DISPONIBLE]; nada se supone.
"""
import contextlib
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
sys.path.insert(0, str(RAIZ / "tests"))

import openpyxl

import aplicar_asientos as A
import indice_expediente as I
import plantillas as P
import verificar_entregable as V
from test_aplicar_asientos import asiento, crear_balance

EMPRESA = {"nit": "900000001", "dv": "2", "razon_social": "ALFA SINTETICA S.A.S."}
CORTE = "2026-12-31"
RAYA = chr(0x2014)
SIN_LO = {"return_value": (False, "sin LibreOffice")}
REFS = ["PT-P1", "PT-P2", "PT-P3", "PT-P4", "PT-P5", "PT-P6", "PT-P7", "PT-P7b", "PT-P8", "PT-P9", "PT-F", "PT-G", "PT-IVA",
        "NOTAS", "CUADRE", "BAL", "FICHA", "POL", "EEFF"]
P2 = "PT-P2_Depuracion_Saldos_ALFA_SINTETICA.xlsx"
P3 = "PT-P3_Causacion_Corte_ALFA_SINTETICA.xlsx"
BANCOS = "Conciliacion_Bancaria_ALFA_SINTETICA_DIC2026.xlsx"
NOTAS = "Notas_EEFF_2026_ALFA_SINTETICA.docx"
BAL = "Balance_Ajustado_PRELIMINAR_ALFA_SINTETICA.xlsx"


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="indice_"))
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)
        self.salidas = self.tmp / "_Cierre_Salidas"
        self.carpeta = self.salidas / "900000001_alfa-sintetica"
        self.carpeta.mkdir(parents=True)

    # ---- armado de la carpeta de la empresa
    def estado(self, **cambios):
        """estado.json con los 17 módulos de la recepción; cambios: {id: {campos del módulo}}."""
        mods = {}
        for m in P.cargar_registro()["modulos"]:
            if m["id"] == "REC":
                continue
            mods[m["id"]] = {"insumos": "LISTO", "estado": "PENDIENTE", "faltan_requeridos": [], "faltan_minimos": [], "entregables": [], "hallazgos": 0, "notas": ""}
            mods[m["id"]].update(cambios.get(m["id"], {}))
        (self.carpeta / "estado.json").write_text(json.dumps({"empresa": {"id": "900000001", "nit": "900000001", "dv": "2", "razon_social": EMPRESA["razon_social"],
                                                                         "slug": self.carpeta.name}, "actualizado": "2026-12-20T10:00:00", "modulos": mods}), encoding="utf-8")

    def papel_p2(self):
        pt = P.PapelTrabajo("P2", EMPRESA, CORTE, materialidad=100000)
        pt.lectura(archivos=[("Balance de prueba", "balance.xlsx")], parametros=[("Materialidad (P1)", 100000, "DOCUMENTO: PT-P1")],
                   supuestos=["Signo: débito positivo"], normas=[("NIIF para las Pymes, Sección 11", False)])
        pt.hoja("Pruebas", ["tercero", "prueba", "saldo"], [["Proveedor Uno", "Saldo contrario", -500]], formatos={"saldo": "pesos"})
        pt.hallazgo(cuenta="22050101 Proveedores nacionales", tercero="Proveedor Uno", descripcion="Saldo contrario", valor=100000,
                    norma="NIIF para las Pymes, Sección 11", responsable="Contador",
                    asientos=[{"debito": "51050501 Gastos de personal", "credito": "22050101 Proveedores nacionales", "valor": 100000}])
        pt.hallazgo(cuenta="13050501 Clientes nacionales", tercero="Cliente Uno", descripcion="Saldo antiguo sin movimiento", valor=2000,
                    norma=None, responsable="Contador")
        pt.control("Suma de saldos finales", esperado=0, obtenido=0, tolerancia=1)
        pt.guardar(self.carpeta / P2)

    def papel_p3(self):
        pt = P.PapelTrabajo("P3", EMPRESA, CORTE, materialidad=100000)
        pt.lectura(archivos=[("Estado de resultados mensual", "er.xlsx")], parametros=[("Materialidad (P1)", 100000, "DOCUMENTO: PT-P1")],
                   supuestos=["Signo: débito positivo"], normas=[("NIIF para las Pymes, Sección 2", False)])
        pt.hoja("Recurrencia", ["mes", "valor"], [["2026-01", 1]])
        pt.hallazgo(cuenta="51050501 Gastos de personal", tercero="", descripcion="Falta la causación de diciembre", valor=5000,
                    norma="NIIF para las Pymes, Sección 2", responsable="Contador")
        pt.control("Meses revisados", esperado=12, obtenido=12, tolerancia=0)
        pt.guardar(self.carpeta / P3)

    def papel_iva(self, periodo, hallazgos=1, primer_id=1, nombre=None):
        """Papel del IVA de un período, con el sufijo AAAAPNN en el nombre. Devuelve el nombre del archivo."""
        pt = P.PapelTrabajo("P12", EMPRESA, CORTE, materialidad=100000, primer_id=primer_id)
        pt.lectura(archivos=[("Facturación electrónica", "export.xlsx")], parametros=[("Materialidad (P1)", 100000, "DOCUMENTO: PT-P1")],
                   supuestos=["Un período por corrida"], normas=[("Estatuto Tributario, art. 496", False)])
        for hoja in ("Datos_origen", "Papel_300"):
            pt.hoja(hoja, ["dato", "valor"], [["x", 1]])
        for i in range(hallazgos):
            pt.hallazgo(cuenta="24080101 IVA descontable", tercero=f"Proveedor {primer_id + i}", descripcion=f"Caso {primer_id + i}", valor=5000,
                        norma="Estatuto Tributario, art. 496", responsable="Contador")
        pt.control("Cuadre del 300", esperado=0, obtenido=0, tolerancia=1)
        nombre = nombre or P.con_sufijo(P.nombre_entregable("P12", "excel", EMPRESA), periodo)
        pt.guardar(self.carpeta / nombre)
        return nombre

    def archivo_vacio(self, nombre):
        wb = openpyxl.Workbook()
        wb.save(self.carpeta / nombre)

    def balance_ajustado(self, asientos=None):
        origen = self.tmp / "Balance de prueba.xlsx"
        from test_aplicar_asientos import FILAS
        crear_balance(origen, FILAS)
        asientos = asientos if asientos is not None else [asiento("H-P2-01", "51050501 Gastos de personal", "22050101 Proveedores nacionales", 100000, "Proveedor Uno")]
        res = A.aplicar(origen, asientos)
        with mock.patch.object(V, "recalcular_xlsx", **SIN_LO):
            A.escribir_balance_ajustado(res, self.carpeta / BAL, EMPRESA, CORTE, origen={"Balance": origen.name, "Matriz": "Matriz.xlsx"})

    def cifras(self, **extra):
        datos = {"empresa": EMPRESA["razon_social"], "corte": CORTE, "partidas": [
            {"id": "1", "nota": 1, "concepto": "Efectivo y equivalentes", "estado": "situacion", "naturaleza": "debito", "cuentas": ["11"], "total_nota": 5000000},
            {"id": "2", "nota": 2, "concepto": "Deudores comerciales", "estado": "situacion", "naturaleza": "debito", "cuentas": ["13"], "total_nota": 4000000},
            {"id": "3", "nota": 3, "concepto": "Proveedores", "estado": "situacion", "naturaleza": "credito", "cuentas": ["22"], "total_nota": 3500000},
            {"id": "4", "nota": 4, "concepto": "Gastos de administración", "estado": "resultados", "naturaleza": "debito", "cuentas": ["51"], "total_nota": 500000}],
            "sin_cifras": [{"nota": 5, "titulo": "Entidad que informa"}]}
        datos.update(extra)
        (self.carpeta / "cifras_notas.json").write_text(json.dumps(datos, ensure_ascii=False), encoding="utf-8")

    def cuadre(self, estados=None, resultado=None):
        estados = estados or {"1": "OK", "2": "REVISAR", "3": "OK", "4": "OK"}
        revisar = sum(1 for v in estados.values() if v == "REVISAR")
        (self.carpeta / "salida_cuadre.json").write_text(json.dumps({
            "empresa": EMPRESA["razon_social"], "corte": CORTE, "resultado": resultado or ("TODO CUADRA" if not revisar else f"{revisar} punto(s) en REVISAR"),
            "revisar": revisar, "notas": {k: {"concepto": "x", "cuentas": [], "puntos": [], "estado": v} for k, v in estados.items()}}), encoding="utf-8")
        (self.carpeta / "salida_cuadre.txt").write_text("RESULTADO\n", encoding="utf-8")

    def notas_docx(self, juicios=0, no_disponibles=0, por_verificar=0, pendientes=0):
        import docx
        d = docx.Document()
        d.add_paragraph("Notas a los estados financieros")
        for _ in range(juicios):
            d.add_paragraph("Texto con [JUICIO DEL CONTADOR] pendiente.")
        for _ in range(pendientes):
            d.add_paragraph("Dato [PENDIENTE] por completar.")
        t = d.add_table(rows=1, cols=1)
        t.cell(0, 0).text = " ".join(["Valor [NO DISPONIBLE]"] * no_disponibles)
        for _ in range(por_verificar):
            d.add_paragraph("Norma citada [POR VERIFICAR].")
        d.add_paragraph(P.DISCLAIMER)
        d.save(self.carpeta / NOTAS)

    def inventario(self, archivos):
        rec = self.salidas / "_recepcion"
        rec.mkdir(exist_ok=True)
        (rec / "inventario.json").write_text(json.dumps({"carpeta": "X", "archivos": [dict({"id": f"A{i:03d}", "empresa_nit": "900000001"}, **a)
                                                                                         for i, a in enumerate(archivos, 1)], "empresas": []}), encoding="utf-8")

    def complemento(self, datos):
        (self.carpeta / "indice_complemento.json").write_text(json.dumps(datos, ensure_ascii=False), encoding="utf-8")

    def construir(self, **kw):
        kw.setdefault("anio", 2026)
        return I.construir(self.carpeta, **kw)

    def fila(self, res, ref):
        return next(f for f in res["filas"] if f["ref"] == ref)


class TestFilas(Base):
    def setUp(self):
        super().setUp()
        self.estado(P2={"estado": "COMPLETADO", "entregables": [P2], "hallazgos": 2},
                    P3={"estado": "PARCIAL", "entregables": [P3], "notas": "Falta el cierre de diciembre."},
                    P4={"insumos": "SIN_INSUMOS", "faltan_minimos": ["Cartera de clientes por edades"]},
                    P8={"estado": "NO_APLICA", "notas": "La empresa no tiene propiedades, planta y equipo."},
                    BANCOS={"estado": "COMPLETADO", "entregables": [BANCOS]})
        self.papel_p2()
        self.papel_p3()
        self.archivo_vacio(BANCOS)
        self.cifras()

    def test_las_filas_van_en_el_orden_del_curso_y_cubren_papeles_y_documentos(self):
        res = self.construir()
        self.assertEqual([f["ref"] for f in res["filas"]], REFS)
        self.assertEqual([f["n"] for f in res["filas"]], list(range(1, 20)))
        self.assertEqual(self.fila(res, "PT-P1")["papel"], "Planeación y materialidad")
        self.assertEqual(self.fila(res, "PT-P7b")["papel"], "Conciliaciones bancarias")
        self.assertEqual(self.fila(res, "PT-F")["papel"], "Validaciones fiscales: lo que la DIAN ya sabe y la contabilidad no")
        self.assertEqual(self.fila(res, "NOTAS")["papel"], "Notas a los estados financieros")
        self.assertEqual(self.fila(res, "EEFF")["papel"], "Estados financieros definitivos")

    def test_todo_papel_del_registro_tiene_nombre_en_el_indice(self):
        refs = [m["ref_papel"] for m in P.cargar_registro()["modulos"] if (m["ref_papel"] or "").startswith("PT-")]
        self.assertEqual(sorted(set(refs) - set(I.NOMBRE_PAPEL)), [])

    def test_un_papel_que_existe_queda_elaborado_con_su_ubicacion_sus_hallazgos_y_las_notas_que_toca(self):
        f = self.fila(self.construir(), "PT-P2")
        self.assertEqual((f["estado"], f["ubicacion"], f["hallazgos"]), ("ELABORADO", P2, ["H-P2-01", "H-P2-02"]))
        self.assertEqual(f["notas"], ["2", "3", "4"])  # cuenta 1305 (nota 2), 2205 (nota 3) y 5105 del asiento (nota 4)
        self.assertIn("2 hallazgos (1 PROPUESTO, 1 PRESUNTA)", f["observacion"])

    def test_un_papel_parcial_se_marca_parcial_y_dice_por_que(self):
        f = self.fila(self.construir(), "PT-P3")
        self.assertEqual((f["estado"], f["ubicacion"], f["hallazgos"]), ("PARCIAL", P3, ["H-P3-01"]))
        self.assertIn("Falta el cierre de diciembre.", f["observacion"])

    def test_un_papel_que_no_se_ha_corrido_queda_pendiente_sin_inventar_ubicacion_ni_responsable(self):
        f = self.fila(self.construir(), "PT-P1")
        self.assertEqual((f["estado"], f["responsable"], f["hallazgos"], f["notas"]), ("PENDIENTE", "[NO DISPONIBLE]", [], []))
        self.assertEqual(f["ubicacion"], "PT-P1_Planeacion_Cierre_ALFA_SINTETICA.xlsx")
        self.assertIn("insumos listos", f["observacion"].lower())

    def test_un_papel_sin_insumos_dice_cuales_faltan(self):
        f = self.fila(self.construir(), "PT-P4")
        self.assertEqual(f["estado"], "PENDIENTE")
        self.assertIn("Sin insumos mínimos: Cartera de clientes por edades", f["observacion"])

    def test_un_papel_marcado_no_aplica_se_muestra_asi_con_su_motivo(self):
        f = self.fila(self.construir(), "PT-P8")
        self.assertEqual(f["estado"], "NO APLICA")
        self.assertIn("La empresa no tiene propiedades, planta y equipo.", f["observacion"])

    def test_los_papeles_de_los_que_depende_presentar_bloquean_mientras_no_existan(self):
        res = self.construir()
        self.assertEqual([self.fila(res, r)["estado"] for r in ("PT-P9", "PT-F", "NOTAS", "BAL", "EEFF", "CUADRE")], ["BLOQUEA PRESENTACIÓN"] * 6)
        self.assertEqual([self.fila(res, r)["estado"] for r in ("PT-G", "PT-IVA", "PT-P1")], ["PENDIENTE"] * 3)
        self.archivo_vacio("PT-P9_Revision_Final_Cierre_ALFA_SINTETICA.xlsx")
        self.assertEqual(self.fila(self.construir(), "PT-P9")["estado"], "ELABORADO")

    def test_la_conciliacion_bancaria_se_reconoce_por_cualquier_periodo(self):
        f = self.fila(self.construir(), "PT-P7b")
        self.assertEqual((f["estado"], f["ubicacion"]), ("ELABORADO", BANCOS))
        self.archivo_vacio("Conciliacion_Bancaria_ALFA_SINTETICA_NOV2026.xlsx")
        f = self.fila(self.construir(), "PT-P7b")
        self.assertEqual(f["ubicacion"], f"Conciliacion_Bancaria_ALFA_SINTETICA_NOV2026.xlsx; {BANCOS}")
        self.assertIn("2 períodos", f["observacion"])

    def test_el_iva_se_lista_por_periodo_en_orden_de_periodo_y_sin_avisar_versiones(self):
        self.assertEqual(self.fila(self.construir(), "PT-IVA")["estado"], "PENDIENTE")
        p2 = self.papel_iva("2026P02", hallazgos=1, primer_id=3)
        f = self.fila(self.construir(), "PT-IVA")
        self.assertEqual((f["estado"], f["ubicacion"]), ("ELABORADO", p2))
        p1 = self.papel_iva("2026P01", hallazgos=2)  # se crea después, pero es el período anterior
        res = self.construir()
        f = self.fila(res, "PT-IVA")
        self.assertEqual(f["ubicacion"], f"{p1}; {p2}")
        self.assertIn("2 períodos", f["observacion"])
        self.assertIn("3 hallazgos", f["observacion"])  # los de todos los períodos
        self.assertEqual(f["hallazgos"], ["H-IVA-01", "H-IVA-02", "H-IVA-03"])
        self.assertNotIn("VARIAS_VERSIONES", [a["codigo"] for a in res["avisos"]])

    def test_dos_versiones_del_mismo_periodo_del_iva_se_avisan_y_se_usa_la_mas_reciente(self):
        import os
        nuevo = self.papel_iva("2026P02", hallazgos=1, primer_id=3)
        viejo = self.papel_iva("2026P02", hallazgos=1, primer_id=3, nombre=nuevo.replace(".xlsx", "_v0.xlsx"))
        os.utime(self.carpeta / viejo, (1, 1))
        otro = self.papel_iva("2026P01", hallazgos=2)
        res = self.construir()
        f = self.fila(res, "PT-IVA")
        self.assertEqual(f["ubicacion"], f"{otro}; {nuevo}")
        self.assertIn("2 períodos", f["observacion"])  # dos períodos, no tres archivos
        avisos = [a for a in res["avisos"] if a["codigo"] == "VARIAS_VERSIONES"]
        self.assertEqual(len(avisos), 1)
        self.assertIn("del papel PT-IVA del período 2026P02", avisos[0]["mensaje"])
        self.assertIn(viejo, avisos[0]["mensaje"])

    def test_un_papel_del_iva_ilegible_se_avisa_aunque_el_de_otro_periodo_se_lea(self):
        self.papel_iva("2026P01", hallazgos=2)
        self.archivo_vacio(P.con_sufijo(P.nombre_entregable("P12", "excel", EMPRESA), "2026P02"))
        res = self.construir()
        f = self.fila(res, "PT-IVA")
        self.assertIn("No se pudieron leer sus hallazgos", f["observacion"])
        self.assertEqual(f["hallazgos"], ["H-IVA-01", "H-IVA-02"])  # los del período que sí se leyó siguen listados

    def test_dos_versiones_de_la_conciliacion_del_mismo_mes_se_avisan_y_se_usa_la_mas_reciente(self):
        import os
        vieja = "Conciliacion_Bancaria_ALFA_SINTETICA_DIC2026_v0.xlsx"
        self.archivo_vacio(vieja)
        os.utime(self.carpeta / vieja, (1, 1))
        self.archivo_vacio("Conciliacion_Bancaria_ALFA_SINTETICA_NOV2026.xlsx")
        res = self.construir()
        f = self.fila(res, "PT-P7b")
        self.assertEqual(f["ubicacion"], f"Conciliacion_Bancaria_ALFA_SINTETICA_NOV2026.xlsx; {BANCOS}")
        self.assertIn("2 períodos", f["observacion"])
        avisos = [a for a in res["avisos"] if a["codigo"] == "VARIAS_VERSIONES"]
        self.assertEqual(len(avisos), 1)
        self.assertIn("del período DIC2026", avisos[0]["mensaje"])

    def test_la_conciliacion_pendiente_muestra_el_nombre_esperado_con_el_periodo_por_indicar(self):
        (self.carpeta / BANCOS).unlink()
        f = self.fila(self.construir(), "PT-P7b")
        self.assertEqual(f["estado"], "PENDIENTE")
        self.assertEqual(f["ubicacion"], "Conciliacion_Bancaria_ALFA_SINTETICA_<MESAAAA>.xlsx")

    def test_un_estado_completado_sin_archivo_no_se_da_por_elaborado(self):
        self.estado(P1={"estado": "COMPLETADO", "entregables": ["PT-P1_Planeacion_Cierre_ALFA_SINTETICA.xlsx"]})
        res = self.construir()
        f = self.fila(res, "PT-P1")
        self.assertEqual(f["estado"], "PENDIENTE")
        self.assertIn("no está en la carpeta", f["observacion"])
        self.assertIn("PAPEL_FALTANTE", [a["codigo"] for a in res["avisos"]])

    def test_un_papel_que_no_esta_pero_cuyos_asientos_ya_estan_en_el_balance_ajustado_cuenta_como_elaborado(self):
        self.balance_ajustado()
        (self.carpeta / P2).unlink()
        f = self.fila(self.construir(), "PT-P2")
        self.assertEqual(f["estado"], "ELABORADO")
        self.assertIn("sus asientos están incorporados en el balance ajustado", f["observacion"])
        self.assertEqual(f["hallazgos"], [])  # sin el archivo no consta qué hallazgos tuvo: no se inventan

    def test_el_balance_ajustado_se_reporta_en_las_filas_de_los_papeles_con_asientos_aplicados(self):
        self.balance_ajustado()
        f = self.fila(self.construir(), "PT-P2")
        self.assertIn("1 asiento aplicado en el balance ajustado preliminar", f["observacion"])

    def test_el_responsable_sale_del_complemento_y_si_no_consta_queda_no_disponible(self):
        self.complemento({"responsables": {"PT-P2": "Contador general", "NOTAS": "=cmd()"}})
        res = self.construir()
        self.assertEqual((self.fila(res, "PT-P2")["responsable"], self.fila(res, "PT-P3")["responsable"]), ("Contador general", "[NO DISPONIBLE]"))
        self.assertEqual(self.fila(res, "NOTAS")["responsable"], "=cmd()")  # se guarda tal cual; al escribir el Excel queda como texto

    def test_el_complemento_puede_cambiar_los_papeles_que_bloquean(self):
        self.complemento({"bloquean": ["PT-P1"]})
        res = self.construir()
        self.assertEqual((self.fila(res, "PT-P1")["estado"], self.fila(res, "PT-P9")["estado"]), ("BLOQUEA PRESENTACIÓN", "PENDIENTE"))

    def test_un_complemento_ilegible_se_avisa_y_no_tumba_el_indice(self):
        (self.carpeta / "indice_complemento.json").write_text("{no es json", encoding="utf-8")
        res = self.construir()
        self.assertIn("COMPLEMENTO_ILEGIBLE", [a["codigo"] for a in res["avisos"]])
        self.assertEqual(self.fila(res, "PT-P2")["responsable"], "[NO DISPONIBLE]")

    def test_varias_versiones_de_un_papel_se_usa_la_mas_reciente_y_se_avisa(self):
        import os
        copia = self.carpeta / "PT-P2_Depuracion_Saldos_ALFA_SINTETICA_v2.xlsx"
        shutil.copy(self.carpeta / P2, copia)
        os.utime(self.carpeta / P2, (1, 1))
        res = self.construir()
        self.assertEqual(self.fila(res, "PT-P2")["ubicacion"], copia.name)
        self.assertIn("VARIAS_VERSIONES", [a["codigo"] for a in res["avisos"]])


class TestDocumentos(Base):
    def setUp(self):
        super().setUp()
        self.estado()

    def test_las_notas_que_existen_cuentan_sus_marcadores_pendientes(self):
        self.notas_docx(juicios=2, no_disponibles=1, por_verificar=1)
        f = self.fila(self.construir(), "NOTAS")
        self.assertEqual((f["estado"], f["ubicacion"]), ("ELABORADO", NOTAS))
        self.assertIn("2 juicios del contador por resolver", f["observacion"])
        self.assertIn("1 dato no disponible", f["observacion"])
        self.assertIn("1 norma por verificar", f["observacion"])

    def test_las_notas_sin_marcadores_lo_dicen(self):
        self.notas_docx()
        self.assertIn("sin marcadores pendientes", self.fila(self.construir(), "NOTAS")["observacion"])

    def test_unas_notas_ilegibles_se_avisan_y_no_tumban_el_indice(self):
        (self.carpeta / NOTAS).write_text("no es un word", encoding="utf-8")
        res = self.construir()
        self.assertEqual(self.fila(res, "NOTAS")["estado"], "ELABORADO")
        self.assertIn("NOTAS_ILEGIBLES", [a["codigo"] for a in res["avisos"]])

    def test_el_cuadre_que_dice_todo_cuadra_queda_elaborado(self):
        self.cuadre({"1": "OK", "2": "OK"})
        f = self.fila(self.construir(), "CUADRE")
        self.assertEqual((f["estado"], f["ubicacion"]), ("ELABORADO", "salida_cuadre.txt"))
        self.assertIn("TODO CUADRA", f["observacion"])

    def test_el_cuadre_con_puntos_en_revisar_bloquea_la_presentacion(self):
        self.cuadre()
        f = self.fila(self.construir(), "CUADRE")
        self.assertEqual(f["estado"], "BLOQUEA PRESENTACIÓN")
        self.assertIn("1 punto(s) en REVISAR", f["observacion"])

    def test_el_balance_ajustado_dice_cuantos_asientos_aplico_y_que_es_preliminar(self):
        self.balance_ajustado()
        f = self.fila(self.construir(), "BAL")
        self.assertEqual((f["estado"], f["ubicacion"]), ("ELABORADO", BAL))
        self.assertIn("PRELIMINAR", f["observacion"])
        self.assertIn("1 asiento aplicado y 0 no aplicados", f["observacion"])
        self.assertEqual(f["hallazgos"], ["H-P2-01"])

    def test_el_balance_ajustado_ilegible_se_avisa_y_sigue_como_elaborado(self):
        (self.carpeta / BAL).write_text("no es excel", encoding="utf-8")
        res = self.construir()
        self.assertEqual(self.fila(res, "BAL")["estado"], "ELABORADO")
        self.assertIn("BALANCE_AJUSTADO_ILEGIBLE", [a["codigo"] for a in res["avisos"]])

    def test_los_documentos_que_llegaron_de_la_empresa_se_ubican_por_el_inventario(self):
        self.inventario([{"ruta_rel": "Fichas/Ficha empresa.docx", "tipo": "ficha_empresa"},
                         {"ruta_rel": "Politicas/Manual de politicas.docx", "tipo": "manual_politicas"},
                         {"ruta_rel": "Politicas/Politica de inventarios.docx", "tipo": "politica_inventarios"},
                         {"ruta_rel": "EEFF/Estados financieros 2026.xlsx", "tipo": "estados_financieros"},
                         {"ruta_rel": "Otra/Cartera.xlsx", "tipo": "cartera_edades"},
                         {"ruta_rel": "Ajena/Ficha de otra.docx", "tipo": "ficha_empresa", "empresa_nit": "800000099"}])
        res = self.construir()
        self.assertEqual((self.fila(res, "FICHA")["estado"], self.fila(res, "FICHA")["ubicacion"]), ("ELABORADO", "Fichas/Ficha empresa.docx"))
        self.assertEqual(self.fila(res, "POL")["ubicacion"], "Politicas/Manual de politicas.docx; Politicas/Politica de inventarios.docx")
        self.assertEqual((self.fila(res, "EEFF")["estado"], self.fila(res, "EEFF")["ubicacion"]), ("ELABORADO", "EEFF/Estados financieros 2026.xlsx"))
        self.assertIn("el contador confirma", self.fila(res, "EEFF")["observacion"])

    def test_los_documentos_que_no_llegaron_quedan_pendientes_y_lo_dicen(self):
        self.inventario([{"ruta_rel": "Otra/Cartera.xlsx", "tipo": "cartera_edades"}])
        res = self.construir()
        for ref, texto in (("FICHA", "No llegó la ficha de la empresa"), ("POL", "No llegaron políticas contables"),
                           ("EEFF", "No llegaron estados financieros")):
            self.assertIn(texto, self.fila(res, ref)["observacion"], ref)
        self.assertEqual([self.fila(res, r)["estado"] for r in ("FICHA", "POL", "EEFF")], ["PENDIENTE", "PENDIENTE", "BLOQUEA PRESENTACIÓN"])

    def test_sin_inventario_los_documentos_de_la_empresa_quedan_sin_ubicacion_y_se_avisa(self):
        res = self.construir()
        self.assertIn("SIN_INVENTARIO", [a["codigo"] for a in res["avisos"]])
        self.assertEqual(self.fila(res, "FICHA")["ubicacion"], "[NO DISPONIBLE]")

    def test_un_inventario_ilegible_se_avisa(self):
        rec = self.salidas / "_recepcion"
        rec.mkdir()
        (rec / "inventario.json").write_text("{roto", encoding="utf-8")
        self.assertIn("INVENTARIO_ILEGIBLE", [a["codigo"] for a in self.construir()["avisos"]])


class TestReferenciasCruzadas(Base):
    def setUp(self):
        super().setUp()
        self.estado()
        self.papel_p2()
        self.papel_p3()
        self.cifras()
        self.cuadre()

    def nota(self, res, n):
        return next(r for r in res["referencias"] if r["nota"] == str(n))

    def test_cada_nota_trae_titulo_cuentas_papeles_hallazgos_y_resultado_del_cuadre(self):
        res = self.construir()
        self.assertEqual([r["nota"] for r in res["referencias"]], ["1", "2", "3", "4", "5"])
        n2 = self.nota(res, 2)
        self.assertEqual((n2["titulo"], n2["cuentas"], n2["papeles"], n2["hallazgos"], n2["cuadre"]),
                         ("Deudores comerciales", "13", ["PT-P2"], ["H-P2-02"], "REVISAR"))
        n3 = self.nota(res, 3)
        self.assertEqual((n3["papeles"], n3["hallazgos"], n3["cuadre"]), (["PT-P2"], ["H-P2-01"], "OK"))

    def test_una_nota_tocada_por_dos_papeles_los_lista_a_los_dos(self):
        n4 = self.nota(self.construir(), 4)  # 5105: el asiento de H-P2-01 (débito) y el hallazgo H-P3-01
        self.assertEqual((n4["papeles"], n4["hallazgos"]), (["PT-P2", "PT-P3"], ["H-P2-01", "H-P3-01"]))

    def test_una_nota_sin_hallazgos_no_inventa_el_papel_que_la_soporta(self):
        n1 = self.nota(self.construir(), 1)
        self.assertEqual((n1["papeles"], n1["hallazgos"], n1["cuadre"]), ([], [], "OK"))

    def test_una_nota_sin_cifras_de_balance_no_se_cuadra(self):
        n5 = self.nota(self.construir(), 5)
        self.assertEqual((n5["titulo"], n5["cuentas"], n5["cuadre"]), ("Entidad que informa", "Sin cifras de balance", "NO APLICA"))

    def test_sin_resultado_del_cuadre_cada_nota_queda_no_disponible_y_se_avisa(self):
        (self.carpeta / "salida_cuadre.json").unlink()
        res = self.construir()
        self.assertEqual([r["cuadre"] for r in res["referencias"]], ["[NO DISPONIBLE]"] * 4 + ["NO APLICA"])
        self.assertIn("SIN_CUADRE", [a["codigo"] for a in res["avisos"]])

    def test_una_nota_que_el_cuadre_no_trae_queda_no_disponible(self):
        self.cuadre({"1": "OK", "2": "OK"})
        res = self.construir()
        self.assertEqual([self.nota(res, n)["cuadre"] for n in (1, 2, 3, 4)], ["OK", "OK", "[NO DISPONIBLE]", "[NO DISPONIBLE]"])

    def test_sin_cifras_de_las_notas_no_hay_referencias_y_se_avisa(self):
        (self.carpeta / "cifras_notas.json").unlink()
        res = self.construir()
        self.assertEqual(res["referencias"], [])
        self.assertIn("SIN_CIFRAS_NOTAS", [a["codigo"] for a in res["avisos"]])

    def test_las_cifras_pueden_venir_como_lista_de_partidas(self):
        datos = json.loads((self.carpeta / "cifras_notas.json").read_text(encoding="utf-8"))
        (self.carpeta / "cifras_notas.json").write_text(json.dumps(datos["partidas"]), encoding="utf-8")
        self.assertEqual([r["nota"] for r in self.construir()["referencias"]], ["1", "2", "3", "4"])

    def test_las_cuentas_de_una_nota_se_listan_separadas_por_comas(self):
        datos = json.loads((self.carpeta / "cifras_notas.json").read_text(encoding="utf-8"))
        datos["partidas"][0]["cuentas"] = ["11", "12"]
        (self.carpeta / "cifras_notas.json").write_text(json.dumps(datos), encoding="utf-8")
        self.assertEqual(self.nota(self.construir(), 1)["cuentas"], "11, 12")

    def test_la_cuenta_del_hallazgo_puede_ser_mas_corta_que_el_prefijo_de_la_nota(self):
        datos = json.loads((self.carpeta / "cifras_notas.json").read_text(encoding="utf-8"))
        datos["partidas"][1]["cuentas"] = ["130505"]  # más larga que el código del hallazgo?: no, el hallazgo trae 13050501 (más largo)
        datos["partidas"][2]["cuentas"] = ["22050101", "2205010199"]
        (self.carpeta / "cifras_notas.json").write_text(json.dumps(datos), encoding="utf-8")
        res = self.construir()
        self.assertEqual(self.nota(res, 2)["hallazgos"], ["H-P2-02"])
        self.assertEqual(self.nota(res, 3)["hallazgos"], ["H-P2-01"])


class TestPendientes(Base):
    def setUp(self):
        super().setUp()
        self.estado(P2={"estado": "COMPLETADO", "entregables": [P2]}, P4={"insumos": "SIN_INSUMOS", "faltan_minimos": ["Cartera de clientes por edades"]})
        self.papel_p2()
        self.cifras()
        self.cuadre()
        self.balance_ajustado()
        self.notas_docx(juicios=2, no_disponibles=1, por_verificar=1)

    def pendiente(self, res, fragmento):
        return next(p for p in res["pendientes"] if fragmento in p["que_falta"])

    def test_cada_papel_sin_elaborar_es_un_pendiente_con_su_razon_y_si_bloquea(self):
        res = self.construir()
        p9 = self.pendiente(res, "PT-P9")
        self.assertEqual((p9["bloquea"], p9["responsable"], p9["norma"]), ("SÍ", "[NO DISPONIBLE]", "[POR VERIFICAR]"))
        self.assertIn("insumos", p9["por_que"].lower())
        p4 = self.pendiente(res, "PT-P4")
        self.assertEqual(p4["bloquea"], "NO")
        self.assertIn("Cartera de clientes por edades", p4["por_que"])
        self.assertFalse([p for p in res["pendientes"] if "PT-P2" in p["que_falta"]])  # lo elaborado no es pendiente

    def test_un_papel_no_aplica_no_es_pendiente(self):
        self.estado(P8={"estado": "NO_APLICA", "notas": "Sin PPyE."}, P2={"estado": "COMPLETADO", "entregables": [P2]})
        self.assertFalse([p for p in self.construir()["pendientes"] if "PT-P8" in p["que_falta"]])

    def test_los_asientos_propuestos_esperan_la_decision_del_contador(self):
        p = self.pendiente(self.construir(), "asiento PROPUESTO")
        self.assertEqual(p["bloquea"], "SÍ")
        self.assertIn("1 asiento PROPUESTO", p["que_falta"])
        self.assertIn("1 ya aplicado en el balance ajustado preliminar", p["por_que"])
        self.assertIn("La IA propone; el contador decide y firma", p["por_que"])

    def test_el_cuadre_en_revisar_es_un_pendiente_que_bloquea(self):
        p = self.pendiente(self.construir(), "Cuadre de notas")
        self.assertEqual((p["bloquea"], p["que_falta"]), ("SÍ", "Cuadre de notas con 1 punto(s) en REVISAR"))
        self.assertIn("nada se da por terminado sin su OK", p["por_que"])

    def test_los_marcadores_de_las_notas_son_pendientes(self):
        res = self.construir()
        self.assertEqual(self.pendiente(res, "juicios del contador")["bloquea"], "SÍ")
        self.assertIn("2 juicios del contador", self.pendiente(res, "juicios del contador")["que_falta"])
        self.assertEqual(self.pendiente(res, "dato no disponible")["bloquea"], "SÍ")
        self.assertEqual(self.pendiente(res, "norma por verificar")["bloquea"], "NO")

    def test_los_pendientes_que_bloquean_van_primero(self):
        res = self.construir()
        marcas = [p["bloquea"] for p in res["pendientes"]]
        self.assertEqual(marcas, sorted(marcas, key=lambda m: m != "SÍ"))
        self.assertIn("SÍ", marcas)
        self.assertIn("NO", marcas)

    def test_el_complemento_agrega_pendientes_tal_como_vienen(self):
        self.complemento({"pendientes": [{"que_falta": "Acta de la asamblea", "por_que": "Art. 187 del Código de Comercio [POR VERIFICAR]",
                                          "norma": "Art. 187 C.Co.", "responsable": "Secretario", "bloquea": True},
                                         {"que_falta": "Otra cosa", "bloquea": False}]})
        res = self.construir()
        a = self.pendiente(res, "Acta de la asamblea")
        self.assertEqual((a["por_que"], a["norma"], a["responsable"], a["bloquea"]),
                         ("Art. 187 del Código de Comercio [POR VERIFICAR]", "Art. 187 C.Co.", "Secretario", "SÍ"))
        o = self.pendiente(res, "Otra cosa")
        self.assertEqual((o["por_que"], o["norma"], o["responsable"], o["bloquea"]), ("[NO DISPONIBLE]", "[POR VERIFICAR]", "[NO DISPONIBLE]", "NO"))

    def test_el_responsable_del_pendiente_de_un_papel_sale_del_complemento(self):
        self.complemento({"responsables": {"PT-P9": "Contador general"}})
        self.assertEqual(self.pendiente(self.construir(), "PT-P9")["responsable"], "Contador general")

    def test_sin_asientos_propuestos_no_hay_ese_pendiente(self):
        self.balance_ajustado([])
        pt = P.PapelTrabajo("P2", EMPRESA, CORTE, materialidad=100000)
        pt.lectura(archivos=[("Balance", "b.xlsx")], parametros=[("Materialidad (P1)", 100000, "DOCUMENTO: PT-P1")], supuestos=["Signo"],
                   normas=[("NIIF para las Pymes, Sección 11", False)])
        pt.hoja("Pruebas", ["tercero"], [["x"]])
        pt.hallazgo(cuenta="13050501 Clientes", tercero="Cliente Uno", descripcion="Saldo antiguo", valor=2000, norma=None, responsable="Contador")
        pt.control("Suma", esperado=0, obtenido=0, tolerancia=1)
        pt.guardar(self.carpeta / P2)
        self.assertFalse([p for p in self.construir()["pendientes"] if "asiento PROPUESTO" in p["que_falta"]])


class TestExcel(Base):
    def setUp(self):
        super().setUp()
        self.estado(P2={"estado": "COMPLETADO", "entregables": [P2]})
        self.papel_p2()
        self.cifras()
        self.cuadre()
        self.balance_ajustado()
        self.notas_docx(juicios=1)
        self.complemento({"responsables": {"PT-P2": "=HYPERLINK(1)"}})
        self.res = self.construir()
        self.ruta = self.tmp / "Indice_Expediente_Cierre_2026.xlsx"
        I.escribir_indice(self.res, self.ruta)
        self.wb = openpyxl.load_workbook(self.ruta)

    def test_trae_las_tres_hojas_del_metodo_y_pasa_el_verificador_de_entregables(self):
        self.assertEqual(self.wb.sheetnames, ["Indice", "Referencias_cruzadas", "Pendientes_para_presentar"])
        self.assertEqual(V.verificar(self.ruta)["errores"], [])

    def test_cada_hoja_lleva_titulo_corte_y_la_leyenda_del_metodo(self):
        for ws in self.wb:
            self.assertEqual(ws["A4"].value, P.LEYENDA_IA, ws.title)
            self.assertIn("Corte: 2026-12-31", ws["A3"].value)
        self.assertIn("NIT 900000001-2", self.wb["Indice"]["A2"].value)

    def test_las_columnas_son_las_del_curso(self):
        self.assertEqual([c.value for c in self.wb["Indice"][6]][:9],
                         ["N.°", "Papel de trabajo", "Referencia", "Responsable (cargo, según las políticas)", "Estado", "Ubicación (nombre de archivo esperado)",
                          "Hallazgos relacionados", "Notas relacionadas", "Observación"])
        self.assertEqual([c.value for c in self.wb["Referencias_cruzadas"][6]][:6],
                         ["Nota", "Título", "Cuentas", "Papel de trabajo que la soporta", "Hallazgos", "Resultado del cuadre (OK/REVISAR)"])
        self.assertEqual([c.value for c in self.wb["Pendientes_para_presentar"][6]][:5],
                         ["Qué falta", "Por qué (norma o numeral de política)", "Norma", "Responsable (cargo)", "¿Bloquea la presentación?"])

    def test_el_indice_trae_una_fila_por_papel_con_sus_listas_separadas_por_comas(self):
        ws = self.wb["Indice"]
        filas = {ws.cell(r, 3).value: [ws.cell(r, j).value for j in range(1, 10)] for r in range(7, 7 + 19)}
        self.assertEqual(list(filas), REFS)
        p2 = filas["PT-P2"]
        self.assertEqual((p2[0], p2[1], p2[4], p2[5], p2[6], p2[7]), (2, "Depuración de saldos", "ELABORADO", P2, "H-P2-01, H-P2-02", "2, 3, 4"))

    def test_un_responsable_que_empieza_por_igual_queda_como_texto(self):
        celda = self.wb["Indice"]["D8"]
        self.assertEqual((celda.value, celda.data_type), ("=HYPERLINK(1)", "s"))

    def test_las_referencias_y_los_pendientes_se_escriben_completos(self):
        ws = self.wb["Referencias_cruzadas"]
        self.assertEqual([ws.cell(r, 1).value for r in range(7, 12)], ["1", "2", "3", "4", "5"])
        self.assertEqual(ws["F8"].value, "REVISAR")
        pend = self.wb["Pendientes_para_presentar"]
        self.assertEqual(pend["A7"].value, self.res["pendientes"][0]["que_falta"])
        self.assertEqual(pend["E7"].value, "SÍ")

    def test_si_no_hay_notas_la_hoja_de_referencias_lo_dice(self):
        (self.carpeta / "cifras_notas.json").unlink()
        ruta = self.tmp / "sin_notas.xlsx"
        I.escribir_indice(self.construir(), ruta)
        self.assertEqual(openpyxl.load_workbook(ruta)["Referencias_cruzadas"]["A7"].value, "[NO DISPONIBLE]: no hay cifras_notas.json")

    def test_si_no_hay_pendientes_la_hoja_lo_dice(self):
        res = dict(self.res, pendientes=[])
        ruta = self.tmp / "sin_pend.xlsx"
        I.escribir_indice(res, ruta)
        self.assertEqual(openpyxl.load_workbook(ruta)["Pendientes_para_presentar"]["A7"].value, "Ningún pendiente registrado")

    def test_las_reglas_de_clasificacion_quedan_escritas_bajo_la_tabla(self):
        ws = self.wb["Indice"]
        textos = " ".join(str(c.value) for r in ws.iter_rows(min_row=27) for c in r if c.value)
        self.assertIn("ELABORADO: el papel existe en la carpeta", textos)
        self.assertIn("BLOQUEA PRESENTACIÓN", textos)
        self.assertIn("PT-P9", textos)

    def test_el_archivo_final_se_reemplaza_completo_y_no_deja_temporales(self):
        self.ruta.write_text("viejo", encoding="utf-8")
        I.escribir_indice(self.res, self.ruta)
        self.assertEqual(openpyxl.load_workbook(self.ruta).sheetnames, ["Indice", "Referencias_cruzadas", "Pendientes_para_presentar"])
        self.assertEqual([p.name for p in self.tmp.glob(".*")], [])
        self.assertFalse([p for p in self.tmp.iterdir() if p.name.startswith(("tmp", "indice_tmp"))])


class TestCasosBorde(Base):
    """Los datos reales no vienen limpios: archivos dañados, textos de terceros, estados a medias. El índice avisa y sigue; nunca inventa."""

    def setUp(self):
        super().setUp()
        self.estado(P2={"estado": "COMPLETADO", "entregables": [P2], "hallazgos": 2})
        self.papel_p2()
        self.cifras()
        self.cuadre()

    def avisos(self, res):
        return [a["codigo"] for a in res["avisos"]]

    def pendiente(self, res, fragmento):
        return next(p for p in res["pendientes"] if fragmento in p["que_falta"])

    def nota(self, res, n):
        return next(r for r in res["referencias"] if r["nota"] == str(n))

    def todo_el_texto(self, ruta):
        wb = openpyxl.load_workbook(ruta)
        return "\n".join(str(c.value) for ws in wb for fila in ws.iter_rows() for c in fila if c.value is not None)

    # ---- insumos nuevos
    def test_un_papel_con_insumos_nuevos_sigue_elaborado_pero_queda_pendiente_de_reejecutar(self):
        self.estado(P2={"estado": "COMPLETADO", "entregables": [P2], "hallazgos": 2, "reejecutar": True})
        res = self.construir()
        f = self.fila(res, "PT-P2")
        self.assertEqual(f["estado"], "ELABORADO")
        self.assertIn("Cambiaron los insumos desde que se elaboró: conviene volver a correr el módulo.", f["observacion"])
        p = self.pendiente(res, f"PT-P2 {I.NOMBRE_PAPEL['PT-P2']}: volver a correr el módulo")
        self.assertEqual((p["bloquea"], p["por_que"]), ("NO", "Cambiaron los insumos después de elaborar el papel: conviene volver a correr el módulo."))

    def test_un_papel_que_bloquea_la_presentacion_y_debe_reejecutarse_bloquea(self):
        nombre = "PT-P9_Revision_Final_Cierre_ALFA_SINTETICA.xlsx"
        self.archivo_vacio(nombre)
        self.estado(P9={"estado": "COMPLETADO", "entregables": [nombre], "reejecutar": True})
        res = self.construir()
        self.assertEqual(self.pendiente(res, f"PT-P9 {I.NOMBRE_PAPEL['PT-P9']}: volver a correr el módulo")["bloquea"], "SÍ")

    # ---- archivos dañados o con otra estructura
    def test_un_cuadre_ilegible_se_avisa_y_se_trata_como_si_no_se_hubiera_corrido(self):
        (self.carpeta / "salida_cuadre.json").write_text("{roto", encoding="utf-8")
        res = self.construir()
        self.assertIn("CUADRE_ILEGIBLE", self.avisos(res))
        self.assertIn("SIN_CUADRE", self.avisos(res))
        self.assertEqual(self.fila(res, "CUADRE")["estado"], "BLOQUEA PRESENTACIÓN")
        self.assertEqual([r["cuadre"] for r in res["referencias"]], ["[NO DISPONIBLE]"] * 4 + ["NO APLICA"])

    def test_un_cuadre_que_no_es_un_objeto_json_se_trata_como_sin_cuadre(self):
        (self.carpeta / "salida_cuadre.json").write_text("[1, 2]", encoding="utf-8")
        res = self.construir()
        self.assertIn("SIN_CUADRE", self.avisos(res))
        self.assertNotIn("CUADRE_ILEGIBLE", self.avisos(res))

    def test_si_el_cuadre_no_trae_el_conteo_de_revisar_se_cuenta_desde_sus_notas(self):
        (self.carpeta / "salida_cuadre.json").write_text(json.dumps({"notas": {"1": {"estado": "REVISAR"}, "2": {"estado": "OK"}}}), encoding="utf-8")
        f = self.fila(self.construir(), "CUADRE")
        self.assertEqual(f["estado"], "BLOQUEA PRESENTACIÓN")
        self.assertIn("Resultado del cuadre: 1 punto(s) en REVISAR.", f["observacion"])

    def test_un_conteo_de_revisar_que_no_es_numero_no_se_toma_por_cero_ni_por_uno(self):
        (self.carpeta / "salida_cuadre.json").write_text(json.dumps({"revisar": True, "notas": {"1": {"estado": "OK"}}}), encoding="utf-8")
        f = self.fila(self.construir(), "CUADRE")
        self.assertEqual(f["estado"], "ELABORADO")
        self.assertIn("Resultado del cuadre: TODO CUADRA.", f["observacion"])

    def test_unas_cifras_ilegibles_se_avisan_y_no_se_inventan_notas(self):
        (self.carpeta / "cifras_notas.json").write_text("{roto", encoding="utf-8")
        res = self.construir()
        self.assertEqual(res["referencias"], [])
        self.assertIn("CIFRAS_ILEGIBLES", self.avisos(res))
        self.assertIn("SIN_CIFRAS_NOTAS", self.avisos(res))
        self.assertEqual(self.fila(res, "PT-P2")["notas"], [])

    def test_las_cuentas_de_una_nota_pueden_venir_como_texto(self):
        datos = json.loads((self.carpeta / "cifras_notas.json").read_text(encoding="utf-8"))
        datos["partidas"][0]["cuentas"] = "11; 12, 13"
        (self.carpeta / "cifras_notas.json").write_text(json.dumps(datos), encoding="utf-8")
        self.assertEqual(self.nota(self.construir(), 1)["cuentas"], "11, 12, 13")

    def test_un_papel_ilegible_se_avisa_y_no_se_inventan_sus_hallazgos(self):
        (self.carpeta / P2).write_text("no es un excel", encoding="utf-8")
        res = self.construir()
        f = self.fila(res, "PT-P2")
        self.assertEqual((f["estado"], f["hallazgos"]), ("ELABORADO", []))
        self.assertIn("No se pudieron leer sus hallazgos", f["observacion"])
        self.assertIn("ARCHIVO_ILEGIBLE", self.avisos(res))

    def test_lo_que_esta_en_carpetas_ocultas_no_cuenta_como_version_del_papel(self):
        oculta = self.carpeta / ".versiones"
        oculta.mkdir()
        shutil.copy(self.carpeta / P2, oculta / "PT-P2_Depuracion_Saldos_ALFA_SINTETICA_viejo.xlsx")
        res = self.construir()
        self.assertEqual(self.fila(res, "PT-P2")["ubicacion"], P2)
        self.assertNotIn("VARIAS_VERSIONES", self.avisos(res))

    # ---- notas a los estados financieros
    def test_los_datos_pendientes_de_las_notas_se_cuentan_y_bloquean(self):
        self.notas_docx(pendientes=3)
        res = self.construir()
        self.assertIn("3 datos pendientes de completar", self.fila(res, "NOTAS")["observacion"])
        p = self.pendiente(res, "datos pendientes")
        self.assertEqual((p["que_falta"], p["bloquea"]), ("3 datos pendientes en las notas", "SÍ"))

    def test_un_marcador_en_una_celda_combinada_se_cuenta_una_sola_vez(self):
        import docx
        d = docx.Document()
        t = d.add_table(rows=1, cols=2)
        t.cell(0, 0).merge(t.cell(0, 1)).text = "Valor [NO DISPONIBLE]"
        d.save(self.carpeta / NOTAS)
        self.assertIn("1 dato no disponible", self.fila(self.construir(), "NOTAS")["observacion"])

    # ---- estados del módulo que no cuadran con la carpeta
    def test_un_modulo_pendiente_o_en_curso_con_archivo_pide_confirmar_que_este_completo(self):
        for estado in ("PENDIENTE", "EN_CURSO", "BLOQUEADO"):
            self.estado(P2={"estado": estado, "entregables": [P2], "notas": "x"})
            f = self.fila(self.construir(), "PT-P2")
            self.assertEqual(f["estado"], "ELABORADO", estado)
            self.assertIn(f"El estado del módulo es {estado}: confirme que el archivo esté completo.", f["observacion"])

    def test_las_notas_en_curso_no_piden_confirmar_porque_las_arma_el_mismo_modulo_que_corre_este_indice(self):
        """M9 corre este script antes de registrar su estado, así que se ve a sí mismo EN_CURSO en todas las corridas: pedirle al contador que
        confirme que el archivo esté completo dejaría en el índice entregado una frase que ya no es cierta. Con otro estado sí se pide."""
        import docx
        docx.Document().save(self.carpeta / NOTAS)
        self.estado(M9={"estado": "EN_CURSO"})
        f = self.fila(self.construir(), "NOTAS")
        self.assertEqual(f["estado"], "ELABORADO")
        self.assertNotIn("El estado del módulo es", f["observacion"])
        for estado in ("PENDIENTE", "BLOQUEADO"):
            self.estado(M9={"estado": estado, "notas": "x"})
            self.assertIn(f"El estado del módulo es {estado}: confirme que el archivo esté completo.", self.fila(self.construir(), "NOTAS")["observacion"])

    def test_un_modulo_no_aplica_con_archivo_en_la_carpeta_se_avisa_y_no_se_oculta_el_archivo(self):
        self.estado(P2={"estado": "NO_APLICA", "notas": "Sin saldos que depurar."})
        res = self.construir()
        f = self.fila(res, "PT-P2")
        self.assertEqual((f["estado"], f["ubicacion"]), ("ELABORADO", P2))
        self.assertIn("figura como NO_APLICA (Sin saldos que depurar) pero hay un archivo del papel: confirme cuál de los dos vale.", f["observacion"])
        self.assertIn("NO_APLICA_CON_ARCHIVO", self.avisos(res))

    def test_un_modulo_que_no_figura_en_estado_json_queda_pendiente_y_lo_dice(self):
        datos = json.loads((self.carpeta / "estado.json").read_text(encoding="utf-8"))
        del datos["modulos"]["P5"]
        (self.carpeta / "estado.json").write_text(json.dumps(datos), encoding="utf-8")
        f = self.fila(self.construir(), "PT-P5")
        self.assertEqual(f["estado"], "PENDIENTE")
        self.assertIn("El módulo P5 no figura en estado.json.", f["observacion"])

    def test_un_modulo_bloqueado_dice_el_motivo_sin_duplicar_el_punto(self):
        self.estado(P5={"estado": "BLOQUEADO", "notas": "Falta la cartera"}, P6={"estado": "BLOQUEADO", "notas": "Falta el inventario."})
        res = self.construir()
        self.assertEqual(self.fila(res, "PT-P5")["observacion"], "Bloqueado: Falta la cartera.")
        self.assertEqual(self.fila(res, "PT-P6")["observacion"], "Bloqueado: Falta el inventario.")

    def test_un_modulo_en_curso_o_con_insumos_parciales_sin_archivo_lo_dice(self):
        self.estado(P5={"estado": "EN_CURSO"}, P6={"insumos": "PARCIAL", "faltan_requeridos": ["Política de inventarios"]})
        res = self.construir()
        self.assertEqual(self.fila(res, "PT-P5")["observacion"], "El módulo P5 está en curso.")
        self.assertEqual(self.fila(res, "PT-P6")["observacion"], "Insumos parciales (faltan: Política de inventarios); falta correr el módulo P6.")

    def test_un_papel_parcial_del_que_depende_presentar_bloquea(self):
        nombre = "PT-P9_Revision_Final_Cierre_ALFA_SINTETICA.xlsx"
        self.archivo_vacio(nombre)
        self.estado(P9={"estado": "PARCIAL", "entregables": [nombre], "notas": "Faltan los hechos posteriores."})
        res = self.construir()
        self.assertEqual(self.fila(res, "PT-P9")["estado"], "BLOQUEA PRESENTACIÓN")
        self.assertEqual(self.pendiente(res, "PT-P9")["bloquea"], "SÍ")

    # ---- pendientes y resumen
    def test_los_hallazgos_presuntos_esperan_la_decision_del_contador_sin_bloquear(self):
        p = self.pendiente(self.construir(), "PRESUNTA")
        self.assertEqual((p["que_falta"], p["bloquea"]), ("1 hallazgo PRESUNTA sin decisión del contador", "NO"))
        self.assertIn("La IA propone; el contador decide y firma.", p["por_que"])

    def test_sin_balance_ajustado_el_pendiente_de_asientos_dice_que_ninguno_se_aplico(self):
        p = self.pendiente(self.construir(), "asiento PROPUESTO")
        self.assertEqual(p["que_falta"], "1 asiento PROPUESTO sin decisión del contador")
        self.assertIn("ninguno aplicado: no hay balance ajustado", p["por_que"])

    def test_el_resumen_dice_en_singular_y_plural_lo_que_el_contador_debe_decidir(self):
        res = self.construir()
        lineas, _ = I.resumen(res, "x.xlsx")
        self.assertEqual(lineas[3], "El contador debe decidir: 1 asiento PROPUESTO; 1 hallazgo PRESUNTA; 1 punto del cuadre en REVISAR")
        self.notas_docx(juicios=2)
        lineas, _ = I.resumen(self.construir(), "x.xlsx")
        self.assertEqual(lineas[3], "El contador debe decidir: 1 asiento PROPUESTO; 1 hallazgo PRESUNTA; 2 juicios del contador en las notas; "
                                    "1 punto del cuadre en REVISAR")

    def test_el_resumen_sin_decisiones_pendientes_lo_dice(self):
        res = {"anio": "2026", "filas": [], "pendientes": [], "avisos": [], "decisiones": {"asientos": 0, "presuntas": 0, "juicios": 0, "revisar": 0}}
        lineas, datos = I.resumen(res, "x.xlsx")
        self.assertEqual(lineas, ["Papeles elaborados: 0 de 0", "Pendientes: 0 (0 bloquean la presentación)", "Bloquean la presentación: ninguno",
                                  "El contador debe decidir: nada registrado todavía", "Archivo: x.xlsx"])
        self.assertEqual((datos["elaborados"], datos["bloquean"], datos["pendientes"], datos["avisos"]), ([], [], [], []))

    def test_el_resumen_cuenta_los_pendientes_que_bloquean_y_lista_cada_papel_una_vez(self):
        res = {"anio": "2026", "filas": [{"ref": "A", "estado": "ELABORADO"}, {"ref": "B", "estado": "PENDIENTE"}, {"ref": "C", "estado": "ELABORADO"}],
               "pendientes": [{"ref": "B", "que_falta": "x", "bloquea": "SÍ"}, {"ref": "B", "que_falta": "y", "bloquea": "SÍ"}, {"ref": "Z", "que_falta": "z", "bloquea": "NO"}],
               "avisos": [{"codigo": "X", "mensaje": "m"}], "decisiones": {"asientos": 2, "presuntas": 0, "juicios": 1, "revisar": 0}}
        lineas, datos = I.resumen(res, "x.xlsx")
        self.assertEqual(lineas, ["Papeles elaborados: 2 de 3 (A, C)", "Pendientes: 3 (2 bloquean la presentación)", "Bloquean la presentación: B",
                                  "El contador debe decidir: 2 asientos PROPUESTO; 1 juicio del contador en las notas",
                                  "Archivo: x.xlsx (1 aviso del armado al pie de la hoja Indice)"])
        self.assertEqual((datos["elaborados"], datos["bloquean"], datos["pendientes"], datos["avisos"]), (["A", "C"], ["B"], ["x", "y", "z"], ["X: m"]))
        res["pendientes"] = res["pendientes"][:1]
        self.assertEqual(I.resumen(res, "x.xlsx")[0][1], "Pendientes: 1 (1 bloquea la presentación)")

    # ---- complemento
    def test_el_complemento_puede_declarar_que_papel_soporta_una_nota(self):
        self.complemento({"soportes": {"1": ["PT-P7b"], "5": ["PT-P1"]}})
        res = self.construir()
        self.assertEqual((self.nota(res, 1)["papeles"], self.nota(res, 1)["hallazgos"]), (["PT-P7b"], []))
        self.assertEqual(self.nota(res, 5)["papeles"], ["PT-P1"])  # una nota sin cifras de balance también puede tener soporte
        self.assertEqual((self.fila(res, "PT-P7b")["notas"], self.fila(res, "PT-P1")["notas"]), (["1"], ["5"]))

    def test_un_soporte_declarado_se_suma_a_los_que_salen_de_los_hallazgos(self):
        self.complemento({"soportes": {"3": ["PT-P7b"]}})
        self.assertEqual(self.nota(self.construir(), 3)["papeles"], ["PT-P2", "PT-P7b"])

    def test_un_soporte_que_no_es_una_lista_se_ignora(self):
        self.complemento({"soportes": {"1": "PT-P7b"}})
        res = self.construir()
        self.assertEqual(self.nota(res, 1)["papeles"], [])
        self.assertEqual(self.fila(res, "PT-P7b")["notas"], [])

    def test_un_complemento_con_tipos_equivocados_se_avisa_y_se_ignora_clave_por_clave(self):
        self.complemento({"responsables": ["PT-P2"], "bloquean": {"PT-P1": 1}, "soportes": ["x"], "pendientes": "nada"})
        res = self.construir()
        self.assertEqual(self.avisos(res).count("COMPLEMENTO_INVALIDO"), 4)
        self.assertEqual(self.fila(res, "PT-P2")["responsable"], "[NO DISPONIBLE]")
        self.assertEqual(self.fila(res, "PT-P9")["estado"], "BLOQUEA PRESENTACIÓN")  # sin lista propia rige la de siempre

    def test_un_complemento_que_no_es_un_objeto_se_avisa(self):
        self.complemento(["PT-P2"])
        self.assertIn("COMPLEMENTO_INVALIDO", self.avisos(self.construir()))

    def test_un_pendiente_del_complemento_sin_que_falta_se_ignora_y_se_avisa(self):
        self.complemento({"pendientes": [{"por_que": "sin título"}, "texto suelto", {"que_falta": "Sí cuenta", "bloquea": "sí"}]})
        res = self.construir()
        self.assertEqual(self.avisos(res).count("COMPLEMENTO_INVALIDO"), 2)
        self.assertEqual(self.pendiente(res, "Sí cuenta")["bloquea"], "SÍ")

    def test_el_campo_bloquea_del_complemento_acepta_si_no_y_booleanos_y_lo_demas_queda_no_disponible(self):
        valores = {"a": "Sí", "b": "si", "c": "TRUE", "d": True, "e": "No", "f": "false", "g": False, "h": "tal vez", "i": None}
        self.complemento({"pendientes": [{"que_falta": k, "bloquea": v} for k, v in valores.items()]})
        res = self.construir()
        esperado = {"a": "SÍ", "b": "SÍ", "c": "SÍ", "d": "SÍ", "e": "NO", "f": "NO", "g": "NO", "h": "[NO DISPONIBLE]", "i": "[NO DISPONIBLE]"}
        self.assertEqual({k: next(p for p in res["pendientes"] if p["que_falta"] == k)["bloquea"] for k in valores}, esperado)

    # ---- textos de terceros en el Excel
    def test_los_textos_de_terceros_no_rompen_el_excel_ni_cuelan_marcadores_ajenos(self):
        self.inventario([{"ruta_rel": f"Fichas/Ficha {RAYA} version [BORRADOR].docx", "tipo": "ficha_empresa"}])
        self.complemento({"responsables": {"PT-P2": f"Contador {RAYA} general [A REVISAR]"},
                          "pendientes": [{"que_falta": "Acta {FECHA}", "por_que": "Art. 1 [POR VERIFICAR] [OTRO]", "norma": "N", "responsable": "R", "bloquea": True}]})
        ruta = self.tmp / "i.xlsx"
        I.escribir_indice(self.construir(), ruta)
        self.assertEqual(V.verificar(ruta)["errores"], [])
        todo = self.todo_el_texto(ruta)
        self.assertNotIn(RAYA, todo)
        self.assertIn("Fichas/Ficha - version (BORRADOR).docx", todo)
        self.assertIn("Contador - general (A REVISAR)", todo)
        self.assertIn("Acta (FECHA)", todo)
        self.assertIn("Art. 1 [POR VERIFICAR] (OTRO)", todo)  # el marcador oficial se conserva

    def test_un_texto_con_caracteres_de_control_no_tumba_la_escritura(self):
        self.complemento({"responsables": {"PT-P2": "Contador\x07 general\x0c"}})
        ruta = self.tmp / "i.xlsx"
        I.escribir_indice(self.construir(), ruta)
        self.assertEqual(openpyxl.load_workbook(ruta)["Indice"]["D8"].value, "Contador general")

    def test_los_estados_llevan_su_color_en_la_hoja_indice(self):
        ruta = self.tmp / "i.xlsx"
        I.escribir_indice(self.construir(), ruta)
        ws = openpyxl.load_workbook(ruta)["Indice"]
        self.assertEqual((ws["E8"].value, ws["E8"].fill.fgColor.rgb[-6:]), ("ELABORADO", "C6E0B4"))
        self.assertEqual((ws["E7"].value, ws["E7"].fill.fgColor.rgb[-6:]), ("PENDIENTE", "FFF2CC"))
        self.assertEqual((ws["E16"].value, ws["E16"].fill.fgColor.rgb[-6:]), ("BLOQUEA PRESENTACIÓN", "F8CBAD"))

    def test_una_ruta_de_salida_que_es_una_carpeta_o_no_es_xlsx_se_rechaza(self):
        res = self.construir()
        with self.assertRaisesRegex(ValueError, "carpeta"):
            I.escribir_indice(res, self.tmp)
        with self.assertRaisesRegex(ValueError, r"\.xlsx"):
            I.escribir_indice(res, self.tmp / "indice.txt")
        self.assertEqual([p.name for p in self.tmp.iterdir() if p.is_file()], [])


class TestAnioYCli(Base):
    def setUp(self):
        super().setUp()
        self.estado(P2={"estado": "COMPLETADO", "entregables": [P2]})
        self.papel_p2()

    def correr(self, *args):
        salida = io.StringIO()
        with contextlib.redirect_stdout(salida), contextlib.redirect_stderr(salida):
            codigo = I.main([str(a) for a in args])
        return codigo, salida.getvalue()

    def test_el_anio_sale_del_corte_de_los_papeles_si_no_se_indica(self):
        self.assertEqual(I.construir(self.carpeta)["anio"], "2026")

    def test_el_anio_indicado_manda_sobre_el_corte(self):
        self.assertEqual(I.construir(self.carpeta, anio=2025)["anio"], "2025")

    def test_sin_papeles_ni_cifras_ni_anio_pide_el_anio(self):
        (self.carpeta / P2).unlink()
        with self.assertRaisesRegex(ValueError, "indique el año"):
            I.construir(self.carpeta)

    def test_el_anio_sale_del_corte_de_las_cifras_cuando_no_hay_papeles(self):
        (self.carpeta / P2).unlink()
        self.cifras(corte="2025-12-31")
        self.assertEqual(I.construir(self.carpeta)["anio"], "2025")

    def test_un_anio_que_no_es_de_cuatro_digitos_se_rechaza(self):
        with self.assertRaisesRegex(ValueError, "año"):
            I.construir(self.carpeta, anio="26")

    def test_una_carpeta_sin_estado_json_se_rechaza(self):
        vacia = self.tmp / "vacia"
        vacia.mkdir()
        with self.assertRaisesRegex(ValueError, "estado.json"):
            I.construir(vacia, anio=2026)

    def test_cli_escribe_el_excel_en_la_carpeta_de_la_empresa_y_resume_en_cinco_lineas(self):
        codigo, texto = self.correr(self.carpeta, "--anio", "2026")
        self.assertEqual(codigo, 0, texto)
        destino = self.carpeta / "Indice_Expediente_Cierre_2026.xlsx"
        self.assertTrue(destino.is_file())
        lineas = texto.strip().split("\n")
        self.assertEqual(len(lineas), 5, texto)
        self.assertTrue(lineas[0].startswith("Papeles elaborados: 1 de 19 (PT-P2)"), lineas[0])
        self.assertTrue(lineas[1].startswith("Pendientes: "), lineas[1])
        self.assertTrue(lineas[2].startswith("Bloquean la presentación: "), lineas[2])
        self.assertIn("PT-P9", lineas[2])
        self.assertTrue(lineas[3].startswith("El contador debe decidir: "), lineas[3])
        self.assertTrue(lineas[4].startswith(f"Archivo: {destino}"), lineas[4])
        self.assertIn("avisos del armado", lineas[4])  # hay avisos (sin inventario, sin cuadre...): quedan al pie de la hoja Indice
        self.assertNotIn(RAYA, texto)

    def test_cli_respeta_la_ruta_de_salida_y_no_pisa_otro_archivo_de_la_carpeta(self):
        salida = self.tmp / "otra" / "mi_indice.xlsx"
        codigo, texto = self.correr(self.carpeta, "--anio", "2026", "--salida", salida)
        self.assertEqual(codigo, 0, texto)
        self.assertTrue(salida.is_file())
        self.assertFalse((self.carpeta / "Indice_Expediente_Cierre_2026.xlsx").exists())

    def test_cli_usa_las_rutas_indicadas_para_cifras_cuadre_y_complemento(self):
        otra = self.tmp / "otros"
        otra.mkdir()
        (otra / "c.json").write_text(json.dumps({"partidas": [{"id": "9", "nota": 9, "concepto": "Una nota", "estado": "situacion", "naturaleza": "debito",
                                                              "cuentas": ["13"], "total_nota": 1}]}), encoding="utf-8")
        (otra / "q.json").write_text(json.dumps({"resultado": "TODO CUADRA", "revisar": 0, "notas": {"9": {"estado": "OK"}}}), encoding="utf-8")
        (otra / "x.json").write_text(json.dumps({"responsables": {"PT-P2": "Jefe contable"}}), encoding="utf-8")
        salida = self.tmp / "i.xlsx"
        codigo, texto = self.correr(self.carpeta, "--anio", "2026", "--cifras", otra / "c.json", "--cuadre", otra / "q.json",
                                    "--complemento", otra / "x.json", "--salida", salida)
        self.assertEqual(codigo, 0, texto)
        wb = openpyxl.load_workbook(salida)
        self.assertEqual((wb["Referencias_cruzadas"]["A7"].value, wb["Referencias_cruzadas"]["F7"].value), ("9", "OK"))
        self.assertEqual(wb["Indice"]["D8"].value, "Jefe contable")

    def test_cli_usa_el_inventario_indicado(self):
        otro = self.tmp / "otro_inv.json"
        otro.write_text(json.dumps({"archivos": [{"id": "A1", "empresa_nit": "900000001", "ruta_rel": "Fichas/F.docx", "tipo": "ficha_empresa"}]}), encoding="utf-8")
        salida = self.tmp / "i.xlsx"
        self.assertEqual(self.correr(self.carpeta, "--anio", "2026", "--inventario", otro, "--salida", salida)[0], 0)
        ws = openpyxl.load_workbook(salida)["Indice"]
        self.assertEqual((ws["C23"].value, ws["F23"].value), ("FICHA", "Fichas/F.docx"))

    def test_cli_con_una_salida_que_es_carpeta_sale_con_2_y_no_escribe_nada(self):
        codigo, texto = self.correr(self.carpeta, "--anio", "2026", "--salida", self.tmp)
        self.assertEqual(codigo, 2)
        self.assertIn("carpeta", texto)
        self.assertEqual([p.name for p in self.tmp.iterdir() if p.is_file()], [])

    def test_cli_si_el_excel_no_cumple_las_reglas_sale_con_2_y_lo_dice(self):
        with mock.patch.object(I, "escribir_indice", side_effect=ValueError("El entregable no cumple las reglas del método")):
            codigo, texto = self.correr(self.carpeta, "--anio", "2026")
        self.assertEqual(codigo, 2)
        self.assertTrue(texto.startswith("ERROR: El entregable no cumple"), texto)

    def test_cli_json(self):
        codigo, texto = self.correr(self.carpeta, "--anio", "2026", "--json")
        self.assertEqual(codigo, 0, texto)
        datos = json.loads(texto)
        self.assertEqual(sorted(datos), ["anio", "archivo", "avisos", "bloquean", "elaborados", "pendientes", "total_papeles"])
        self.assertEqual((datos["anio"], datos["elaborados"], datos["total_papeles"]), ("2026", ["PT-P2"], 19))
        self.assertIn("PT-P9", datos["bloquean"])

    def test_cli_carpeta_inexistente_o_sin_estado_sale_con_2(self):
        codigo, texto = self.correr(self.tmp / "no_existe", "--anio", "2026")
        self.assertEqual(codigo, 2)
        self.assertTrue(texto.startswith("ERROR: "), texto)
        vacia = self.tmp / "vacia"
        vacia.mkdir()
        self.assertEqual(self.correr(vacia, "--anio", "2026")[0], 2)

    def test_cli_sin_anio_deducible_sale_con_2_y_lo_pide(self):
        (self.carpeta / P2).unlink()
        codigo, texto = self.correr(self.carpeta)
        self.assertEqual(codigo, 2)
        self.assertIn("indique el año", texto)

    def test_cli_nunca_modifica_los_papeles_ni_el_estado(self):
        antes = {p.name: p.read_bytes() for p in self.carpeta.iterdir()}
        self.assertEqual(self.correr(self.carpeta, "--anio", "2026")[0], 0)
        despues = {p.name: p.read_bytes() for p in self.carpeta.iterdir() if p.name != "Indice_Expediente_Cierre_2026.xlsx"}
        self.assertEqual(antes, despues)


if __name__ == "__main__":
    unittest.main(verbosity=2)
