# -*- coding: utf-8 -*-
"""Pruebas de scripts/recepcion.py.

Todos los datos son SINTETICOS e inventados para la prueba (empresas ALFA y BETA SINTETICA,
NIT 900000001 y 900000002). No se usa ningun dato real ni del curso.
"""
import copy
import hashlib
import importlib.util
import json
import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))

import docx
import openpyxl

import recepcion as R

# Lo que la prueba de los PDF necesita del equipo: reportlab para CREAR el PDF de ejemplo (solo lo usan las pruebas) y pypdf o pdftotext para LEERLO.
# Sin ellos esas pruebas se saltan, en vez de fallar por algo que no es del pipeline.
HAY_REPORTLAB = importlib.util.find_spec("reportlab") is not None
HAY_LECTOR_DE_PDF = bool(shutil.which("pdftotext")) or importlib.util.find_spec("pypdf") is not None

NIT_A, DV_A, RAZ_A = "900000001", "2", "ALFA SINTETICA S.A.S."
NIT_B, DV_B, RAZ_B = "900000002", "1", "BETA SINTETICA S.A.S."
MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto",
         "Septiembre", "Octubre", "Noviembre", "Diciembre"]


def xlsx(ruta, hojas):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for nombre, filas in hojas.items():
        ws = wb.create_sheet(nombre)
        for f in filas:
            ws.append(f)
    wb.save(ruta)


def word(ruta, parrafos):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    d = docx.Document()
    for p in parrafos:
        d.add_paragraph(p)
    d.save(ruta)


def titulo(raz, nit, dv, texto):
    return [[raz], [f"NIT {nit[:3]}.{nit[3:6]}.{nit[6:]}-{dv}"], [texto], []]


def arbol_hash(raiz, excluir=("_Cierre_Salidas",)):
    h = {}
    for p in sorted(Path(raiz).rglob("*")):
        if p.is_file() and not any(e in p.parts for e in excluir):
            h[str(p.relative_to(raiz))] = hashlib.sha1(p.read_bytes()).hexdigest()
    return h


def construir_carpeta(raiz):
    """Carpeta mezclada: dos empresas, ruido, duplicado y un archivo sin identificar."""
    t = titulo(RAZ_A, NIT_A, DV_A, "Balance de prueba por terceros a 31/12/2026")
    enc_bal = ["Código cuenta contable", "Nombre cuenta contable", "Identificación tercero",
               "Nombre tercero", "Saldo inicial", "Movimiento débito", "Movimiento crédito", "Saldo final"]
    xlsx(raiz / "Balance de prueba por terceros dic 2026.xlsx", {"Balance": t + [enc_bal,
         ["11050501", "Caja general", "", "", 0, 100, 0, 100],
         ["22050101", "Proveedores nacionales", "800197268", "Proveedor Uno", 0, 0, 100, -100]]})
    xlsx(raiz / "Cartera por edades.xlsx", {"Cartera": titulo(RAZ_A, NIT_A, DV_A, "Cartera por edades al 31/12/2026") +
         [["Cliente", "NIT", "Factura", "Fecha factura", "Fecha vencimiento", "Sin vencer", "1-30", "31-60",
           "61-90", "91-180", "181-360", "Más de 360", "Total cartera"],
          ["Cliente Uno", "800197268", "F-1", "2026-01-10", "2026-02-10", 0, 0, 0, 0, 500, 0, 0, 500]]})
    (raiz / "copia").mkdir()
    shutil.copy(raiz / "Cartera por edades.xlsx", raiz / "copia" / "Cartera por edades (1).xlsx")
    xlsx(raiz / "Estado de resultados mensual 2026.xlsx", {"ER": titulo(RAZ_A, NIT_A, DV_A, "Estado de resultados 2026") +
         [["Código", "Cuenta"] + MESES + ["Total"], ["4135", "Ingresos"] + [10] * 12 + [120]]})
    word(raiz / "Politica contable deterioro de cartera.docx", [
        "POL-03 Política contable de cuentas por cobrar y deterioro", RAZ_A,
        "Esta política aplica a la cartera de clientes. El deterioro se reconoce con la Sección 11 de la NIIF para las Pymes."])
    xlsx(raiz / "Libro de bancos marzo 2026.xlsx", {"Libro": titulo(RAZ_A, NIT_A, DV_A, "Libro de bancos cuenta corriente, marzo de 2026") +
         [["Fecha", "Comprobante", "Tercero", "Concepto", "Débito", "Crédito", "Saldo"],
          ["2026-03-02", "CE-1", "Proveedor Uno", "Pago", 0, 100, 900]]})
    xlsx(raiz / "Extracto bancario marzo 2026.xlsx", {"Extracto": [["Extracto bancario"], [RAZ_A], ["Periodo: marzo 2026"], [],
         ["Fecha", "Descripción", "Referencia", "Valor", "Saldo"], ["2026-03-02", "Pago proveedor", "123", -100, 900]]})
    xlsx(raiz / "Reporte DIAN facturacion electronica.xlsx", {"Reporte": [
         ["Grupo", "Tipo de documento", "CUFE/CUDE", "Folio", "Prefijo", "Fecha Emisión", "NIT Emisor", "Nombre Emisor",
          "NIT Receptor", "Nombre Receptor", "IVA", "Rete IVA", "Total", "Estado"],
         ["Emitido", "Factura electrónica", "cufe0001", 1, "SETT", "2026-03-05", NIT_A, RAZ_A, "800197268", "Cliente Uno", 190, 0, 1190, "Aprobado"],
         ["Emitido", "Factura electrónica", "cufe0002", 2, "SETT", "2026-03-06", NIT_A, RAZ_A, "800197268", "Cliente Uno", 190, 0, 1190, "Aprobado"],
         ["Recibido", "Factura electrónica", "cufe0003", 7, "PRV", "2026-03-06", "800197268", "Proveedor Uno", NIT_A, RAZ_A, 95, 0, 595, "Aprobado"]]})
    word(raiz / "Ficha de la empresa.docx", ["Ficha de la empresa", f"Razón social: {RAZ_A}", f"NIT: {NIT_A}-{DV_A}",
         "Grupo 2", "Fecha prevista de autorización de los estados financieros: 2027-03-15"])
    # Empresa B en su propia subcarpeta
    xlsx(raiz / "BETA" / "Balance de prueba.xlsx", {"Balance": titulo(RAZ_B, NIT_B, DV_B, "Balance de prueba por terceros a 31/12/2026") +
         [enc_bal, ["11050501", "Caja general", "", "", 0, 50, 0, 50]]})
    word(raiz / "BETA" / "Politica de inventarios.docx", ["Política contable de inventarios",
         "Los inventarios se miden al menor entre el costo y el valor neto realizable, con costo promedio ponderado."])
    # Ruido y sin identificar
    (raiz / "notas varias.txt").write_text("Notas de la reunion del lunes. Llamar al proveedor. Pedir el almuerzo.", encoding="utf-8")
    (raiz / "~$Cartera por edades.xlsx").write_bytes(b"lock")
    (raiz / "Thumbs.db").write_bytes(b"x")
    (raiz / ".DS_Store").write_bytes(b"x")


class BaseConCarpeta(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp(prefix="rec_test_"))
        cls.carpeta = cls.tmp / "vinculada"
        cls.carpeta.mkdir()
        construir_carpeta(cls.carpeta)
        cls.inv = R.inventariar(cls.carpeta, salida_extraidos=cls.tmp / "extraidos")

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def archivo(self, parte):
        for a in self.inv["archivos"]:
            if parte in a["nombre"]:
                return a
        self.fail(f"no se encontro en el inventario: {parte}")

    def empresa(self, nit):
        for e in self.inv["empresas"]:
            if e["nit"] == nit:
                return e
        self.fail(f"empresa no encontrada: {nit}")


class TestNit(unittest.TestCase):
    def test_dv_coincide_con_nit_publico_conocido(self):
        self.assertEqual(R.dv_nit("800197268"), 4)

    def test_extrae_nit_con_etiqueta_y_puntos(self):
        self.assertEqual(R.extraer_nits("NIT 900.000.001-2")[0], ("900000001", "2", True))

    def test_numero_suelto_no_es_nit(self):
        self.assertEqual(R.extraer_nits("Saldo 123456789 pesos"), [])


class TestClasificacion(BaseConCarpeta):
    def test_tipos_principales(self):
        esperado = {
            "Balance de prueba por terceros dic 2026": "balance_prueba_terceros",
            "Cartera por edades.xlsx": "cartera_edades",
            "Estado de resultados mensual": "estado_resultados_mensual",
            "Politica contable deterioro": "politica_cxc_deterioro",
            "Libro de bancos marzo": "libro_bancos",
            "Extracto bancario marzo": "extracto_bancario",
            "Ficha de la empresa": "ficha_empresa",
            "Politica de inventarios": "politica_inventarios",
        }
        for parte, tipo in esperado.items():
            with self.subTest(archivo=parte):
                self.assertEqual(self.archivo(parte)["tipo"], tipo)

    def test_reporte_dian_mixto_cuenta_como_emitidos_y_recibidos(self):
        a = self.archivo("Reporte DIAN")
        self.assertIn("fe_emitidos", a["tipos"])
        self.assertIn("fe_recibidos", a["tipos"])

    def test_politica_con_nombre_descriptivo_no_queda_en_baja_confianza(self):
        a = self.archivo("Politica de inventarios")
        self.assertIn(a["confianza"], ("media", "alta"))
        self.assertNotIn("CONFIANZA_BAJA", [x["codigo"] for x in self.inv["alertas"]])

    def test_archivo_sin_pistas_queda_sin_clasificar(self):
        a = self.archivo("notas varias")
        self.assertEqual(a["tipo"], "desconocido")
        self.assertIn(a["id"], [x["id"] for x in self.inv["sin_clasificar"]])

    def test_solo_emitidos_no_se_marca_como_recibidos(self):
        tmp = Path(tempfile.mkdtemp(prefix="rec_fe_"))
        try:
            xlsx(tmp / "FE.xlsx", {"R": [["Grupo", "CUFE/CUDE", "NIT Emisor", "NIT Receptor", "IVA"],
                                         ["Emitido", "c1", NIT_A, "800197268", 19]]})
            inv = R.inventariar(tmp, salida_extraidos=tmp / "_x")
            self.assertEqual(inv["archivos"][0]["tipos"], ["fe_emitidos"])
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_solo_recibidos_no_se_marca_como_emitidos(self):
        tmp = Path(tempfile.mkdtemp(prefix="rec_fe2_"))
        try:
            xlsx(tmp / "FE.xlsx", {"R": [["Grupo", "CUFE/CUDE", "NIT Emisor", "NIT Receptor", "IVA"],
                                         ["Recibido", "c1", "800197268", NIT_A, 19]]})
            inv = R.inventariar(tmp, salida_extraidos=tmp / "_x")
            self.assertEqual(inv["archivos"][0]["tipos"], ["fe_recibidos"])
            self.assertEqual(inv["archivos"][0]["empresa_nit"], NIT_A)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


class TestEmpresas(BaseConCarpeta):
    def test_detecta_dos_empresas_con_razon_social_y_dv(self):
        self.assertEqual({e["nit"] for e in self.inv["empresas"]}, {NIT_A, NIT_B})
        a = self.empresa(NIT_A)
        self.assertEqual(a["razon_social"], RAZ_A)
        self.assertTrue(a["dv_ok"])
        self.assertEqual(a["dv"], DV_A)

    def test_asignacion_por_nit_razon_social_y_carpeta(self):
        self.assertEqual(self.archivo("Balance de prueba por terceros dic 2026")["asignacion"], "nit")
        ext = self.archivo("Extracto bancario marzo")
        self.assertEqual((ext["empresa_nit"], ext["asignacion"]), (NIT_A, "razon_social"))
        pol_b = self.archivo("Politica de inventarios")
        self.assertEqual((pol_b["empresa_nit"], pol_b["asignacion"]), (NIT_B, "por_carpeta"))

    def test_reporte_dian_se_asigna_a_la_empresa_y_no_al_tercero(self):
        self.assertEqual(self.archivo("Reporte DIAN")["empresa_nit"], NIT_A)
        self.assertNotIn("800197268", {e["nit"] for e in self.inv["empresas"]})

    def test_archivo_sin_empresa_genera_alerta_y_no_se_adivina(self):
        a = self.archivo("notas varias")
        self.assertIsNone(a["empresa_nit"])
        self.assertIn("SIN_EMPRESA", [x["codigo"] for x in self.inv["alertas"]])


class TestHigiene(BaseConCarpeta):
    def test_ruido_se_ignora(self):
        nombres = [a["nombre"] for a in self.inv["archivos"]]
        for ruido in ("Thumbs.db", ".DS_Store", "~$Cartera por edades.xlsx"):
            self.assertNotIn(ruido, nombres)
        self.assertGreaterEqual(len(self.inv["ignorados"]), 3)

    def test_duplicados_por_contenido(self):
        grupos = [sorted(g) for g in self.inv["duplicados"]]
        nombres = [sorted(self.inv["por_id"][i]["nombre"] for i in g) for g in grupos]
        self.assertIn(["Cartera por edades (1).xlsx", "Cartera por edades.xlsx"], nombres)

    def test_no_modifica_originales_y_escribe_solo_en_cierre_salidas(self):
        antes = arbol_hash(self.carpeta)
        codigo = R.main([str(self.carpeta)])
        self.assertEqual(arbol_hash(self.carpeta), antes)
        self.assertTrue((self.carpeta / "_Cierre_Salidas" / "_recepcion" / "inventario.json").exists())
        self.assertEqual(codigo, 1)  # hay alertas (sin clasificar, sin empresa)
        # segunda corrida: lo generado no se vuelve a inventariar
        R.main([str(self.carpeta)])
        inv = json.loads((self.carpeta / "_Cierre_Salidas" / "_recepcion" / "inventario.json").read_text(encoding="utf-8"))
        self.assertFalse([a for a in inv["archivos"] if "_Cierre_Salidas" in a["ruta_rel"]])


class TestModulos(BaseConCarpeta):
    def estado(self, nit, modulo):
        return self.inv["modulos"][nit][modulo]

    def test_disponibilidad_empresa_a(self):
        for m in ("P1", "P2", "P3", "P4", "P5", "BANCOS"):
            with self.subTest(modulo=m):
                self.assertEqual(self.estado(NIT_A, m)["insumos"], "LISTO")
        self.assertEqual(self.estado(NIT_A, "P6")["insumos"], "SIN_INSUMOS")
        self.assertIn("inventario_valorizado", self.estado(NIT_A, "P6")["faltan_minimos"])
        self.assertEqual(self.estado(NIT_A, "P7")["insumos"], "SIN_INSUMOS")

    def test_p10_parcial_porque_falta_el_auxiliar_contable(self):
        e = self.estado(NIT_A, "P10")
        self.assertEqual(e["insumos"], "PARCIAL")
        self.assertEqual(e["faltan_requeridos"], ["auxiliar_contable"])

    def test_la_matriz_de_hallazgos_no_se_exige_porque_la_genera_el_pipeline(self):
        e = self.estado(NIT_A, "P9")
        self.assertEqual(e["insumos"], "PARCIAL")
        self.assertFalse([f for f in e["faltan_requeridos"] if "matriz_hallazgos" in f])
        self.assertTrue([f for f in e["faltan_requeridos"] if "estados_financieros" in f])

    def test_empresa_b_solo_tiene_balance(self):
        self.assertEqual(self.estado(NIT_B, "P1")["insumos"], "LISTO")
        self.assertEqual(self.estado(NIT_B, "BANCOS")["insumos"], "SIN_INSUMOS")

    def test_bancos_empareja_libro_y_extracto_por_periodo(self):
        p = self.estado(NIT_A, "BANCOS")["periodos"]
        self.assertEqual([(x["periodo"], x["completo"]) for x in p], [("2026-03", True)])

    def test_bancos_marca_el_periodo_huerfano(self):
        tmp = Path(tempfile.mkdtemp(prefix="rec_bk_"))
        try:
            for mes, nom in (("marzo", "3"), ("abril", "4")):
                xlsx(tmp / f"Libro de bancos {mes} 2026.xlsx", {"L": titulo(RAZ_A, NIT_A, DV_A, f"Libro de bancos {mes} de 2026") +
                     [["Fecha", "Comprobante", "Tercero", "Concepto", "Débito", "Crédito", "Saldo"], [f"2026-0{nom}-02", "CE-1", "X", "Pago", 0, 1, 9]]})
            xlsx(tmp / "Extracto marzo 2026.xlsx", {"E": [["Extracto bancario"], [f"NIT {NIT_A[:3]}.{NIT_A[3:6]}.{NIT_A[6:]}-{DV_A}"], ["Periodo: marzo 2026"], [],
                 ["Fecha", "Descripción", "Referencia", "Valor", "Saldo"], ["2026-03-02", "Pago", "1", -1, 9]]})
            inv = R.inventariar(tmp, salida_extraidos=tmp / "_x")
            p = inv["modulos"][NIT_A]["BANCOS"]["periodos"]
            self.assertEqual([(x["periodo"], x["completo"]) for x in p], [("2026-03", True), ("2026-04", False)])
            self.assertIn("BANCOS_INCOMPLETO", [a["codigo"] for a in inv["alertas"]])
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


class TestSalidas(BaseConCarpeta):
    def setUp(self):
        self.salida = self.tmp / f"salida_{self._testMethodName}"
        self.rutas = R.escribir_salidas(self.inv, self.salida)

    def test_inventario_json_y_excel(self):
        datos = json.loads((self.salida / "_recepcion" / "inventario.json").read_text(encoding="utf-8"))
        self.assertEqual(len(datos["archivos"]), len(self.inv["archivos"]))
        wb = openpyxl.load_workbook(self.salida / "_recepcion" / "Inventario_Recepcion.xlsx")
        self.assertEqual(wb.sheetnames, ["Resumen", "Archivos", "Sin_clasificar", "Duplicados", "Alertas", "Empresas", "Modulos"])

    def test_ficha_y_estado_por_empresa(self):
        carpetas = [p for p in self.salida.iterdir() if p.is_dir() and not p.name.startswith("_")]
        self.assertEqual(len(carpetas), 2)
        ficha = next(p for p in carpetas if p.name.startswith(NIT_A)) / "FICHA_EMPRESA.md"
        texto = ficha.read_text(encoding="utf-8")
        self.assertIn(RAZ_A, texto)
        self.assertIn(f"{NIT_A}-{DV_A}", texto)
        self.assertIn("PENDIENTE", texto)
        self.assertNotIn(NIT_B, texto)
        estado = json.loads((ficha.parent / "estado.json").read_text(encoding="utf-8"))
        self.assertEqual(estado["modulos"]["P1"]["estado"], "PENDIENTE")
        self.assertEqual(estado["modulos"]["P1"]["insumos"], "LISTO")
        self.assertNotIn("REC", estado["modulos"])
        self.assertEqual(estado["empresa"]["dv"], DV_A)

    def test_estado_usa_el_dv_calculado_si_no_hay_declarado_y_nada_si_no_hay_nit(self):
        import copy
        inv = copy.deepcopy(self.inv)
        a = next(e for e in inv["empresas"] if e["nit"] == NIT_A)
        a["dv"] = None
        b = next(e for e in inv["empresas"] if e["nit"] == NIT_B)
        b.update({"nit": None, "dv": None, "dv_calculado": None})
        salida = self.tmp / "salida_dv"
        R.escribir_salidas(inv, salida)
        est_a = json.loads((salida / a["slug"] / "estado.json").read_text(encoding="utf-8"))
        est_b = json.loads((salida / b["slug"] / "estado.json").read_text(encoding="utf-8"))
        self.assertEqual(est_a["empresa"]["dv"], DV_A)
        self.assertIsNone(est_b["empresa"]["dv"])

    def test_ningun_texto_generado_lleva_raya_larga(self):
        for p in self.salida.rglob("*"):
            if p.suffix in (".md", ".json"):
                self.assertNotIn("\u2014", p.read_text(encoding="utf-8"), p.name)
        wb = openpyxl.load_workbook(self.salida / "_recepcion" / "Inventario_Recepcion.xlsx")
        for ws in wb:
            for fila in ws.iter_rows(values_only=True):
                for v in fila:
                    if isinstance(v, str):
                        self.assertNotIn("\u2014", v)


class BaseReRecepcion(BaseConCarpeta):
    """Ayudantes para volver a correr la recepción sobre una carpeta de salidas que ya existe."""

    def setUp(self):
        self.salida = self.tmp / f"salida_{self._testMethodName}"
        R.escribir_salidas(self.inv, self.salida)
        self.alfa = next(p for p in self.salida.iterdir() if p.name.startswith(NIT_A))
        self.beta = next(p for p in self.salida.iterdir() if p.name.startswith(NIT_B))

    def leer(self, carpeta=None):
        return json.loads(((carpeta or self.alfa) / "estado.json").read_text(encoding="utf-8"))

    def guardar(self, est, carpeta=None):
        (carpeta or self.alfa).joinpath("estado.json").write_text(json.dumps(est, ensure_ascii=False, indent=1), encoding="utf-8")

    def repetir(self):
        return R.escribir_salidas(self.inv, self.salida)

    def reiniciar(self):
        """Vuelve a la primera recepción, sin avance previo."""
        shutil.rmtree(self.salida)
        R.escribir_salidas(self.inv, self.salida)


class TestReRecepcion(BaseReRecepcion):
    """Si el contador sube más archivos y corre otra vez la recepción, el avance de cada módulo no se pierde."""

    def modulo_sin_insumos(self):
        e = self.empresa(NIT_A)
        for mid, v in self.inv["modulos"][e["id"]].items():
            if v["insumos"] == "SIN_INSUMOS":
                return mid
        self.skipTest("la carpeta sintética no tiene un módulo sin insumos")

    def test_volver_a_correr_conserva_el_avance_de_cada_modulo(self):
        est = self.leer()
        est["modulos"]["P1"].update({"estado": "COMPLETADO", "entregables": ["PT-P1.xlsx"], "hallazgos": 4, "notas": "listo", "actualizado": "2026-03-01T10:00:00"})
        self.guardar(est)
        beta_antes = (self.beta / "estado.json").read_bytes()
        self.repetir()
        d = self.leer()
        p1 = d["modulos"]["P1"]
        self.assertEqual((p1["estado"], p1["entregables"], p1["hallazgos"], p1["notas"], p1["actualizado"]),
                         ("COMPLETADO", ["PT-P1.xlsx"], 4, "listo", "2026-03-01T10:00:00"))
        self.assertNotIn("reejecutar", p1)
        self.assertEqual(d["modulos"]["P2"]["estado"], "PENDIENTE")
        self.assertIn("COMPLETADO", (self.alfa / "ESTADO_EMPRESA.md").read_text(encoding="utf-8"))
        self.assertEqual(json.loads((self.beta / "estado.json").read_text(encoding="utf-8"))["modulos"]["P1"]["estado"],
                         json.loads(beta_antes.decode("utf-8"))["modulos"]["P1"]["estado"])

    def test_los_insumos_siempre_se_recalculan_con_lo_que_hay_ahora(self):
        est = self.leer()
        est["modulos"]["P1"].update({"insumos": "SIN_INSUMOS", "faltan_minimos": ["algo_viejo"], "faltan_requeridos": ["algo_viejo"], "periodos": ["2020-01"]})
        self.guardar(est)
        self.repetir()
        p1 = self.leer()["modulos"]["P1"]
        self.assertEqual((p1["insumos"], p1["faltan_minimos"], p1["faltan_requeridos"]), ("LISTO", [], []))
        self.assertNotIn("periodos", p1)

    def test_si_cambiaron_los_insumos_de_un_modulo_terminado_se_marca_para_reejecutar(self):
        cambios = {"insumos": {"insumos": "PARCIAL"}, "faltan_requeridos": {"faltan_requeridos": ["algo_que_faltaba"]},
                   "faltan_minimos": {"faltan_minimos": ["algo_que_faltaba"]}}
        for nombre, cambio in cambios.items():
            for terminado in ("COMPLETADO", "PARCIAL"):
                with self.subTest(cambio=nombre, estado=terminado):
                    self.reiniciar()
                    est = self.leer()
                    est["modulos"]["P1"].update({"estado": terminado, "notas": "hecho con lo que había", **cambio})
                    self.guardar(est)
                    self.repetir()
                    p1 = self.leer()["modulos"]["P1"]
                    self.assertEqual(p1["estado"], terminado)
                    self.assertIs(p1["reejecutar"], True)
                    self.assertIn("hecho con lo que había", p1["notas"])
                    self.assertIn("insumos cambiaron", p1["notas"].lower())
                    self.assertIn("REEJECUTAR", (self.alfa / "ESTADO_EMPRESA.md").read_text(encoding="utf-8"))

    def test_un_modulo_que_no_estaba_terminado_no_se_marca_para_reejecutar(self):
        for estado in ("PENDIENTE", "NO_APLICA"):
            with self.subTest(estado=estado):
                self.reiniciar()
                est = self.leer()
                est["modulos"]["P1"].update({"estado": estado, "insumos": "PARCIAL", "notas": "x"})
                self.guardar(est)
                self.repetir()
                self.assertNotIn("reejecutar", self.leer()["modulos"]["P1"])

    def test_un_modulo_ya_marcado_para_reejecutar_sigue_marcado_y_no_repite_la_nota(self):
        est = self.leer()
        est["modulos"]["P1"].update({"estado": "COMPLETADO", "insumos": "PARCIAL", "notas": "hecho"})
        self.guardar(est)
        self.repetir()
        despues_de_una = self.leer()["modulos"]["P1"]["notas"]
        self.repetir()
        self.repetir()
        p1 = self.leer()["modulos"]["P1"]
        self.assertIs(p1["reejecutar"], True)
        self.assertEqual(p1["notas"], despues_de_una)
        self.assertEqual(p1["notas"].lower().count("insumos cambiaron"), 1)

    def test_un_modulo_bloqueado_vuelve_a_pendiente_cuando_ya_tiene_insumos(self):
        est = self.leer()
        est["modulos"]["P1"].update({"estado": "BLOQUEADO", "insumos": "SIN_INSUMOS", "faltan_minimos": ["balance_prueba_terceros"], "notas": "falta el balance"})
        self.guardar(est)
        self.repetir()
        p1 = self.leer()["modulos"]["P1"]
        self.assertEqual((p1["estado"], p1["insumos"]), ("PENDIENTE", "LISTO"))
        self.assertIn("falta el balance", p1["notas"])
        self.assertIn("Desbloqueado", p1["notas"])

    def test_un_modulo_bloqueado_que_sigue_sin_insumos_conserva_su_estado_y_su_nota(self):
        mid = self.modulo_sin_insumos()
        est = self.leer()
        est["modulos"][mid].update({"estado": "BLOQUEADO", "notas": "falta el inventario"})
        self.guardar(est)
        self.repetir()
        m = self.leer()["modulos"][mid]
        self.assertEqual((m["estado"], m["notas"]), ("BLOQUEADO", "falta el inventario"))
        self.assertNotIn("reejecutar", m)

    def test_un_modulo_que_no_aplica_conserva_la_decision_del_contador(self):
        est = self.leer()
        est["modulos"]["P3"].update({"estado": "NO_APLICA", "notas": "la empresa no tiene inventarios"})
        self.guardar(est)
        self.repetir()
        m = self.leer()["modulos"]["P3"]
        self.assertEqual((m["estado"], m["notas"]), ("NO_APLICA", "la empresa no tiene inventarios"))

    def test_un_modulo_en_curso_de_una_corrida_interrumpida_vuelve_a_pendiente(self):
        est = self.leer()
        est["modulos"]["P2"].update({"estado": "EN_CURSO", "notas": "arrancó"})
        self.guardar(est)
        self.repetir()
        m = self.leer()["modulos"]["P2"]
        self.assertEqual(m["estado"], "PENDIENTE")
        self.assertIn("no terminó", m["notas"])
        self.assertIn("arrancó", m["notas"])

    def test_los_modulos_nuevos_entran_pendientes_y_los_que_ya_no_existen_se_descartan(self):
        est = self.leer()
        del est["modulos"]["P3"]
        est["modulos"]["X9"] = dict(est["modulos"]["P2"], estado="COMPLETADO")
        est["modulos"]["P2"].update({"estado": "COMPLETADO", "hallazgos": 2})
        self.guardar(est)
        self.repetir()
        d = self.leer()
        self.assertEqual(d["modulos"]["P3"]["estado"], "PENDIENTE")
        self.assertNotIn("X9", d["modulos"])
        self.assertEqual((d["modulos"]["P2"]["estado"], d["modulos"]["P2"]["hallazgos"]), ("COMPLETADO", 2))

    def test_un_estado_de_modulo_desconocido_o_con_forma_rara_se_reinicia_sin_romper(self):
        est = self.leer()
        est["modulos"]["P2"]["estado"] = "RARO"
        est["modulos"]["P3"] = 5
        self.guardar(est)
        self.repetir()
        d = self.leer()
        self.assertEqual((d["modulos"]["P2"]["estado"], d["modulos"]["P3"]["estado"]), ("PENDIENTE", "PENDIENTE"))

    def test_un_estado_ilegible_se_respalda_y_se_crea_uno_nuevo(self):
        for malo in ("{esto no es json", "[]", '{"modulos": []}'):
            with self.subTest(malo=malo):
                (self.alfa / "estado.json").write_text(malo, encoding="utf-8")
                rutas = self.repetir()
                self.assertEqual(self.leer()["modulos"]["P1"]["estado"], "PENDIENTE")
                respaldos = sorted(p.name for p in self.alfa.glob("estado.json.ilegible*"))
                self.assertTrue(respaldos)
                self.assertEqual((self.alfa / respaldos[-1]).read_text(encoding="utf-8"), malo)
                self.assertTrue(any(self.alfa.name in a and "ilegible" in a for a in rutas["avisos"]), rutas["avisos"])

    def test_dos_respaldos_seguidos_no_se_pisan(self):
        for malo in ("uno", "dos"):
            (self.alfa / "estado.json").write_text(malo, encoding="utf-8")
            self.repetir()
        contenidos = sorted((self.alfa / p.name).read_text(encoding="utf-8") for p in self.alfa.glob("estado.json.ilegible*"))
        self.assertEqual(contenidos, ["dos", "uno"])

    def test_sin_estado_previo_no_hay_avisos(self):
        self.assertEqual(R.escribir_salidas(self.inv, self.tmp / "salida_limpia")["avisos"], [])

    def test_lo_que_se_regenera_no_trae_raya_larga(self):
        est = self.leer()
        est["modulos"]["P1"].update({"estado": "COMPLETADO", "notas": "ok"})
        est["modulos"]["P1"]["insumos"] = "PARCIAL"
        self.guardar(est)
        self.repetir()
        for n in ("estado.json", "ESTADO_EMPRESA.md"):
            self.assertNotIn("\u2014", (self.alfa / n).read_text(encoding="utf-8"))

    def test_la_linea_de_comandos_avisa_del_estado_ilegible(self):
        tmp = Path(tempfile.mkdtemp(prefix="rec_cli_"))
        try:
            xlsx(tmp / "Balance de prueba por terceros.xlsx", {"Balance": titulo(RAZ_A, NIT_A, DV_A, "Balance de prueba por terceros") +
                 [["Código cuenta contable", "Nombre cuenta contable", "Identificación tercero", "Nombre tercero",
                   "Saldo inicial", "Movimiento débito", "Movimiento crédito", "Saldo final"], ["11050501", "Caja", "", "", 0, 1, 0, 1]]})
            self.assertEqual(R.main([str(tmp)]), 0)
            estado = next((tmp / "_Cierre_Salidas").glob(f"{NIT_A}*")) / "estado.json"
            estado.write_text("no es json", encoding="utf-8")
            import contextlib
            import io
            salida = io.StringIO()
            with contextlib.redirect_stdout(salida):
                self.assertEqual(R.main([str(tmp)]), 0)
            self.assertIn("AVISO", salida.getvalue())
            self.assertIn("ilegible", salida.getvalue())
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


class TestReejecucionEnCascada(BaseReRecepcion):
    """Si un módulo se tiene que repetir, también los terminados que se apoyaron en él: si no, sus resultados quedarían viejos sin aviso."""

    def terminar(self, *ids, estado="COMPLETADO"):
        est = self.leer()
        for mid in ids:
            est["modulos"][mid].update({"estado": estado, "notas": f"hecho {mid}"})
        self.guardar(est)

    def con_insumos_cambiados(self, mid, estado="COMPLETADO"):
        """El módulo se terminó con unos insumos y ahora la carpeta trae otros."""
        est = self.leer()
        est["modulos"][mid].update({"estado": estado, "notas": f"hecho {mid}", "insumos": "PARCIAL", "faltan_minimos": ["algo_que_ya_no_falta"]})
        self.guardar(est)

    def marcados(self):
        return sorted(mid for mid, m in self.leer()["modulos"].items() if m.get("reejecutar"))

    def test_un_modulo_terminado_que_depende_del_que_se_repite_tambien_se_marca(self):
        self.terminar("P2")
        self.con_insumos_cambiados("P1")
        self.repetir()
        p2 = self.leer()["modulos"]["P2"]
        self.assertEqual(self.marcados(), ["P1", "P2"])
        self.assertEqual(p2["estado"], "COMPLETADO")
        self.assertIn("hecho P2", p2["notas"])
        self.assertIn("Cambió P1", p2["notas"])

    def test_la_cascada_sigue_por_toda_la_cadena(self):
        self.terminar("P2", "P9", "M9", "REV")
        self.con_insumos_cambiados("P1")
        self.repetir()
        mods = self.leer()["modulos"]
        self.assertEqual(self.marcados(), ["M9", "P1", "P2", "P9", "REV"])
        self.assertIn("Cambió P9", mods["M9"]["notas"])
        self.assertIn("Cambió P1", mods["P9"]["notas"])

    def test_el_que_solo_usa_al_cambiado_se_marca_si_es_de_una_ola_posterior_y_no_al_reves(self):
        self.terminar("P4", "P5")
        self.con_insumos_cambiados("P2")
        self.repetir()
        self.assertEqual(self.marcados(), ["P2", "P4"])
        self.assertIn("Cambió P2", self.leer()["modulos"]["P4"]["notas"])

    def test_el_revisor_independiente_se_marca_cuando_cambia_cualquier_otro_modulo(self):
        self.terminar("REV")
        self.con_insumos_cambiados("BANCOS")
        self.repetir()
        self.assertEqual(self.marcados(), ["BANCOS", "REV"])
        self.assertIn("Cambió BANCOS", self.leer()["modulos"]["REV"]["notas"])

    def test_no_se_marcan_los_que_no_dependen_del_cambio(self):
        self.terminar("BANCOS", "P12")
        self.con_insumos_cambiados("P1")
        self.repetir()
        self.assertEqual(self.marcados(), ["P1"])

    def test_no_se_marcan_los_que_no_estaban_terminados(self):
        for estado in ("PENDIENTE", "BLOQUEADO", "NO_APLICA", "EN_CURSO"):
            with self.subTest(estado=estado):
                self.reiniciar()
                self.terminar("P2", estado=estado)
                self.con_insumos_cambiados("P1")
                self.repetir()
                self.assertEqual(self.marcados(), ["P1"])

    def test_el_asesor_fiscal_bajo_demanda_no_se_marca_por_cascada(self):
        self.terminar("M7")
        self.con_insumos_cambiados("P1")
        self.repetir()
        self.assertEqual(self.marcados(), ["P1"])

    def test_un_cambio_en_el_asesor_fiscal_bajo_demanda_no_marca_al_revisor(self):
        self.terminar("REV")
        self.con_insumos_cambiados("M7")
        self.repetir()
        self.assertEqual(self.marcados(), ["M7"])

    def test_la_nota_nombra_las_causas_en_el_orden_del_metodo(self):
        self.terminar("P9")
        self.con_insumos_cambiados("P10")
        self.con_insumos_cambiados("P2")
        self.repetir()
        self.assertIn("Cambió P2, P10 el", self.leer()["modulos"]["P9"]["notas"])

    def test_volver_a_correr_no_repite_la_nota_de_la_cascada(self):
        self.terminar("P2")
        self.con_insumos_cambiados("P1")
        for _ in range(3):
            self.repetir()
        self.assertEqual(self.leer()["modulos"]["P2"]["notas"].count("Cambió P1"), 1)

    def test_un_modulo_marcado_por_sus_propios_insumos_conserva_su_nota_sin_agregar_otra(self):
        self.con_insumos_cambiados("P1")
        self.con_insumos_cambiados("P2")
        self.repetir()
        notas = self.leer()["modulos"]["P2"]["notas"]
        self.assertEqual(notas.lower().count("conviene reejecutar"), 1)
        self.assertIn("insumos cambiaron", notas.lower())
        self.assertNotIn("Cambió P1", notas)

    def test_un_modulo_que_se_desbloquea_marca_a_los_terminados_que_lo_usan(self):
        est = self.leer()
        est["modulos"]["P1"].update({"estado": "BLOQUEADO", "insumos": "SIN_INSUMOS", "faltan_minimos": ["balance_prueba_terceros"], "notas": "falta el balance"})
        est["modulos"]["P2"].update({"estado": "COMPLETADO", "notas": "hecho P2"})
        self.guardar(est)
        self.repetir()
        mods = self.leer()["modulos"]
        self.assertEqual(mods["P1"]["estado"], "PENDIENTE")
        self.assertEqual(self.marcados(), ["P2"])
        self.assertIn("Cambió P1", mods["P2"]["notas"])

    def test_el_estado_legible_muestra_los_marcados_por_cascada(self):
        self.terminar("P2")
        self.con_insumos_cambiados("P1")
        self.repetir()
        fila = next(l for l in (self.alfa / "ESTADO_EMPRESA.md").read_text(encoding="utf-8").splitlines() if l.startswith("| P2 "))
        self.assertIn("REEJECUTAR", fila)


class TestFichaProtegida(BaseConCarpeta):
    """La ficha la completan el agente de recepción y el contador: volver a correr la recepción no puede borrar lo que escribieron."""

    def setUp(self):
        self.salida = self.tmp / f"salida_{self._testMethodName}"
        R.escribir_salidas(self.inv, self.salida)
        self.alfa = next(p for p in self.salida.iterdir() if p.name.startswith(NIT_A))
        self.beta = next(p for p in self.salida.iterdir() if p.name.startswith(NIT_B))
        self.ruta = self.alfa / "FICHA_EMPRESA.md"

    def repetir(self, inv=None):
        return R.escribir_salidas(inv or self.inv, self.salida)

    def completar(self):
        """Lo que haría el agente y el contador: completar filas de la ficha y anotar una decisión."""
        texto = self.ruta.read_text(encoding="utf-8")
        self.assertEqual(texto.count("| | | | |"), 1)
        editado = texto.replace("| Representante legal | PENDIENTE | |", "| Representante legal | REPRESENTANTE SINTETICO | Certificado de existencia |")
        editado = editado.replace("| | | | |", "| 2026-12-01 | Se aprueba el criterio de prueba | P2 | Contador |")
        self.assertNotEqual(editado, texto)
        self.ruta.write_text(editado, encoding="utf-8")
        return editado

    def test_volver_a_correr_no_borra_lo_que_se_escribio_en_la_ficha(self):
        self.completar()
        beta_antes = (self.beta / "FICHA_EMPRESA.md").read_bytes()
        rutas = self.repetir()
        despues = self.ruta.read_text(encoding="utf-8")
        self.assertIn("| Representante legal | REPRESENTANTE SINTETICO | Certificado de existencia |", despues)
        self.assertIn("| 2026-12-01 | Se aprueba el criterio de prueba | P2 | Contador |", despues)
        self.assertEqual((self.beta / "FICHA_EMPRESA.md").read_bytes(), beta_antes)
        self.assertFalse((self.alfa / "FICHA_EMPRESA.nueva.md").exists())
        self.assertEqual(rutas["avisos"], [])

    def test_la_seccion_de_documentos_se_actualiza_con_lo_que_llega_y_el_resto_queda(self):
        self.completar()
        inv = copy.deepcopy(self.inv)
        e = next(x for x in inv["empresas"] if x["nit"] == NIT_A)
        nuevo = dict(inv["por_id"][e["archivos"][0]], id="A999", ruta_rel="extra/Archivo_Extra_Sintetico.xlsx", nombre="Archivo_Extra_Sintetico.xlsx",
                     tipo="tipo_extra_sintetico", tipos=["tipo_extra_sintetico"])
        inv["archivos"].append(nuevo)
        inv["por_id"]["A999"] = nuevo
        e["archivos"].append("A999")
        self.repetir(inv)
        texto = self.ruta.read_text(encoding="utf-8")
        self.assertIn("| tipo_extra_sintetico | extra/Archivo_Extra_Sintetico.xlsx |", texto)
        self.assertIn("la recepción actualiza esta sección cada vez que se corre", texto.lower())
        self.assertIn("| Representante legal | REPRESENTANTE SINTETICO | Certificado de existencia |", texto)
        self.assertIn("| 2026-12-01 | Se aprueba el criterio de prueba | P2 | Contador |", texto)
        self.assertEqual(texto.count("## 4. Documentos asignados a esta empresa"), 1)
        self.assertEqual(texto.count("## 5. Decisiones del contador"), 1)

    def test_una_seccion_de_documentos_alterada_a_mano_se_vuelve_a_generar(self):
        original = self.ruta.read_text(encoding="utf-8")
        self.ruta.write_text(original.replace("| Tipo | Archivos |", "| Tipo | Archivos | CAMBIADO A MANO |"), encoding="utf-8")
        self.repetir()
        self.assertEqual(self.ruta.read_text(encoding="utf-8"), original)

    def test_si_la_seccion_de_documentos_no_cambio_no_se_reescribe_la_ficha(self):
        os.utime(self.ruta, (1, 1))
        self.repetir()
        self.assertEqual(self.ruta.stat().st_mtime, 1)

    def test_una_ficha_con_saltos_de_linea_de_windows_se_reconoce(self):
        editado = self.completar()
        self.ruta.write_bytes(editado.replace("\n", "\r\n").encode("utf-8"))
        rutas = self.repetir()
        self.assertIn("REPRESENTANTE SINTETICO", self.ruta.read_text(encoding="utf-8"))
        self.assertFalse((self.alfa / "FICHA_EMPRESA.nueva.md").exists())
        self.assertEqual(rutas["avisos"], [])

    def test_espacios_al_final_de_los_titulos_no_impiden_reconocer_la_ficha(self):
        editado = self.completar().replace("## 4. Documentos asignados a esta empresa", "## 4. Documentos asignados a esta empresa  \t")
        self.ruta.write_text(editado.replace("## 5. Decisiones del contador", "## 5. Decisiones del contador "), encoding="utf-8")
        rutas = self.repetir()
        self.assertIn("REPRESENTANTE SINTETICO", self.ruta.read_text(encoding="utf-8"))
        self.assertFalse((self.alfa / "FICHA_EMPRESA.nueva.md").exists())
        self.assertEqual(rutas["avisos"], [])

    def test_una_ficha_con_otra_estructura_no_se_toca_y_la_nueva_queda_al_lado(self):
        casos = {
            "sin las secciones": "Ficha propia, sin las secciones de la recepción.\n",
            "secciones en otro orden": "## 5. Decisiones del contador\nx\n## 4. Documentos asignados a esta empresa\ny\n",
            "sección 4 repetida": "## 4. Documentos asignados a esta empresa\na\n## 4. Documentos asignados a esta empresa\nb\n## 5. Decisiones del contador\nc\n",
            "sin la sección 5": "## 4. Documentos asignados a esta empresa\na\n",
            "sin la sección 4": "## 5. Decisiones del contador\nc\n",
            "título con texto agregado": "## 4. Documentos asignados a esta empresa (revisado)\na\n## 5. Decisiones del contador\nc\n",
        }
        for nombre, contenido in casos.items():
            with self.subTest(caso=nombre):
                shutil.rmtree(self.salida)
                R.escribir_salidas(self.inv, self.salida)
                self.ruta.write_text(contenido, encoding="utf-8")
                rutas = self.repetir()
                self.assertEqual(self.ruta.read_text(encoding="utf-8"), contenido)
                nueva = (self.alfa / "FICHA_EMPRESA.nueva.md").read_text(encoding="utf-8")
                self.assertIn(RAZ_A, nueva)
                self.assertIn("## 5. Decisiones del contador", nueva)
                avisos = [a for a in rutas["avisos"] if self.alfa.name in a]
                self.assertEqual(len(avisos), 1)
                self.assertIn("FICHA_EMPRESA.nueva.md", avisos[0])
                self.assertFalse((self.beta / "FICHA_EMPRESA.nueva.md").exists())

    def test_una_ficha_que_no_es_utf8_no_se_toca_ni_tumba_la_recepcion(self):
        original = "Representante legal: Peña\n".encode("cp1252")  # un editor que la guardó en ANSI
        self.ruta.write_bytes(original)
        rutas = self.repetir()
        self.assertEqual(self.ruta.read_bytes(), original)
        self.assertTrue((self.alfa / "FICHA_EMPRESA.nueva.md").exists())
        self.assertTrue(any("FICHA_EMPRESA.nueva.md" in a for a in rutas["avisos"]))

    def test_la_primera_vez_no_hay_ficha_nueva_ni_aviso(self):
        self.assertFalse((self.alfa / "FICHA_EMPRESA.nueva.md").exists())
        self.assertIn("## 4. Documentos asignados a esta empresa", self.ruta.read_text(encoding="utf-8"))
        self.assertEqual(R.escribir_salidas(self.inv, self.tmp / "salida_primera_vez")["avisos"], [])


class TestFormatos(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="rec_fmt_"))

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def inv(self):
        return R.inventariar(self.tmp / "carpeta", salida_extraidos=self.tmp / "extraidos")

    def test_zip_se_extrae_fuera_de_la_carpeta_y_se_clasifica(self):
        import zipfile
        c = self.tmp / "carpeta"
        xlsx(self.tmp / "origen" / "Cartera por edades.xlsx", {"C": titulo(RAZ_A, NIT_A, DV_A, "Cartera por edades") +
             [["Cliente", "NIT", "Sin vencer", "1-30", "31-60", "61-90", "91-180", "181-360", "Más de 360", "Total cartera"], ["X", "1", 0, 0, 0, 0, 5, 0, 0, 5]]})
        c.mkdir()
        with zipfile.ZipFile(c / "entrega.zip", "w") as z:
            z.write(self.tmp / "origen" / "Cartera por edades.xlsx", "datos/Cartera por edades.xlsx")
            z.writestr(zipfile.ZipInfo("../../evil.txt"), "no debe salir de la carpeta de extraccion")
        antes = arbol_hash(c)
        inv = self.inv()
        self.assertEqual(arbol_hash(c), antes)
        self.assertEqual(list(self.tmp.rglob("evil.txt")), [])
        a = next(x for x in inv["archivos"] if x["nombre"] == "Cartera por edades.xlsx")
        self.assertEqual((a["tipo"], a["origen_zip"], a["empresa_nit"]), ("cartera_edades", "entrega.zip", NIT_A))

    def test_csv_colombiano_con_punto_y_coma_se_clasifica(self):
        c = self.tmp / "carpeta"
        c.mkdir()
        (c / "balance.csv").write_text(
            f"{RAZ_A}\nNIT {NIT_A[:3]}.{NIT_A[3:6]}.{NIT_A[6:]}-{DV_A}\nBalance de prueba por terceros\n\n"
            "Código cuenta contable;Nombre cuenta contable;Identificación tercero;Nombre tercero;Saldo inicial;Movimiento débito;Movimiento crédito;Saldo final\n"
            "11050501;Caja;;;0;1.000;0;1.000\n", encoding="utf-8")
        a = self.inv()["archivos"][0]
        self.assertEqual((a["tipo"], a["empresa_nit"]), ("balance_prueba_terceros", NIT_A))

    @unittest.skipUnless(shutil.which("soffice"), "requiere LibreOffice para generar un .xls de prueba")
    def test_xls_antiguo_se_lee(self):
        import subprocess
        base = self.tmp / "base"
        xlsx(base / "Cartera por edades.xlsx", {"C": titulo(RAZ_A, NIT_A, DV_A, "Cartera por edades") +
             [["Cliente", "NIT", "Sin vencer", "1-30", "31-60", "61-90", "91-180", "181-360", "Más de 360", "Total cartera"], ["X", "1", 0, 0, 0, 0, 5, 0, 0, 5]]})
        c = self.tmp / "carpeta"
        c.mkdir()
        subprocess.run(["soffice", "--headless", "--convert-to", "xls", "--outdir", str(c), str(base / "Cartera por edades.xlsx")],
                       capture_output=True, timeout=120)
        a = self.inv()["archivos"][0]
        self.assertEqual((a["ext"], a["tipo"], a["empresa_nit"]), (".xls", "cartera_edades", NIT_A))

    @unittest.skipUnless(HAY_REPORTLAB and HAY_LECTOR_DE_PDF, "requiere reportlab (para crear el PDF) y pypdf o pdftotext (para leerlo)")
    def test_pdf_con_texto_se_lee_y_trae_el_nit(self):
        from reportlab.pdfgen import canvas
        c = self.tmp / "carpeta"
        c.mkdir()
        pdf = canvas.Canvas(str(c / "documento.pdf"))
        for i, linea in enumerate([RAZ_A, f"NIT {NIT_A[:3]}.{NIT_A[3:6]}.{NIT_A[6:]}-{DV_A}",
                                   "CERTIFICADO DE EXISTENCIA Y REPRESENTACION LEGAL", "Camara de Comercio de Bogota"]):
            pdf.drawString(72, 780 - 20 * i, linea)
        pdf.save()
        a = self.inv()["archivos"][0]
        self.assertEqual((a["tipo"], a["empresa_nit"]), ("certificado_existencia", NIT_A))

    def test_sin_lector_de_pdf_dice_que_hay_que_instalarlo_y_no_que_el_pdf_este_escaneado(self):
        """En un equipo sin pypdf ni pdftotext (lo normal en Windows) ningún PDF se puede leer: llamarlos «escaneados» haría creer que el problema es el archivo."""
        c = self.tmp / "carpeta"
        c.mkdir()
        (c / "RUT empresa.pdf").write_bytes(b"%PDF-1.4\n1 0 obj\n<< /Type /Catalog >>\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n")
        with mock.patch.object(R.subprocess, "run", side_effect=FileNotFoundError("pdftotext")), mock.patch.dict(sys.modules, {"pypdf": None}):
            inv = self.inv()
        a = inv["archivos"][0]
        self.assertFalse(a["legible"])
        self.assertIn("pypdf", a["error"])
        self.assertNotIn("escaneada", a["error"])
        lectura = [x for x in inv["alertas"] if x["codigo"] == "LECTURA_FALLIDA"]
        self.assertEqual(len(lectura), 1, inv["alertas"])  # la alerta de baja confianza no tapa la causa real
        self.assertIn("pypdf", lectura[0]["mensaje"])

    @unittest.skipUnless(HAY_REPORTLAB, "requiere reportlab para crear el PDF de prueba")
    def test_pdf_escaneado_sin_texto_avisa_en_vez_de_adivinar(self):
        from reportlab.pdfgen import canvas
        c = self.tmp / "carpeta"
        c.mkdir()
        pdf = canvas.Canvas(str(c / "escaneo.pdf"))
        pdf.showPage()
        pdf.save()
        inv = self.inv()
        self.assertEqual(inv["archivos"][0]["tipo"], "desconocido")
        self.assertIn("escaneada", inv["sin_clasificar"][0]["motivo"])

    def test_formato_no_soportado_se_reporta(self):
        c = self.tmp / "carpeta"
        c.mkdir()
        (c / "foto_rut.png").write_bytes(b"\x89PNG\r\n")
        inv = self.inv()
        self.assertEqual(inv["archivos"][0]["tipo"], "desconocido")
        self.assertIn("FORMATO_NO_SOPORTADO", [a["codigo"] for a in inv["alertas"]])

    def test_dv_declarado_incorrecto_genera_alerta(self):
        c = self.tmp / "carpeta"
        xlsx(c / "Balance de prueba por terceros.xlsx", {"Balance": titulo(RAZ_A, NIT_A, "9", "Balance de prueba por terceros") +
             [["Código cuenta contable", "Nombre cuenta contable", "Identificación tercero", "Nombre tercero",
               "Saldo inicial", "Movimiento débito", "Movimiento crédito", "Saldo final"], ["11050501", "Caja", "", "", 0, 1, 0, 1]]})
        inv = self.inv()
        self.assertIs(inv["empresas"][0]["dv_ok"], False)
        self.assertIn("DV_INCOHERENTE", [a["codigo"] for a in inv["alertas"]])

    def test_empresa_solo_con_razon_social_se_agrupa_sin_inventar_nit(self):
        c = self.tmp / "carpeta"
        word(c / "Politica contable de inventarios.docx", ["Política contable de inventarios", RAZ_A,
             "Los inventarios se miden al menor entre el costo y el valor neto realizable."])
        inv = self.inv()
        e = inv["empresas"][0]
        self.assertIsNone(e["nit"])
        self.assertEqual(e["razon_social"], RAZ_A)
        self.assertTrue(e["slug"].startswith("SIN-NIT_"))

    def test_datos_con_raya_larga_se_entregan_sin_ella(self):
        c = self.tmp / "carpeta"
        raz = "ALFA \u2014 SINTETICA S.A.S."
        xlsx(c / "Balance de prueba por terceros.xlsx", {"Balance": titulo(raz, NIT_A, DV_A, "Balance de prueba por terceros") +
             [["Código cuenta contable", "Nombre cuenta contable", "Identificación tercero", "Nombre tercero",
               "Saldo inicial", "Movimiento débito", "Movimiento crédito", "Saldo final"], ["11050501", "Caja", "", "", 0, 1, 0, 1]]})
        inv = self.inv()
        R.escribir_salidas(inv, self.tmp / "salida")
        for p in (self.tmp / "salida").rglob("*"):
            if p.suffix in (".md", ".json"):
                self.assertNotIn("\u2014", p.read_text(encoding="utf-8"), p.name)
        self.assertIn("ALFA - SINTETICA", (next((self.tmp / "salida").glob("9000*/FICHA_EMPRESA.md"))).read_text(encoding="utf-8"))


class TestCli(unittest.TestCase):
    def test_carpeta_inexistente_devuelve_2(self):
        self.assertEqual(R.main(["/ruta/que/no/existe/para/nada"]), 2)

    def test_carpeta_limpia_de_una_empresa_devuelve_0(self):
        tmp = Path(tempfile.mkdtemp(prefix="rec_ok_"))
        try:
            xlsx(tmp / "Balance de prueba por terceros.xlsx", {"Balance": titulo(RAZ_A, NIT_A, DV_A, "Balance de prueba por terceros") +
                 [["Código cuenta contable", "Nombre cuenta contable", "Identificación tercero", "Nombre tercero",
                   "Saldo inicial", "Movimiento débito", "Movimiento crédito", "Saldo final"], ["11050501", "Caja", "", "", 0, 1, 0, 1]]})
            self.assertEqual(R.main([str(tmp)]), 0)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    unittest.main(verbosity=2)
