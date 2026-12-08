# -*- coding: utf-8 -*-
"""Pruebas de plantillas.py (papeles de trabajo y informes) y verificar_entregable.py.
Datos sinteticos inventados para la prueba."""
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

import plantillas as P
import verificar_entregable as V

EMPRESA = {"nit": "900000001", "dv": "2", "razon_social": "ALFA SINTETICA S.A.S."}
RAYA = chr(0x2014)


def armar_p2(materialidad=100000, sin_pruebas=False, primer_id=None):
    extra = {} if primer_id is None else {"primer_id": primer_id}
    pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31", materialidad=materialidad, **extra)
    pt.lectura(archivos=[("Balance de prueba", "balance.xlsx, hoja Balance, 2 filas transaccionales")],
               parametros=[("Materialidad (P1)", materialidad, "DOCUMENTO: PT-P1"), ("Corte", "31/12/2026", "DEFECTO DEL MÉTODO")],
               supuestos=["Signo: débito positivo"], normas=[("NIIF para las Pymes, Sección 11", False)])
    if not sin_pruebas:
        pt.hoja("Pruebas", ["tercero", "prueba", "saldo"], [["Proveedor Uno", "Saldo contrario", -500]], formatos={"saldo": "pesos"})
    pt.hallazgo(cuenta="22050101 Proveedores", tercero="Proveedor Uno", descripcion="Saldo contrario", valor=150000,
                norma="NIIF para las Pymes, Sección 11", responsable="Contador",
                asientos=[{"debito": "22050101 Proveedores", "credito": "13300501 Anticipos a proveedores (cuenta por crear)", "valor": 150000}])
    pt.hallazgo(cuenta="13050501 Clientes", tercero="Cliente Uno", descripcion="Saldo antiguo sin movimiento", valor=2000,
                norma=None, responsable="Contador")
    pt.control("Suma de saldos finales", esperado=0, obtenido=0, tolerancia=1)
    pt.control("Prueba de signo", na_motivo="No se evaluó: el balance no trae naturaleza de la cuenta")
    return pt


class TestPrioridad(unittest.TestCase):
    def test_umbrales_frente_a_materialidad(self):
        self.assertEqual(P.prioridad_por_materialidad(100000, 100000), "Alta")
        self.assertEqual(P.prioridad_por_materialidad(-100000, 100000), "Alta")
        self.assertEqual(P.prioridad_por_materialidad(5000, 100000), "Media")
        self.assertEqual(P.prioridad_por_materialidad(4999, 100000), "Baja")


class TestPapelTrabajo(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="ent_"))
        self.ruta = self.tmp / "PT-P2_Depuracion_Saldos_ALFA.xlsx"

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def guardar(self, pt=None):
        (pt or armar_p2()).guardar(self.ruta)
        return openpyxl.load_workbook(self.ruta)

    def test_hojas_en_el_orden_del_modulo(self):
        self.assertEqual(self.guardar().sheetnames, ["Lectura", "Pruebas", "Hallazgos", "Ajustes_propuestos", "Control"])

    def test_hallazgos_tiene_14_columnas_en_la_fila_6_y_ids_consecutivos(self):
        ws = self.guardar()["Hallazgos"]
        self.assertEqual([c.value for c in ws[6]][:14], ["id_hallazgo", "nit", "empresa", "ref_papel", "cuenta", "tercero", "descripcion",
                                                          "valor", "norma", "prioridad", "asiento_propuesto", "estado", "responsable", "fecha_limite"])
        self.assertEqual([ws.cell(7, 1).value, ws.cell(8, 1).value], ["H-P2-01", "H-P2-02"])
        self.assertEqual(ws.cell(7, 4).value, "PT-P2")

    def test_estado_y_prioridad_salen_del_asiento_y_de_la_materialidad(self):
        ws = self.guardar()["Hallazgos"]
        self.assertEqual((ws.cell(7, 12).value, ws.cell(7, 10).value), ("PROPUESTO", "Alta"))
        self.assertEqual((ws.cell(8, 12).value, ws.cell(8, 10).value), ("PRESUNTA", "Baja"))
        self.assertTrue(ws.cell(7, 11).value)  # asiento_propuesto resumido
        self.assertFalse(ws.cell(8, 11).value)

    def test_no_inventa_norma_ni_fecha(self):
        ws = self.guardar()["Hallazgos"]
        self.assertEqual(ws.cell(8, 9).value, "[POR VERIFICAR]")
        self.assertEqual(ws.cell(8, 14).value, "[NO DISPONIBLE]")

    def test_ajustes_cierran_con_totales_en_formula_y_diferencia(self):
        ws = self.guardar()["Ajustes_propuestos"]
        self.assertEqual([c.value for c in ws[6]][:8], ["id_hallazgo", "ref_papel", "Débito", "Crédito", "Tercero", "Valor", "Nota", "Estado"])
        self.assertEqual(ws.cell(7, 1).value, "H-P2-01")
        etiquetas = {str(ws.cell(r, 1).value): r for r in range(8, 14)}
        for et in ("Total débitos", "Total créditos", "Diferencia"):
            self.assertIn(et, etiquetas)
            self.assertTrue(str(ws.cell(etiquetas[et], 6).value).startswith("="))

    def test_control_sin_resultado_exige_motivo_y_no_es_ok_vacuo(self):
        pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31", materialidad=1)
        with self.assertRaises(ValueError):
            pt.control("Algo sin evaluar")
        ws = self.guardar()["Control"]
        filas = {ws.cell(r, 2).value: r for r in range(2, ws.max_row + 1) if ws.cell(r, 2).value}
        self.assertEqual(ws.cell(filas["Prueba de signo"], 7).value, "N/A")
        self.assertTrue(str(ws.cell(filas["Suma de saldos finales"], 7).value).startswith("="))

    def test_falta_hoja_obligatoria_falla_al_guardar(self):
        pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31", materialidad=1)
        with self.assertRaises(ValueError) as cm:
            pt.guardar(self.ruta)
        self.assertIn("Faltan hojas obligatorias", str(cm.exception))
        self.assertIn("Lectura", str(cm.exception))

    def test_estado_invalido_para_el_modulo_falla(self):
        pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31", materialidad=1)
        with self.assertRaises(ValueError):
            pt.hallazgo(cuenta="x", tercero="y", descripcion="z", valor=1, norma="n", responsable="c", estado="CONCILIACIÓN FISCAL")

    def test_parametros_con_fuente_y_amarillo_y_fuente_arial(self):
        wb = self.guardar()
        ws = wb["Lectura"]
        fila = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "Materialidad (P1)")
        self.assertEqual(ws.cell(fila, 3).value, "DOCUMENTO: PT-P1")
        self.assertEqual(ws.cell(fila, 2).fill.fgColor.rgb[-6:], "FFFF00")
        self.assertEqual(ws.cell(fila, 1).font.name, "Arial")

    def test_modulo_desconocido_o_sin_hallazgos_falla(self):
        with self.assertRaises(ValueError):
            P.PapelTrabajo("ZZ", EMPRESA, "2026-12-31")
        pt = P.PapelTrabajo("M8", EMPRESA, "2026-12-31")
        with self.assertRaises(ValueError) as cm:
            pt.hallazgo(cuenta="x", tercero="y", descripcion="z", valor=1, norma="n", responsable="c", prioridad="Baja")
        self.assertIn("no registra hallazgos", str(cm.exception))

    def test_parametro_sin_fuente_falla(self):
        for malo in (("Materialidad", 100), ("Materialidad", 100, "")):
            pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31")
            with self.assertRaises(ValueError) as cm:
                pt.lectura(parametros=[malo])
            self.assertIn("fuente", str(cm.exception))

    def test_hallazgo_rechaza_datos_mal_formados(self):
        base = dict(cuenta="x", tercero="y", descripcion="z", valor=1, norma="n", responsable="c", prioridad="Baja")
        casos = [({"valor": "100"}, "numérico"), ({"valor": True}, "numérico"), ({"prioridad": "Urgente"}, "prioridad"),
                 ({"estado": "PROPUESTO"}, "asiento"),
                 ({"asientos": [{"debito": "", "credito": "b", "valor": 1}]}, "débito"),
                 ({"asientos": [{"debito": "a", "credito": None, "valor": 1}]}, "débito"),
                 ({"asientos": [{"debito": "a", "credito": "b", "valor": 0}]}, "positivo"),
                 ({"asientos": [{"debito": "a", "credito": "b", "valor": -5}]}, "positivo"),
                 ({"asientos": [{"debito": "a", "credito": "b", "valor": "9"}]}, "positivo")]
        for cambios, palabra in casos:
            pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31", materialidad=1)
            with self.assertRaises(ValueError, msg=str(cambios)) as cm:
                pt.hallazgo(**{**base, **cambios})
            self.assertIn(palabra, str(cm.exception).lower(), str(cambios))
            self.assertEqual((pt.hallazgos, pt.asientos), ([], []), str(cambios))

    def test_un_asiento_malo_no_deja_residuos_de_los_buenos(self):
        pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31", materialidad=1)
        with self.assertRaises(ValueError):
            pt.hallazgo(cuenta="x", tercero="y", descripcion="z", valor=5, norma="n", responsable="c",
                        asientos=[{"debito": "a", "credito": "b", "valor": 5}, {"debito": "a", "credito": "b", "valor": 0}])
        self.assertEqual((pt.hallazgos, pt.asientos), ([], []))

    def test_guardar_no_deja_archivo_invalido_ni_pisa_uno_bueno(self):
        armar_p2().guardar(self.ruta)
        antes = self.ruta.read_bytes()
        malo = armar_p2()
        malo.hallazgos[0]["descripcion"] = f"Saldo {RAYA} contrario"
        with self.assertRaises(ValueError) as cm:
            malo.guardar(self.ruta)
        self.assertIn("RAYA_LARGA", str(cm.exception))
        self.assertEqual(self.ruta.read_bytes(), antes)
        otra = self.tmp / "otra" / "PT-P2_Depuracion_Saldos_BETA.xlsx"
        with self.assertRaises(ValueError):
            malo.guardar(otra)
        self.assertFalse(otra.exists())
        malo.guardar(otra, validar=False)
        self.assertTrue(otra.exists())

    def test_hallazgo_sin_responsable_falla(self):
        for vacio in ("", None):
            pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31", materialidad=1)
            with self.assertRaises(ValueError) as cm:
                pt.hallazgo(cuenta="x", tercero="y", descripcion="z", valor=1, norma="n", responsable=vacio)
            self.assertIn("responsable", str(cm.exception))
            self.assertEqual(pt.hallazgos, [])

    def test_primer_id_continua_la_numeracion_de_otro_papel_del_mismo_modulo(self):
        wb = self.guardar(armar_p2(primer_id=4))
        ws = wb["Hallazgos"]
        self.assertEqual([ws.cell(7, 1).value, ws.cell(8, 1).value], ["H-P2-04", "H-P2-05"])
        self.assertEqual(wb["Ajustes_propuestos"].cell(7, 1).value, "H-P2-04")  # el asiento sigue a su hallazgo
        self.assertEqual(V.verificar(self.ruta)["errores"], [])

    def test_hallazgo_devuelve_el_id_y_pasa_de_dos_a_tres_cifras(self):
        pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31", materialidad=100000, primer_id=99)
        ids = [pt.hallazgo(cuenta="13050501 Clientes", tercero="Cliente Uno", descripcion=f"Caso {i}", valor=2000, norma=None, responsable="Contador")
               for i in range(2)]
        self.assertEqual(ids, ["H-P2-99", "H-P2-100"])

    def test_primer_id_invalido_falla(self):
        for malo in (0, -1, 2.5, "3", True, None):
            with self.assertRaises(ValueError, msg=repr(malo)):
                P.PapelTrabajo("P2", EMPRESA, "2026-12-31", materialidad=100000, primer_id=malo)

    def test_sin_materialidad_ni_prioridad_falla(self):
        pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31")
        with self.assertRaises(ValueError):
            pt.hallazgo(cuenta="x", tercero="y", descripcion="z", valor=1, norma="n", responsable="c")

    def test_sin_materialidad_el_error_dice_como_seguir(self):
        pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31")
        with self.assertRaises(ValueError) as cm:
            pt.hallazgo(cuenta="x", tercero="y", descripcion="z", valor=1, norma="n", responsable="c")
        self.assertIn("SIN_DEFINIR", str(cm.exception))
        self.assertIn("P1", str(cm.exception))

    def test_sin_materialidad_la_prioridad_puede_quedar_sin_definir_si_se_pide_expresamente(self):
        self.assertEqual(P.SIN_DEFINIR, "Sin definir")
        pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31")
        pt.hallazgo(cuenta="x", tercero="y", descripcion="z", valor=1, norma="n", responsable="c", prioridad=P.SIN_DEFINIR)
        self.assertEqual(pt.hallazgos[0]["prioridad"], "Sin definir")

    def test_con_materialidad_la_prioridad_no_puede_quedar_sin_definir(self):
        pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31", materialidad=100000)
        with self.assertRaises(ValueError) as cm:
            pt.hallazgo(cuenta="x", tercero="y", descripcion="z", valor=1, norma="n", responsable="c", prioridad=P.SIN_DEFINIR)
        self.assertIn("materialidad", str(cm.exception).lower())
        self.assertEqual(pt.hallazgos, [])

    def test_la_hoja_lectura_declara_los_hallazgos_sin_prioridad(self):
        pt = P.PapelTrabajo("P2", EMPRESA, "2026-12-31")
        pt.lectura(archivos=[("Balance de prueba", "balance.xlsx")], parametros=[("Materialidad (P1)", None, "PENDIENTE")])
        pt.hoja("Pruebas", ["tercero", "prueba", "saldo"], [["Proveedor Uno", "Saldo contrario", -500]])
        for _ in range(2):
            pt.hallazgo(cuenta="x", tercero="y", descripcion="z", valor=1, norma="n", responsable="c", prioridad=P.SIN_DEFINIR)
        pt.control("Suma de saldos finales", esperado=0, obtenido=0)
        pt.guardar(self.ruta)
        ws = openpyxl.load_workbook(self.ruta)["Lectura"]
        textos = [str(c.value) for fila in ws.iter_rows() for c in fila if c.value]
        declaradas = [t for t in textos if "Sin definir" in t]
        self.assertEqual(len(declaradas), 1, textos)
        self.assertIn("2 hallazgo(s)", declaradas[0])
        self.assertIn("P1", declaradas[0])

    def test_la_hoja_lectura_no_dice_nada_de_prioridades_si_todas_estan_definidas(self):
        self.guardar()
        ws = openpyxl.load_workbook(self.ruta)["Lectura"]
        self.assertFalse([c.value for fila in ws.iter_rows() for c in fila if c.value and "Sin definir" in str(c.value)])


class TestInformeWord(unittest.TestCase):
    def test_ocho_secciones_en_orden_y_aviso_al_final(self):
        tmp = Path(tempfile.mkdtemp(prefix="ent_w_"))
        try:
            pt = armar_p2()
            inf = P.InformeWord("P2", EMPRESA, "2026-12-31")
            for n in range(1, 9):
                inf.seccion(n, [f"Texto de la sección {n}."])
            inf.tabla_hallazgos(pt.hallazgos)
            ruta = tmp / "Informe_PT-P2_ALFA.docx"
            inf.guardar(ruta)
            d = docx.Document(str(ruta))
            titulos = [p.text for p in d.paragraphs if p.style.name.startswith("Heading")]
            self.assertEqual([t.split(".")[0] for t in titulos if t[:1].isdigit()], ["1", "2", "3", "4", "5", "6", "7", "8"])
            self.assertEqual(d.paragraphs[-1].text, P.DISCLAIMER)
            self.assertEqual(len(d.tables[0].rows), 3)  # encabezado + 2 hallazgos
            self.assertEqual(len(d.tables[0].columns), 6)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


    def test_modulo_desconocido_y_seccion_fuera_de_rango_fallan(self):
        with self.assertRaises(ValueError):
            P.InformeWord("ZZ", EMPRESA, "2026-12-31")
        inf = P.InformeWord("P2", EMPRESA, "2026-12-31")
        for n in (0, 9):
            with self.assertRaises(ValueError):
                inf.seccion(n, ["x"])

    def test_informe_se_valida_antes_de_quedar_en_su_sitio(self):
        tmp = Path(tempfile.mkdtemp(prefix="ent_w3_"))
        try:
            inf = P.InformeWord("P2", EMPRESA, "2026-12-31")
            for n in range(1, 9):
                inf.seccion(n, [f"Texto {n}."])
            inf.seccion(3, [f"Prueba {RAYA} con raya larga"])
            ruta = tmp / "Informe_PT-P2_ALFA.docx"
            with self.assertRaises(ValueError) as cm:
                inf.guardar(ruta)
            self.assertIn("RAYA_LARGA", str(cm.exception))
            self.assertFalse(ruta.exists())
            inf.guardar(ruta, validar=False)
            self.assertTrue(ruta.exists())
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_informe_con_secciones_vacias_no_se_guarda(self):
        tmp = Path(tempfile.mkdtemp(prefix="ent_w2_"))
        try:
            inf = P.InformeWord("P2", EMPRESA, "2026-12-31")
            for n in range(1, 8):  # falta la sección 8
                inf.seccion(n, ["Texto."])
            ruta = tmp / "Informe_PT-P2_ALFA.docx"
            with self.assertRaises(ValueError) as cm:
                inf.guardar(ruta)
            self.assertIn("[8]", str(cm.exception))
            self.assertFalse(ruta.exists())
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


class TestVerificador(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="ver_"))
        self.ruta = self.tmp / "PT-P2_Depuracion_Saldos_ALFA.xlsx"
        armar_p2().guardar(self.ruta)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def tocar(self, hoja, celda, valor):
        wb = openpyxl.load_workbook(self.ruta)
        wb[hoja][celda] = valor
        wb.save(self.ruta)

    def codigos(self, **kw):
        return [e["codigo"] for e in V.verificar(self.ruta, **kw)["errores"]]

    def test_papel_valido_no_tiene_errores_y_se_reconoce_el_modulo(self):
        r = V.verificar(self.ruta)
        self.assertEqual(r["errores"], [])
        self.assertEqual(r["modulo"], "P2")

    def test_detecta_raya_larga(self):
        self.tocar("Hallazgos", "G7", f"Saldo {RAYA} contrario")
        self.assertIn("RAYA_LARGA", self.codigos())

    def test_detecta_marcadores_sin_reemplazar(self):
        self.tocar("Hallazgos", "G7", "Saldo contrario de [RAZÓN SOCIAL]")
        self.assertIn("MARCADOR_SIN_REEMPLAZAR", self.codigos())

    def test_permite_los_marcadores_oficiales(self):
        self.tocar("Hallazgos", "G7", "Saldo [POR VERIFICAR] y [NO DISPONIBLE] y [JUICIO DEL CONTADOR]")
        self.assertNotIn("MARCADOR_SIN_REEMPLAZAR", self.codigos())

    def test_detecta_textos_de_plantilla_entre_angulos_que_nadie_lleno(self):
        """CLAUDE.md trae un fragmento con «<qué pasó y por qué importa>»: copiarlo sin llenar no puede pasar por entregado."""
        for texto in ("Cliente: <nombre del cliente>", "<qué pasó y por qué importa>", "Ver <ruta relativa>; <qué entendiste del archivo>",
                      "Cuenta <código> sin movimiento", "Responsable (<cargo>)"):
            self.tocar("Hallazgos", "G7", texto)
            self.assertIn("MARCADOR_SIN_REEMPLAZAR", self.codigos(), texto)

    def test_los_signos_de_comparacion_y_las_formulas_no_son_textos_de_plantilla(self):
        for texto in ("Si el saldo < materialidad y el total > 0", "Variación > 5 % o < -5 %", "Entre 1305 <> 1310", "Valor <= 100 y >= 50", "a<b y c>d",
                      "Rango <1> y <2>", "=SUMPRODUCT((A1:A9<B1)*(C1:C9>0))", '=IF(A1<B1,"menor","mayor")>0'):
            self.tocar("Hallazgos", "G7", texto)
            self.assertNotIn("MARCADOR_SIN_REEMPLAZAR", self.codigos(), texto)

    def test_el_word_con_un_texto_de_plantilla_sin_llenar_falla(self):
        inf = P.InformeWord("P2", EMPRESA, "2026-12-31")
        for n in range(1, 9):
            inf.seccion(n, [f"Texto {n}."])
        ruta = self.tmp / "Informe_PT-P2_ALFA.docx"
        inf.guardar(ruta)
        self.assertEqual(V.verificar(ruta)["errores"], [])
        d = docx.Document(ruta)
        next(p for p in d.paragraphs if p.text == "Texto 3.").text = "Conclusión: <lo que concluyes y por qué>"
        d.save(ruta)
        self.assertIn("MARCADOR_SIN_REEMPLAZAR", [e["codigo"] for e in V.verificar(ruta)["errores"]])

    def test_guardar_no_deja_pasar_un_texto_de_plantilla_sin_llenar(self):
        malo = armar_p2()
        malo.hallazgos[0]["descripcion"] = "<qué pasó y por qué importa>"
        with self.assertRaises(ValueError) as cm:
            malo.guardar(self.ruta)
        self.assertIn("MARCADOR_SIN_REEMPLAZAR", str(cm.exception))

    def test_los_textos_de_un_agente_o_un_comando_si_pueden_llevar_angulos(self):
        """Los .md de agentes y comandos escriben «<carpeta>» a propósito: la regla es para los entregables, no para las instrucciones."""
        ruta = self.tmp / "instrucciones.md"
        ruta.write_text("Corre `estado_empresa.py <carpeta_empresa> --siguiente --json` y lee <la ficha de la empresa>.", encoding="utf-8")
        self.assertEqual(V.verificar(ruta)["errores"], [])
        html = self.tmp / "tablero.html"
        html.write_text("<div class=\"tarjeta\"><span>Total</span></div>", encoding="utf-8")
        self.assertEqual(V.verificar(html)["errores"], [])

    def test_detecta_datos_de_las_empresas_del_curso(self):
        self.tocar("Lectura", "A3", "Cliente: Distribuciones Sabana Norte")
        self.assertIn("DATO_DEL_CURSO", self.codigos())
        self.tocar("Lectura", "A3", "NIT 999.123.456-7")
        self.assertIn("DATO_DEL_CURSO", self.codigos())

    def test_el_nit_del_curso_se_reconoce_por_su_contexto(self):
        for texto in ("NIT 999.123.456-7", "NIT: 999123456", "Nit 999 123 456", "N.I.T. 999.123.456", "NIT No. 999123456", "NIT999123456",
                      "Proveedor 999.123.456-7", "Tercero 999123456 - 7", "999123456", "  999.123.456  "):
            self.tocar("Lectura", "A3", texto)
            self.assertIn("DATO_DEL_CURSO", self.codigos(), texto)

    def test_una_cifra_grande_que_empieza_por_999_no_es_un_nit(self):
        for texto in ("Saldo de $ 999.123.456", "Total 999.500.000 pesos", "Diferencia de $ 999.123.456,50", "Código 1999123456",
                      "Referencia 999123456789", "Unit 999.123.456", "NITRO 999.123.456", "Entre 999.123.456 y 1.000.000.000", "NIT 800.123.456-1 con saldo 999.500.000"):
            self.tocar("Lectura", "A3", texto)
            self.assertNotIn("DATO_DEL_CURSO", self.codigos(), texto)

    def test_en_un_json_la_cifra_no_es_nit_pero_el_campo_nit_si(self):
        ruta = self.tmp / "datos.json"
        ruta.write_text('{"saldo":999500000,"texto":"Diferencia de $ 999.500.000","lista":[999123456,999.5]}', encoding="utf-8")
        self.assertEqual(V.verificar(ruta)["errores"], [])
        ruta.write_text('{"nit": "999123456"}', encoding="utf-8")
        self.assertIn("DATO_DEL_CURSO", [e["codigo"] for e in V.verificar(ruta)["errores"]])
        ruta.write_text('{"nit":"999.123.456-7"}', encoding="utf-8")
        self.assertIn("DATO_DEL_CURSO", [e["codigo"] for e in V.verificar(ruta)["errores"]])

    def restaurar(self):
        armar_p2().guardar(self.ruta)

    def avisos(self, **kw):
        return [a["codigo"] for a in V.verificar(self.ruta, **kw)["avisos"]]

    def test_detecta_marcador_de_plantilla_con_llaves(self):
        self.tocar("Lectura", "A3", "Informe de {EMPRESA}")
        self.assertIn("MARCADOR_SIN_REEMPLAZAR", self.codigos())

    def test_detecta_columnas_alteradas_en_hallazgos_y_ajustes(self):
        self.tocar("Hallazgos", "G6", "detalle")
        self.assertIn("COLUMNAS_HALLAZGO", self.codigos())
        self.restaurar()
        self.tocar("Ajustes_propuestos", "C6", "Cuenta débito")
        self.assertIn("COLUMNAS_ASIENTO", self.codigos())

    def test_detecta_prioridad_valor_y_referencia_invalidos(self):
        for celda, valor, codigo in (("J7", "Urgente", "PRIORIDAD_INVALIDA"), ("H7", "mucho", "VALOR_NO_NUMERICO"), ("D7", "PT-P5", "REF_PAPEL")):
            self.restaurar()
            self.tocar("Hallazgos", celda, valor)
            self.assertIn(codigo, self.codigos(), codigo)

    def test_prioridad_sin_definir_se_acepta_pero_avisa(self):
        self.tocar("Hallazgos", "J7", "Sin definir")
        self.tocar("Hallazgos", "J8", "Sin definir")
        self.assertNotIn("PRIORIDAD_INVALIDA", self.codigos())
        avisos = [a for a in V.verificar(self.ruta)["avisos"] if a["codigo"] == "PRIORIDAD_SIN_DEFINIR"]
        self.assertEqual(len(avisos), 1, avisos)
        self.assertIn("2 hallazgo(s)", avisos[0]["mensaje"])
        self.assertIn("P1", avisos[0]["mensaje"])

    def test_sin_prioridades_sin_definir_no_hay_aviso(self):
        self.assertNotIn("PRIORIDAD_SIN_DEFINIR", self.avisos())

    def test_detecta_campos_vacios_en_hallazgos(self):
        for col in "BCGIMN":  # nit, empresa, descripcion, norma, responsable, fecha_limite
            self.restaurar()
            self.tocar("Hallazgos", f"{col}7", None)
            self.assertIn("CAMPO_VACIO", self.codigos(), col)

    def test_detecta_valor_de_asiento_invalido_y_totales_faltantes(self):
        for malo in (-5, 0, "x"):
            self.restaurar()
            self.tocar("Ajustes_propuestos", "F7", malo)
            self.assertIn("ASIENTO_VALOR", self.codigos(), repr(malo))
        self.restaurar()
        self.assertNotIn("SIN_TOTALES", self.avisos())
        wb = openpyxl.load_workbook(self.ruta)
        ws = wb["Ajustes_propuestos"]
        for r in range(8, ws.max_row + 1):
            ws.cell(r, 1).value = None
        wb.save(self.ruta)
        self.assertIn("SIN_TOTALES", self.avisos())

    def test_sin_libreoffice_avisa_que_no_se_recalculo(self):
        with mock.patch.object(V, "recalcular_xlsx", return_value=(False, "sin LibreOffice")):
            r = V.verificar(self.ruta, recalcular=True)
        self.assertIn("SIN_RECALCULO", [a["codigo"] for a in r["avisos"]])
        self.assertEqual(r["errores"], [])

    def test_sin_libreoffice_el_aviso_dice_que_las_formulas_se_calcularan_al_abrir_en_excel(self):
        with mock.patch.object(V, "buscar_soffice", return_value=None):
            r = V.verificar(self.ruta, recalcular=True)
        aviso = next(a for a in r["avisos"] if a["codigo"] == "SIN_RECALCULO")
        self.assertEqual(aviso["mensaje"], "LibreOffice no está disponible en este equipo. Las fórmulas se calcularán al abrir el archivo en Excel.")
        self.assertEqual(r["errores"], [])

    def test_detecta_cada_una_de_las_empresas_del_curso(self):
        nombres = ("Logística Integral del Caribe S.A.S.", "Logística Caribe", "Distribuciones Sabana Norte",
                   "TecnoAndina Servicios", "Alimentos Cordillera")
        for n in nombres:
            self.tocar("Lectura", "A3", f"Cliente: {n}")
            self.assertIn("DATO_DEL_CURSO", self.codigos(), n)

    def test_terminos_propios_prohibidos_se_detectan_sin_importar_tildes_ni_mayusculas(self):
        self.tocar("Lectura", "A3", "Cliente: INVERSIONES Ñandú DEL SUR")
        self.assertNotIn("DATO_DEL_CURSO", self.codigos())
        self.assertIn("DATO_DEL_CURSO", self.codigos(prohibidos=["inversiones nandu del sur"]))

    def test_detecta_id_duplicado_y_prefijo_incorrecto(self):
        self.tocar("Hallazgos", "A8", "H-P2-01")
        self.assertIn("ID_DUPLICADO", self.codigos())
        self.tocar("Hallazgos", "A8", "H-P5-02")
        self.assertIn("ID_PREFIJO", self.codigos())

    def test_detecta_estado_invalido_y_propuesto_sin_asiento(self):
        self.tocar("Hallazgos", "L8", "APROBADO")
        self.assertIn("ESTADO_INVALIDO", self.codigos())
        self.tocar("Hallazgos", "L8", "PROPUESTO")
        self.assertIn("PROPUESTO_SIN_ASIENTO", self.codigos())

    def test_propuesto_con_filas_de_asiento_pero_sin_resumen_del_asiento(self):
        self.tocar("Hallazgos", "K7", None)  # asiento_propuesto vacío, pero Ajustes_propuestos sí trae el asiento
        errores = [e for e in V.verificar(self.ruta)["errores"] if e["codigo"] == "PROPUESTO_SIN_ASIENTO"]
        self.assertEqual(len(errores), 1)
        self.assertIn("no trae asiento", errores[0]["mensaje"])

    def test_propuesto_con_resumen_pero_sin_filas_en_ajustes(self):
        self.tocar("Hallazgos", "L8", "PROPUESTO")
        self.tocar("Hallazgos", "K8", "D 1 / C 2 por $1")
        errores = [e for e in V.verificar(self.ruta)["errores"] if e["codigo"] == "PROPUESTO_SIN_ASIENTO"]
        self.assertEqual(len(errores), 1)
        self.assertIn("no tiene filas en Ajustes_propuestos", errores[0]["mensaje"])

    def test_detecta_asiento_con_id_inexistente_o_sin_contrapartida(self):
        self.tocar("Ajustes_propuestos", "A7", "H-P2-99")
        self.assertIn("ASIENTO_ID_INEXISTENTE", self.codigos())
        self.tocar("Ajustes_propuestos", "A7", "H-P2-01")
        self.tocar("Ajustes_propuestos", "D7", None)
        self.assertIn("ASIENTO_DESCUADRADO", self.codigos())

    def test_detecta_hoja_obligatoria_faltante(self):
        wb = openpyxl.load_workbook(self.ruta)
        del wb["Control"]
        wb.save(self.ruta)
        self.assertIn("HOJA_FALTANTE", self.codigos())

    def test_cli_codigos_de_salida(self):
        self.assertEqual(V.main([str(self.ruta)]), 0)
        self.tocar("Hallazgos", "G7", f"x {RAYA} y")
        self.assertEqual(V.main([str(self.ruta)]), 1)
        self.assertEqual(V.main([str(self.tmp / "no_existe.xlsx")]), 2)

    def test_docx_sin_aviso_o_sin_secciones_falla(self):
        d = docx.Document()
        d.add_heading("1. Introducción", level=1)
        d.add_paragraph("texto")
        ruta = self.tmp / "Informe_PT-P2_ALFA.docx"
        d.save(ruta)
        c = [e["codigo"] for e in V.verificar(ruta)["errores"]]
        self.assertIn("SIN_AVISO_IA", c)
        self.assertIn("SECCION_FALTANTE", c)

    def test_informe_generado_por_la_plantilla_pasa(self):
        inf = P.InformeWord("P2", EMPRESA, "2026-12-31")
        for n in range(1, 9):
            inf.seccion(n, [f"Texto {n}."])
        ruta = self.tmp / "Informe_PT-P2_ALFA.docx"
        inf.guardar(ruta)
        self.assertEqual(V.verificar(ruta)["errores"], [])

    @unittest.skipUnless(shutil.which("soffice"), "requiere LibreOffice")
    def test_recalculo_inyecta_valores_y_detecta_errores_de_formula(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Hoja"
        ws["A1"], ws["A2"], ws["A3"], ws["B1"] = 2, 3, "=SUM(A1:A2)", "=1/0"
        ruta = self.tmp / "f.xlsx"
        wb.save(ruta)
        ok, _ = V.recalcular_xlsx(ruta)
        self.assertTrue(ok)
        self.assertEqual(openpyxl.load_workbook(ruta, data_only=True)["Hoja"]["A3"].value, 5)
        self.assertEqual(openpyxl.load_workbook(ruta)["Hoja"]["A3"].value, "=SUM(A1:A2)")  # la formula se conserva
        r = V.verificar(ruta, modulo=None, recalcular=True)
        self.assertIn("FORMULA_CON_ERROR", [e["codigo"] for e in r["errores"]])


class TestFuncionesComunes(unittest.TestCase):
    def hoja(self):
        return openpyxl.Workbook().active

    def test_titulo_en_cuatro_filas_con_leyenda_y_sin_espacio_sobrante(self):
        ws = self.hoja()
        P.escribir_titulo(ws, "", "Matriz consolidada", EMPRESA, "2026-12-31")
        self.assertEqual(ws["A1"].value, "Matriz consolidada")
        self.assertEqual(ws["A2"].value, "ALFA SINTETICA S.A.S. · NIT 900000001-2")
        self.assertEqual(ws["A3"].value, "Corte: 2026-12-31")
        self.assertEqual(ws["A4"].value, P.LEYENDA_IA)
        self.assertEqual((ws["A1"].font.name, ws["A1"].font.bold, ws["A2"].font.name), ("Arial", True, "Arial"))
        P.escribir_titulo(ws, "PT-P2", "Algo", EMPRESA, "2026-12-31", periodo="2026-11", materialidad=1500000)
        self.assertEqual(ws["A1"].value, "PT-P2 Algo")
        self.assertEqual(ws["A3"].value, "Corte: 2026-12-31 · Período: 2026-11 · Materialidad: 1.500.000")
        P.escribir_titulo(ws, "X", "Y", {"nit": "900000009"}, "2026-12-31")
        self.assertEqual(ws["A2"].value, "RAZÓN SOCIAL PENDIENTE · NIT 900000009")

    def test_tabla_con_encabezado_formato_parametros_y_panel_congelado(self):
        ws = self.hoja()
        P.escribir_tabla(ws, ["Concepto", "Valor"], [["x", 1500], ["y", "=B7*2"]], formatos={"Valor": "pesos"}, param=["B8"])
        self.assertEqual([ws["A6"].value, ws["B6"].value], ["Concepto", "Valor"])
        self.assertEqual((ws["A6"].font.bold, ws["A6"].font.color.rgb[-6:], ws["A6"].fill.fgColor.rgb[-6:]), (True, "FFFFFF", "1F3864"))
        self.assertEqual((ws["B7"].number_format, ws["B8"].value), (P.FORMATOS["pesos"], "=B7*2"))
        self.assertEqual((ws["B8"].fill.fgColor.rgb[-6:], ws["B8"].font.color.rgb[-6:]), ("FFFF00", "0000FF"))
        self.assertEqual(ws["A7"].font.name, "Arial")
        self.assertEqual(ws.freeze_panes, "A7")
        self.assertGreaterEqual(ws.column_dimensions["A"].width, 12)
        ws2 = self.hoja()
        P.escribir_tabla(ws2, ["a"], [["x"]], fila_enc=3)
        self.assertEqual((ws2["A3"].value, ws2["A4"].value, ws2.freeze_panes), ("a", "x", "A4"))

    def test_controles_con_resultado_van_en_formula_y_sin_resultado_son_na_con_motivo(self):
        ws = self.hoja()
        P.escribir_controles(ws, [P.normalizar_control("Cuadre", esperado=0, obtenido=5, tolerancia=1),
                                  P.normalizar_control("Sin datos", na_motivo="No llegó el balance")])
        self.assertEqual([ws.cell(6, j).value for j in range(1, 9)], ["#", "Control", "Esperado", "Obtenido", "Diferencia", "Tolerancia", "Estado", "Nota"])
        self.assertEqual([ws["E7"].value, ws["G7"].value], ["=D7-C7", '=IF(ABS(E7)<=F7,"OK","REVISAR")'])
        self.assertEqual([ws[c].value for c in ("D8", "E8", "G8", "H8")], ["N/A", "N/A", "N/A", "No llegó el balance"])
        ws3 = self.hoja()
        P.escribir_controles(ws3, [P.normalizar_control("Uno", esperado=1, obtenido=1)], fila_enc=2)
        self.assertEqual(ws3["E3"].value, "=D3-C3")

    def test_control_sin_resultado_ni_motivo_falla(self):
        with self.assertRaises(ValueError):
            P.normalizar_control("Algo")
        self.assertEqual(P.normalizar_control("Uno", esperado=1, obtenido=1, nota="n")["nota"], "n")
        self.assertTrue(P.normalizar_control("Dos", na_motivo="porque sí")["na"])


class TestNombres(unittest.TestCase):
    def test_nombre_corto_de_la_empresa(self):
        casos = [({"razon_social": "ALFA SINTETICA S.A.S."}, "ALFA_SINTETICA"),
                 ({"razon_social": "Beta & Cía. Ltda."}, "BETA_CIA"),
                 ({"razon_social": "Inversiones Ñandú S.A."}, "INVERSIONES_NANDU"),
                 ({"razon_social": "GAMA S. A. S."}, "GAMA"),
                 ({"razon_social": None, "nit": "900000009"}, "900000009"),
                 ({"razon_social": "ASOCIACION NACIONAL DE PRODUCTORES Y EXPORTADORES DE FLORES"}, "ASOCIACION_NACIONAL_DE")]
        for emp, esperado in casos:
            self.assertEqual(P.empresa_corta(emp), esperado, emp)

    def test_nombre_de_los_entregables_sale_del_registro(self):
        self.assertEqual(P.nombre_entregable("P2", "excel", EMPRESA), "PT-P2_Depuracion_Saldos_ALFA_SINTETICA.xlsx")
        self.assertEqual(P.nombre_entregable("P2", "word", EMPRESA), "Informe_PT-P2_ALFA_SINTETICA.docx")
        self.assertEqual(P.nombre_entregable("BANCOS", "excel", EMPRESA, periodo="2026-11"), "Conciliacion_Bancaria_ALFA_SINTETICA_NOV2026.xlsx")
        self.assertEqual(P.nombre_entregable("BANCOS", "excel", EMPRESA, periodo="2026-01"), "Conciliacion_Bancaria_ALFA_SINTETICA_ENE2026.xlsx")
        self.assertEqual(P.nombre_entregable("M9", "excel", EMPRESA, anio=2026), "Indice_Expediente_Cierre_2026.xlsx")
        self.assertEqual(P.nombre_entregable("M9", "word", EMPRESA, anio=2026), "Notas_EEFF_2026_ALFA_SINTETICA.docx")

    def test_nombre_exige_los_datos_que_la_plantilla_pide_y_no_inventa(self):
        with self.assertRaises(ValueError):
            P.nombre_entregable("BANCOS", "excel", EMPRESA)  # falta el período
        with self.assertRaises(ValueError):
            P.nombre_entregable("M9", "excel", EMPRESA)  # falta el año
        with self.assertRaises(ValueError):
            P.nombre_entregable("REC", "word", EMPRESA)  # no tiene Word
        with self.assertRaises(ValueError):
            P.nombre_entregable("ZZ", "excel", EMPRESA)
        with self.assertRaises(ValueError):
            P.nombre_entregable("P2", "pdf", EMPRESA)


    def test_sufijo_de_periodo_va_antes_de_la_extension(self):
        base = P.nombre_entregable("P12", "excel", EMPRESA)
        self.assertEqual(base, "PT-IVA_Papel_Trabajo_300_ALFA_SINTETICA.xlsx")
        self.assertEqual(P.con_sufijo(base, "2026P02"), "PT-IVA_Papel_Trabajo_300_ALFA_SINTETICA_2026P02.xlsx")
        self.assertEqual(P.con_sufijo(P.nombre_entregable("P12", "word", EMPRESA), "2026P06"), "Informe_PT-IVA_ALFA_SINTETICA_2026P06.docx")
        self.assertEqual(P.con_sufijo("PT-IVA_x.v2.xlsx", "2026P12"), "PT-IVA_x.v2_2026P12.xlsx")  # solo cuenta la última extensión

    def test_sufijo_de_periodo_exige_su_formato(self):
        base = "PT-IVA_Papel_Trabajo_300_ALFA_SINTETICA.xlsx"
        for malo in ("", "2026", "2026P2", "26P02", "2026P00", "2026P13", "2026-02", "2026p02", " 2026P02", "2026P02\n", None, 202602):
            with self.assertRaises(ValueError, msg=repr(malo)):
                P.con_sufijo(base, malo)

    def test_sufijo_de_periodo_no_se_aplica_dos_veces_ni_a_un_nombre_sin_extension(self):
        con = P.con_sufijo("PT-IVA_Papel_Trabajo_300_ALFA_SINTETICA.xlsx", "2026P02")
        for malo in (con, "sin_extension", ".xlsx", "", None):
            with self.assertRaises(ValueError, msg=repr(malo)):
                P.con_sufijo(malo, "2026P03")

    def test_el_verificador_reconoce_el_modulo_con_o_sin_sufijo_de_periodo(self):
        # prueba de caracterización: el agente P12 depende de que el sufijo no cambie el módulo que el verificador deduce del nombre
        reg = P.cargar_registro()
        for nombre in ("PT-IVA_Papel_Trabajo_300_ALFA_SINTETICA.xlsx", "PT-IVA_Papel_Trabajo_300_ALFA_SINTETICA_2026P02.xlsx",
                       "Informe_PT-IVA_ALFA_SINTETICA_2026P02.docx"):
            self.assertEqual(V.modulo_de_archivo(nombre, reg), "P12", nombre)


    def test_el_periodo_se_lee_del_nombre_de_la_conciliacion_y_del_iva(self):
        casos = {
            "Conciliacion_Bancaria_ALFA_SINTETICA_ENE2026.xlsx": ("ENE2026", 202601),
            "Conciliacion_Bancaria_ALFA_SINTETICA_DIC2026.xlsx": ("DIC2026", 202612),
            "Conciliacion_Bancaria_ALFA_SINTETICA_nov2026.xlsx": ("NOV2026", 202611),
            "Conciliacion_Bancaria_ALFA_SINTETICA_NOV2026_v0.xlsx": ("NOV2026", 202611),
            "PT-IVA_Papel_Trabajo_300_ALFA_SINTETICA_2026P02.xlsx": ("2026P02", 202602),
            "Informe_PT-IVA_ALFA_SINTETICA_2026P06.docx": ("2026P06", 202606),
            "PT-IVA_Papel_Trabajo_300_ALFA_SINTETICA_2026P02_v0.xlsx": ("2026P02", 202602),
            "Conciliacion_Bancaria_MAY2020_NOV2026.xlsx": ("NOV2026", 202611),  # vale el último: la empresa podría llamarse MAY2020
        }
        for nombre, esperado in casos.items():
            self.assertEqual(P.periodo_de_nombre(nombre), esperado, nombre)

    def test_un_nombre_sin_periodo_reconocible_no_inventa_uno(self):
        for nombre in ("PT-P2_Depuracion_Saldos_ALFA_SINTETICA.xlsx", "PT-IVA_Papel_Trabajo_300_ALFA_SINTETICA.xlsx",
                       "Indice_Expediente_Cierre_2026.xlsx", "PT-IVA_x_ALFA_2026P13.xlsx", "PT-IVA_x_ALFA_2026P00.xlsx",
                       "Conciliacion_Bancaria_ALFA_XYZ2026.xlsx", "Conciliacion_Bancaria_ALFANOV2026.xlsx",
                       "Conciliacion_Bancaria_ALFA_NOV26.xlsx", ""):
            self.assertIsNone(P.periodo_de_nombre(nombre), nombre)

    def test_el_periodo_que_se_pone_en_el_nombre_es_el_que_se_lee(self):
        for n in range(1, 13):
            iva = P.con_sufijo(P.nombre_entregable("P12", "excel", EMPRESA), f"2026P{n:02d}")
            self.assertEqual(P.periodo_de_nombre(iva), (f"2026P{n:02d}", 202600 + n))
            banco = P.nombre_entregable("BANCOS", "excel", EMPRESA, periodo=f"2026-{n:02d}")
            self.assertEqual(P.periodo_de_nombre(banco), (P._MESES[n - 1] + "2026", 202600 + n))


class TestTotalesAjustes(unittest.TestCase):
    @unittest.skipUnless(shutil.which("soffice"), "requiere LibreOffice")
    def test_totales_calculan_y_la_diferencia_detecta_un_asiento_a_medias(self):
        tmp = Path(tempfile.mkdtemp(prefix="ent_t_"))
        try:
            ruta = tmp / "PT-P2_Depuracion_Saldos_ALFA.xlsx"
            armar_p2().guardar(ruta)
            V.recalcular_xlsx(ruta)
            ws = openpyxl.load_workbook(ruta, data_only=True)["Ajustes_propuestos"]
            vals = {ws.cell(r, 1).value: ws.cell(r, 6).value for r in range(8, 14) if ws.cell(r, 1).value}
            self.assertEqual((vals["Total débitos"], vals["Total créditos"], vals["Diferencia"]), (150000, 150000, 0))
            wb = openpyxl.load_workbook(ruta)
            wb["Ajustes_propuestos"]["D7"] = None  # asiento a medias
            wb.save(ruta)
            V.recalcular_xlsx(ruta)
            ws = openpyxl.load_workbook(ruta, data_only=True)["Ajustes_propuestos"]
            self.assertEqual(ws.cell(11, 6).value, 150000)
            ctl = openpyxl.load_workbook(ruta, data_only=True)["Control"]
            estados = [ctl.cell(r, 7).value for r in range(7, ctl.max_row + 1)]
            self.assertIn("REVISAR", estados)
            self.assertIn("N/A", estados)
            r = V.verificar(ruta, recalcular=True)
            self.assertIn("CONTROL_REVISAR", [a["codigo"] for a in r["avisos"]])
            self.assertGreaterEqual(r["controles"]["REVISAR"], 1)
            self.assertGreaterEqual(r["controles"]["N/A"], 1)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    unittest.main(verbosity=2)
