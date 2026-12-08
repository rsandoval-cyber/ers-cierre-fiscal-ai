# -*- coding: utf-8 -*-
"""Pruebas del plan de trabajo (PLAN_DE_TRABAJO.md) y de build/build_plan.py, que genera su tabla de módulos desde modulos.json.

La tabla no se escribe a mano: si el registro cambia (otro mínimo, otro entregable, otro orden), el plan que lee el contador cambia con él.
"""
import contextlib
import io
import json
import re
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))
sys.path.insert(0, str(RAIZ / "build"))

import build_plan as BP  # noqa: E402
import verificar_entregable as V  # noqa: E402

RAYA = chr(0x2014)
REGISTRO = json.loads((RAIZ / "modulos.json").read_text(encoding="utf-8"))
PLAN = RAIZ / "PLAN_DE_TRABAJO.md"

TIPOS = {"balance": "Balance de prueba por tercero (saldo inicial, débitos, créditos y saldo final)", "balance_ajustado": "Balance ajustado (con asientos)",
         "libro": "Libro de bancos", "extracto": "Extracto bancario"}
MODS = [
    {"id": "REC", "slug": "00-recepcion", "nombre": "Recepción", "onda": 0, "modo": "automatico", "depende_de": [], "usa_si_existe": [], "minimo": [],
     "entregables": {"excel": "Inventario_Recepcion.xlsx", "word": None}},
    {"id": "P2", "slug": "p2-depuracion", "nombre": "Depuración de saldos", "onda": 2, "modo": "automatico", "depende_de": ["P1"], "usa_si_existe": [],
     "minimo": [["balance"]], "entregables": {"excel": "PT-P2_{EMPRESA}.xlsx", "word": "Informe_PT-P2_{EMPRESA}.docx"}},
    {"id": "P4", "slug": "p4-circularizacion", "nombre": "Circularización", "onda": 3, "modo": "tres_turnos", "depende_de": ["P1"], "usa_si_existe": ["P2", "P3"],
     "minimo": [["balance"]], "entregables": {"excel": "PT-P4_{EMPRESA}.xlsx", "word": None}},
    {"id": "BANCOS", "slug": "bancos-conciliacion", "nombre": "Conciliación bancaria", "onda": 2, "modo": "por_periodo", "depende_de": [], "usa_si_existe": [],
     "minimo": [["libro"], ["extracto"]], "entregables": {"excel": "Conciliacion_{EMPRESA}_{MMMAAAA}.xlsx", "word": None}},
    {"id": "M9", "slug": "m9-notas", "nombre": "Notas", "onda": 5, "modo": "final", "depende_de": ["P9"], "usa_si_existe": [],
     "minimo": [["balance_ajustado", "balance"]], "entregables": {"excel": "Indice_{AAAA}.xlsx", "word": "Notas_{AAAA}_{EMPRESA}.docx"}},
    {"id": "REV", "slug": "99-revisor", "nombre": "Revisión independiente", "onda": 6, "modo": "final", "depende_de": [], "usa_si_existe": [], "minimo": [],
     "entregables": {"excel": "Informe_{EMPRESA}.md", "word": None}},
]


def filas(t):
    return [[c.strip() for c in l.strip().strip("|").split("|")] for l in t.splitlines()[2:]]


class TestTabla(unittest.TestCase):
    def setUp(self):
        self.t = BP.tabla(MODS, TIPOS)
        self.f = {r[1]: r for r in filas(self.t)}

    def test_trae_encabezado_separador_y_una_fila_por_modulo_en_el_orden_del_registro(self):
        lineas = self.t.splitlines()
        self.assertEqual(lineas[0], "| Ola | Módulo | Qué hace | Agente | Modo | Mínimo para correr | Depende de | Entregables |")
        self.assertEqual(lineas[1], "|---|---|---|---|---|---|---|---|")
        self.assertEqual([r[1] for r in filas(self.t)], [m["id"] for m in MODS])

    def test_una_fila_completa(self):
        self.assertEqual(self.f["P2"], ["2", "P2", "Depuración de saldos", "`p2-depuracion`", "Automático", "Balance de prueba por tercero", "P1",
                                         "PT-P2_<EMPRESA>.xlsx, Informe_PT-P2_<EMPRESA>.docx"])

    def test_los_minimos_alternativos_van_con_o_y_los_obligatorios_con_y(self):
        self.assertEqual(self.f["BANCOS"][5], "Libro de bancos y Extracto bancario")
        self.assertEqual(self.f["M9"][5], "Balance ajustado o Balance de prueba por tercero")
        self.assertEqual(self.f["REC"][5], "Ninguno")

    def test_el_nombre_del_documento_se_corta_antes_del_detalle(self):
        self.assertNotIn("saldo inicial", self.t)

    def test_las_dependencias_blandas_se_distinguen_de_las_duras(self):
        self.assertEqual(self.f["P4"][6], "P1; usa si existen P2, P3")
        self.assertEqual(self.f["BANCOS"][6], "Ninguno")

    def test_el_revisor_independiente_depende_de_todos(self):
        self.assertEqual(self.f["REV"][6], "Todos los demás, salvo los bajo demanda")

    def test_los_modos_se_escriben_en_cristiano(self):
        self.assertEqual({k: v[4] for k, v in self.f.items()},
                         {"REC": "Automático", "P2": "Automático", "P4": "Tres turnos", "BANCOS": "Por período", "M9": "Final", "REV": "Final"})
        mod = dict(MODS[1], modo="bajo_demanda")
        self.assertEqual(filas(BP.tabla([mod], TIPOS))[0][4], "Bajo demanda")

    def test_los_entregables_no_llevan_llaves_ni_celdas_vacias(self):
        self.assertNotIn("{", self.t)
        self.assertNotIn("}", self.t)
        self.assertEqual(self.f["BANCOS"][7], "Conciliacion_<EMPRESA>_<MMMAAAA>.xlsx")
        for r in filas(self.t):
            self.assertTrue(all(r), r)

    def test_un_modo_o_un_tipo_desconocido_se_reporta_en_vez_de_inventarlo(self):
        with self.assertRaises(BP.PlanError) as cm:
            BP.tabla([dict(MODS[1], modo="raro")], TIPOS)
        self.assertIn("P2", str(cm.exception))
        with self.assertRaises(BP.PlanError) as cm:
            BP.tabla([dict(MODS[1], minimo=[["no_existe"]])], TIPOS)
        self.assertIn("no_existe", str(cm.exception))


class TestReemplazo(unittest.TestCase):
    INI, FIN = BP.INICIO, BP.FIN

    def doc(self, medio="viejo"):
        return f"antes\n{self.INI}\n{medio}\n{self.FIN}\ndespués\n"

    def test_cambia_solo_lo_que_hay_entre_las_marcas(self):
        self.assertEqual(BP.reemplazar(self.doc(), "NUEVO"), f"antes\n{self.INI}\nNUEVO\n{self.FIN}\ndespués\n")

    def test_es_idempotente(self):
        una = BP.reemplazar(self.doc(), "NUEVO")
        self.assertEqual(BP.reemplazar(una, "NUEVO"), una)

    def test_sin_marcas_o_con_marcas_repetidas_o_desordenadas_se_rechaza(self):
        for malo in ("sin marcas", f"{self.INI}\nx\n", f"{self.FIN}\nx\n{self.INI}\n", self.doc() + self.doc()):
            with self.subTest(doc=malo[:30]):
                with self.assertRaises(BP.PlanError):
                    BP.reemplazar(malo, "NUEVO")


class TestMain(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)
        self.plan = self.tmp / "PLAN.md"
        self.plan.write_text(f"# Plan\n\n{BP.INICIO}\nviejo\n{BP.FIN}\n\nfin\n", encoding="utf-8")
        for nombre, valor in (("PLAN", self.plan),):
            p = mock.patch.object(BP, nombre, valor)
            p.start()
            self.addCleanup(p.stop)
        p = mock.patch.object(BP, "cargar_registro", return_value={"modulos": MODS, "tipos": TIPOS})
        p.start()
        self.addCleanup(p.stop)

    def corre(self, *args):
        salida, error = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(salida), contextlib.redirect_stderr(error):
            codigo = BP.main(list(args))
        return codigo, salida.getvalue(), error.getvalue()

    def test_escribe_la_tabla_y_lo_dice(self):
        codigo, salida, _ = self.corre()
        self.assertEqual(codigo, 0)
        self.assertIn("PLAN_DE_TRABAJO.md", salida)
        texto = self.plan.read_text(encoding="utf-8")
        self.assertIn("| P2 |", texto)
        self.assertTrue(texto.startswith("# Plan\n") and texto.endswith("\nfin\n"))

    def test_verificar_devuelve_1_si_la_tabla_esta_vieja_y_no_escribe(self):
        antes = self.plan.read_bytes()
        codigo, _, error = self.corre("--verificar")
        self.assertEqual(codigo, 1)
        self.assertIn("desactualizada", error)
        self.assertEqual(self.plan.read_bytes(), antes)

    def test_verificar_devuelve_0_si_esta_al_dia(self):
        self.corre()
        self.assertEqual(self.corre("--verificar"), (0, "", ""))

    def test_un_registro_con_un_modo_raro_devuelve_2(self):
        with mock.patch.object(BP, "cargar_registro", return_value={"modulos": [dict(MODS[1], modo="raro")], "tipos": TIPOS}):
            codigo, _, error = self.corre()
        self.assertEqual(codigo, 2)
        self.assertIn("ERROR", error)


class TestPlanReal(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.texto = PLAN.read_text(encoding="utf-8")

    def test_la_tabla_esta_al_dia_con_el_registro(self):
        self.assertEqual(BP.reemplazar(self.texto, BP.tabla(REGISTRO["modulos"], REGISTRO["tipos"])), self.texto)

    def test_cada_modulo_tiene_su_linea_en_que_hace_cada_modulo(self):
        seccion = self.texto.split("## Qué hace cada módulo", 1)[1].split("\n## ", 1)[0]
        con_linea = set(re.findall(r"^- \*\*([A-Z0-9]+)\*\*", seccion, re.M))
        self.assertEqual(sorted(con_linea), sorted(m["id"] for m in REGISTRO["modulos"]))

    def test_los_numeros_que_cita_son_los_del_registro(self):
        for n in re.findall(r"(\d+) agentes", self.texto):
            self.assertEqual(int(n), len(REGISTRO["modulos"]))

    def test_nombra_los_tres_comandos_y_los_puntos_de_decision(self):
        for clave in ("/recepcion", "/cierre", "/estado", "[JUICIO DEL CONTADOR]", "[POR VERIFICAR]", "PROPUESTO", "reejecutar"):
            with self.subTest(clave=clave):
                self.assertIn(clave, self.texto)

    def test_sin_raya_larga_ni_nombres_del_curso_ni_marcadores_raros(self):
        self.assertNotIn(RAYA, self.texto)
        self.assertEqual([x for x in V.PROHIBIDOS_CURSO if x in V.norm(self.texto)], [])
        self.assertIsNone(V.RE_NIT_CURSO.search(self.texto))
        self.assertEqual(V.RE_LLAVES.findall(self.texto), [])
        self.assertLessEqual({x[1:-1] for x in V.RE_MARCADOR.findall(self.texto)}, V.MARCADORES_OFICIALES)
        r = V.verificar(PLAN)
        self.assertEqual((r["errores"], r["avisos"]), ([], []))


if __name__ == "__main__":
    unittest.main()
