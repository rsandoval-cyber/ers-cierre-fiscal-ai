# -*- coding: utf-8 -*-
"""Pruebas del LEEME.md: la guía que lee el contador antes de usar el pipeline por primera vez.

Una guía de uso que nombra un comando que no existe, una opción que cambió de nombre o un requisito que falta hace perder la primera hora de trabajo.
Aquí cada comando, carpeta, script y opción que el LEEME nombra se busca donde dice que está, y cada librería externa que usan los scripts tiene que
figurar en sus requisitos.
"""
import ast
import re
import subprocess
import sys
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))

import verificar_entregable as V  # noqa: E402

LEEME = RAIZ / "LEEME.md"
RAYA = chr(0x2014)


def texto():
    assert LEEME.is_file(), "falta LEEME.md en la raíz del pipeline"
    return LEEME.read_text(encoding="utf-8")


def sin_bloques(t):
    return re.sub(r"```.*?```", "", t, flags=re.S)


class TestLeeme(unittest.TestCase):
    def test_sin_raya_larga_ni_nombres_del_curso_ni_marcadores_raros(self):
        t = texto()
        self.assertNotIn(RAYA, t)
        self.assertEqual([x for x in V.PROHIBIDOS_CURSO if x in V.norm(t)], [])
        self.assertIsNone(V.RE_NIT_CURSO.search(t))
        self.assertLessEqual({x[1:-1] for x in V.RE_MARCADOR.findall(t)}, V.MARCADORES_OFICIALES)
        r = V.verificar(LEEME)
        self.assertEqual((r["errores"], r["avisos"]), ([], []))

    def test_explica_los_tres_pasos_con_los_tres_comandos_en_su_orden(self):
        t = texto()
        posiciones = [t.index(c) for c in ("/recepcion", "/cierre", "/estado")]
        self.assertEqual(posiciones, sorted(posiciones))
        self.assertIn("Inventario_Recepcion.xlsx", t)  # lo que se revisa antes de lanzar el cierre
        self.assertIn("_Cierre_Salidas", t)

    def test_dice_desde_el_principio_que_no_trae_datos_de_ninguna_empresa(self):
        primeras = "\n".join(texto().splitlines()[:25])
        self.assertIn("no trae datos", primeras.lower())

    def test_los_comandos_que_nombra_existen(self):
        escritos = set(re.findall(r"`/([a-z]+)(?: [^`]*)?`", texto()))
        self.assertGreaterEqual(escritos, {"recepcion", "cierre", "estado"})
        for comando in escritos:
            with self.subTest(comando=comando):
                self.assertTrue((RAIZ / ".claude" / "commands" / f"{comando}.md").is_file())

    def test_las_opciones_de_los_comandos_son_las_que_declaran_sus_instrucciones(self):
        t = texto()
        for comando in ("cierre", "recepcion", "estado"):
            declaradas = set(re.findall(r"--[a-z][a-z0-9-]*", (RAIZ / ".claude" / "commands" / f"{comando}.md").read_text(encoding="utf-8").split("---")[1]))
            for linea in sin_bloques(t).splitlines():
                if f"/{comando}" in linea:
                    with self.subTest(comando=comando, linea=linea[:60]):
                        self.assertLessEqual(set(re.findall(r"--[a-z][a-z0-9-]*", linea)), declaradas)

    def test_los_scripts_y_carpetas_que_nombra_existen(self):
        t = texto()
        rutas = set(re.findall(r"`((?:scripts|build|tests|agentes|plantillas|\.claude)/[A-Za-z0-9_./-]*)`", t))
        self.assertTrue(rutas)
        for r in rutas:
            with self.subTest(ruta=r):
                self.assertTrue((RAIZ / r.rstrip("/")).exists(), r)
        for nombre in ("CLAUDE.md", "PLAN_DE_TRABAJO.md", "modulos.json", "reglas_tablero.json"):
            with self.subTest(archivo=nombre):
                self.assertIn(nombre, t)
                self.assertTrue((RAIZ / nombre).is_file())

    def test_los_comandos_de_mantenimiento_que_da_corren_y_salen_limpios(self):
        t = texto()
        comandos = re.findall(r"^\s*(python3? build/[a-z_]+\.py(?: --verificar)?)\s*$", t, flags=re.M)
        self.assertTrue(any("build_agentes.py --verificar" in c for c in comandos), comandos)
        self.assertTrue(any("build_plan.py --verificar" in c for c in comandos), comandos)
        for c in comandos:
            if "--verificar" in c:
                with self.subTest(comando=c):
                    r = subprocess.run([sys.executable] + c.split()[1:], capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=RAIZ)
                    self.assertEqual(r.returncode, 0, r.stdout + r.stderr)

    def test_los_requisitos_cubren_cada_libreria_externa_que_importan_los_scripts(self):
        t = texto()
        usadas = set()
        for ruta in (RAIZ / "scripts").glob("*.py"):
            usadas |= set(re.findall(r"^\s*(?:import|from)\s+(openpyxl|docx|pypdf|xlrd|yaml)\b", ruta.read_text(encoding="utf-8"), flags=re.M))
        self.assertGreaterEqual(usadas, {"openpyxl", "docx", "pypdf", "xlrd"})
        paquete = {"openpyxl": "openpyxl", "docx": "python-docx", "pypdf": "pypdf", "xlrd": "xlrd", "yaml": "pyyaml"}
        for modulo in usadas:
            with self.subTest(libreria=modulo):
                self.assertIn(paquete[modulo], t.lower())
        self.assertIn("LibreOffice", t)  # para recalcular las fórmulas al verificar

    def test_los_requisitos_nombran_tambien_las_librerias_externas_que_usan_las_pruebas(self):
        """Quien corre las pruebas en otro equipo tiene que saber qué instalar (o que sin eso se saltan), no encontrarse con un ImportError."""
        paquete = {"openpyxl": "openpyxl", "docx": "python-docx", "pypdf": "pypdf", "xlrd": "xlrd", "yaml": "pyyaml", "reportlab": "reportlab"}
        propios = {p.stem for carpeta in ("scripts", "tests", "build") for p in (RAIZ / carpeta).glob("*.py")}
        externas = set()
        for carpeta in ("scripts", "tests", "build"):
            for ruta in (RAIZ / carpeta).glob("*.py"):
                for nodo in ast.walk(ast.parse(ruta.read_text(encoding="utf-8"))):
                    if isinstance(nodo, ast.Import):
                        externas |= {a.name.split(".")[0] for a in nodo.names}
                    elif isinstance(nodo, ast.ImportFrom) and nodo.level == 0 and nodo.module:
                        externas.add(nodo.module.split(".")[0])
        externas -= set(sys.stdlib_module_names) | propios
        t = texto().lower()
        for modulo in sorted(externas):
            with self.subTest(libreria=modulo):
                self.assertIn(modulo, paquete, f"«{modulo}» es una librería externa nueva: agréguela a los requisitos del LEEME y a este diccionario")
                self.assertIn(paquete[modulo], t)

    def test_dice_lo_que_el_pipeline_no_hace(self):
        t = texto().lower()
        for frase in ("borrador", "contador público", "no presenta", "no firma"):
            with self.subTest(frase=frase):
                self.assertIn(frase, t)


if __name__ == "__main__":
    unittest.main()
