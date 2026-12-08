# -*- coding: utf-8 -*-
"""Pruebas de CLAUDE.md: lo que el contador y los agentes leen primero tiene que ser verdad.

CLAUDE.md trae un fragmento de código que cada agente copia para armar un papel de trabajo, una tabla de herramientas con sus opciones y los
comandos que se escriben en Claude Code. Si el fragmento deja de correr, o una opción se renombra sin actualizar el texto, el agente falla en
silencio. Aquí el fragmento se ejecuta de verdad (con los marcadores cambiados por valores) y cada script, opción y comando que el texto nombra se
busca donde dice que está.
"""
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))
sys.path.insert(0, str(RAIZ / "tests"))

import verificar_entregable as V  # noqa: E402
import test_recepcion as TR  # noqa: E402

CLAUDE = RAIZ / "CLAUDE.md"
TEXTO = CLAUDE.read_text(encoding="utf-8")
RAYA = chr(0x2014)
SCRIPTS = {p.name for p in (RAIZ / "scripts").glob("*.py")}


def seccion(titulo_inicio, titulo_fin):
    return TEXTO.split(titulo_inicio, 1)[1].split(titulo_fin, 1)[0]


def fragmento_python(sec):
    bloques = re.findall(r"```python\n(.*?)```", sec, flags=re.S)
    assert len(bloques) == 1, f"se esperaba un solo bloque de código, hay {len(bloques)}"
    return bloques[0]


def filas_de_herramientas():
    """(script, texto de uso) por cada fila de la tabla de la sección 7."""
    filas = []
    for linea in seccion("## 7. Herramientas", "## 8.").splitlines():
        celdas = [c.strip() for c in linea.strip().strip("|").split("|")]
        if len(celdas) == 3 and celdas[0].startswith("`") and celdas[0].endswith("`"):
            filas.append((celdas[0].strip("`"), celdas[2]))
    return filas


class TestClaudeMd(unittest.TestCase):
    def test_la_tabla_de_herramientas_nombra_todos_los_scripts_que_hay_y_solo_esos(self):
        nombrados = {s for s, _ in filas_de_herramientas()}
        self.assertEqual(nombrados, SCRIPTS - {"__init__.py"} - {n for n in SCRIPTS if n.startswith("_")})

    def test_cada_opcion_que_la_tabla_documenta_existe_en_la_ayuda_del_script(self):
        filas = filas_de_herramientas()
        self.assertGreaterEqual(len(filas), 10)
        for script, uso in filas:
            opciones = sorted(set(re.findall(r"--[a-z][a-z0-9-]*", uso)))
            with self.subTest(script=script):
                r = subprocess.run([sys.executable, "-I", str(RAIZ / "scripts" / script), "--help"], capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=RAIZ)
                self.assertEqual(r.returncode, 0, r.stderr)
                reales = set(re.findall(r"--[a-z][a-z0-9-]*", r.stdout + r.stderr))  # nombres completos: «--recalcula» no es «--recalcular»
                self.assertEqual([o for o in opciones if o not in reales], [])

    def test_los_comandos_que_se_escriben_en_claude_code_existen(self):
        escritos = set(re.findall(r"`/([a-z]+)(?: <carpeta>)?`", TEXTO))
        self.assertGreaterEqual(escritos, {"recepcion", "cierre", "estado"})
        for comando in escritos:
            with self.subTest(comando=comando):
                self.assertTrue((RAIZ / ".claude" / "commands" / f"{comando}.md").is_file())

    def test_las_carpetas_y_el_registro_que_nombra_existen(self):
        for ruta in ("modulos.json", "agentes", ".claude/agents", ".claude/commands", "scripts"):
            with self.subTest(ruta=ruta):
                self.assertTrue((RAIZ / ruta).exists())
        self.assertGreaterEqual(len(list((RAIZ / "agentes").glob("*.md"))), 18)

    def test_sin_raya_larga_ni_nombres_del_curso_ni_marcadores_raros(self):
        self.assertNotIn(RAYA, TEXTO)
        self.assertEqual([x for x in V.PROHIBIDOS_CURSO if x in V.norm(TEXTO)], [])
        self.assertIsNone(V.RE_NIT_CURSO.search(TEXTO))
        self.assertLessEqual({x[1:-1] for x in V.RE_MARCADOR.findall(TEXTO)}, V.MARCADORES_OFICIALES)

    def test_dice_que_sin_libreoffice_el_aviso_de_recalculo_no_es_un_defecto_del_papel(self):
        self.assertIn("SIN_RECALCULO", TEXTO)
        self.assertIn("LibreOffice", TEXTO)

    def test_dice_las_cuatro_marcas_y_el_aviso_de_inteligencia_artificial_como_el_metodo(self):
        import plantillas as P
        self.assertIn(P.DISCLAIMER, TEXTO)
        for marca in ("[NO DISPONIBLE]", "[POR VERIFICAR]", "[JUICIO DEL CONTADOR]", "[PENDIENTE]"):
            with self.subTest(marca=marca):
                self.assertIn(marca, TEXTO)


class TestFragmentoDeLaSeccion9(unittest.TestCase):
    """El fragmento se ejecuta tal cual, con los marcadores cambiados por valores, sobre la carpeta que deja la recepción."""

    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp(prefix="claude_md_"))
        vinculada = cls.tmp / "vinculada"
        vinculada.mkdir()
        TR.construir_carpeta(vinculada)
        r = subprocess.run([sys.executable, "-I", str(RAIZ / "scripts" / "recepcion.py"), str(vinculada)], capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=RAIZ)
        assert r.returncode in (0, 1), r.stdout + r.stderr  # 1: avisa de lo que no pudo identificar
        cls.carpeta = next((vinculada / "_Cierre_Salidas").glob(f"{TR.NIT_A}_*"))
        cls.fuente = fragmento_python(seccion("## 9. Cómo se arma un papel de trabajo", "## 10."))

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def setUp(self):
        self.trabajo = self.tmp / self._testMethodName  # cada prueba, su propia copia de la carpeta de la empresa
        shutil.copytree(self.carpeta, self.trabajo)

    @staticmethod
    def con_valores(codigo, carpeta, textos=True):
        """Cambia los marcadores del fragmento por valores. Con textos=False solo cambia rutas y números: es el agente que copia y no llena lo demás."""
        cambios = [('"<ruta del pipeline>/scripts"', repr(str(RAIZ / "scripts"))),
                   ('"<ruta de la carpeta de la empresa>"', repr(str(carpeta))),
                   ("<la de parametros_cierre.py>", "75000"),
                   ('"valor": <pesos>', '"valor": 100000'), ("valor=<pesos>", "valor=100000"),
                   ("esperado=<a>, obtenido=<b>", "esperado=100000, obtenido=100000")]
        if textos:
            cambios += [("<ruta relativa>; <qué entendiste del archivo>", "Balance de prueba por terceros dic 2026.xlsx; saldo final por cuenta y tercero"),
                        ("<documento o DEFECTO DEL MÉTODO>", "DEFECTO DEL MÉTODO"),
                        ("<lo que asumiste y por qué>", "El saldo final del balance es el saldo al corte porque el archivo no trae otro"),
                        ('"<prueba>"', '"Saldos contrarios a su naturaleza"'), ('"<resultado>"', '"1 saldo contrario"'),
                        ('"<código>"', '"13050501"'), ("<nombre>", "Cliente Tres"),
                        ("<qué pasó y por qué importa>", "El cliente tiene un saldo a favor que debe presentarse en el pasivo"),
                        ("<cita o [POR VERIFICAR]>", "[POR VERIFICAR]"), ("<cargo>", "Contador general"),
                        ('"debito": "<cuenta>"', '"debito": "13050501"'), ('"credito": "<cuenta>"', '"credito": "28050501"'),
                        ("<por qué>", "Reclasificar el saldo crédito de un cliente al pasivo")]
        for viejo, nuevo in cambios:
            assert codigo.count(viejo) == 1, f"{viejo!r} aparece {codigo.count(viejo)} veces en el fragmento"
            codigo = codigo.replace(viejo, nuevo)
        if textos:  # si CLAUDE.md estrena un marcador, esta prueba tiene que enterarse
            assert not re.findall(r"<[A-Za-zÁÉÍÓÚÑáéíóúñ][^<>\n]*>", codigo), re.findall(r"<[A-Za-zÁÉÍÓÚÑáéíóúñ][^<>\n]*>", codigo)
        return codigo

    def correr(self, codigo):
        guion = self.tmp / "guion_del_agente.py"
        guion.write_text(codigo, encoding="utf-8")
        # como lo corre un agente: con -I (sin la carpeta del guion ni la actual en el path) y desde la carpeta de la empresa
        return subprocess.run([sys.executable, "-I", str(guion)], capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=self.trabajo, timeout=120)

    def test_el_fragmento_corre_y_deja_un_papel_que_el_verificador_acepta(self):
        r = self.correr(self.con_valores(self.fuente, self.trabajo))
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        papeles = sorted(self.trabajo.glob("PT-P2_*.xlsx"))
        self.assertEqual(len(papeles), 1, [p.name for p in papeles])
        args = [sys.executable, "-I", str(RAIZ / "scripts" / "verificar_entregable.py"), str(papeles[0]), "--modulo", "P2", "--json"]
        if shutil.which("soffice"):
            args.append("--recalcular")
        v = subprocess.run(args, capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=RAIZ)
        datos = json.loads(v.stdout)
        self.assertEqual((datos["errores"], datos["avisos"]), ([], []), v.stdout)
        self.assertEqual(v.returncode, 0)

    def test_el_agente_que_copia_el_fragmento_y_no_llena_los_textos_no_entrega_nada(self):
        """El fragmento trae textos como «<qué pasó y por qué importa>»: guardarlos tal cual tiene que fallar, y sin dejar un archivo a medias."""
        r = self.correr(self.con_valores(self.fuente, self.trabajo, textos=False))
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("MARCADOR_SIN_REEMPLAZAR", r.stderr)
        self.assertIn("<qué pasó y por qué importa>", r.stderr)
        self.assertEqual(list(self.trabajo.glob("PT-P2_*.xlsx")), [])


if __name__ == "__main__":
    unittest.main()
