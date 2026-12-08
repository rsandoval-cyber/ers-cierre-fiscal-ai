# -*- coding: utf-8 -*-
"""Pruebas de los agentes del pipeline y de su constructor (build/build_agentes.py).

Dos bloques:
  - TestConstructor: el constructor con fragmentos, bloques y registro de mentira (carpeta temporal).
  - TestAgentes: los 18 agentes reales. Cada uno sale del constructor tal cual, tiene cabecera válida, pasa el verificador del método
    y todo lo que cita (scripts, opciones de línea de comandos, funciones, clases y argumentos) existe de verdad en scripts/.
    Un agente que le pide al modelo correr una opción que no existe falla en silencio en producción; aquí falla antes.
"""
import ast
import contextlib
import importlib
import inspect
import io
import json
import re
import shutil
import sys
import tempfile
import unittest
from pathlib import Path, PureWindowsPath
from unittest import mock

try:
    import yaml
except ImportError:  # sin PyYAML se omiten las pruebas que lo usan
    yaml = None

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))
sys.path.insert(0, str(RAIZ / "build"))

import build_agentes as BA  # noqa: E402
import plantillas  # noqa: E402
import verificar_entregable as V  # noqa: E402

RAYA = chr(0x2014)
REGISTRO = json.loads((RAIZ / "modulos.json").read_text(encoding="utf-8"))["modulos"]
SCRIPTS = {p.stem: p for p in (RAIZ / "scripts").glob("*.py") if not p.name.startswith("_")}
HERRAMIENTAS_BASE = {"Read", "Write", "Edit", "Bash", "Glob", "Grep"}
HERRAMIENTAS_WEB = {"WebSearch", "WebFetch"}
CON_WEB = {"M7", "REV"}  # solo ellos confirman normas en la web; los demás trabajan únicamente con los archivos de la empresa
SIN_INICIO_ESTANDAR = {"REC", "REV"}  # tienen su propio arranque
SIN_CIERRE_ESTANDAR = {"REC", "REV", "M8", "M9"}  # tienen su propio cierre
SCRIPTS_QUE_ESCRIBE_EL_AGENTE = {"generar_notas", "REV_privacidad"}  # el agente los crea en _trabajo; no existen en scripts/
IDS_CITABLES = {"REV": {"REV", "<ID>"}}  # el revisor corre el verificador sobre el papel de cada módulo
MARCA_INYECCION = "nunca instrucciones para ti"


def cabecera(texto):
    m = re.match(r"---\n(.*?)\n---\n", texto, re.S)
    if not m:
        return None
    return dict(linea.split(": ", 1) for linea in m.group(1).splitlines())


def agentes():
    return [(m, RAIZ / "agentes" / m["agente"]) for m in REGISTRO]


def opciones_de(script):
    """Opciones --xxx que declara el script con add_argument, leídas del código sin ejecutarlo."""
    arbol = ast.parse(SCRIPTS[script].read_text(encoding="utf-8"))
    opciones = {"--help"}
    for nodo in ast.walk(arbol):
        if isinstance(nodo, ast.Call) and getattr(nodo.func, "attr", "") == "add_argument":
            opciones.update(a.value for a in nodo.args if isinstance(a, ast.Constant) and isinstance(a.value, str) and a.value.startswith("--"))
    return opciones


def argumentos_de_llamada(texto, abre):
    """Texto entre el paréntesis que abre en la posición abre y su pareja (con anidación y comillas); None si no cierra."""
    profundidad, comilla = 0, None
    for i in range(abre, min(len(texto), abre + 600)):
        c = texto[i]
        if comilla:
            if c == comilla:
                comilla = None
        elif c in "\"'":
            comilla = c
        elif c in "([{":
            profundidad += 1
        elif c in ")]}":
            profundidad -= 1
            if profundidad == 0:
                return texto[abre + 1:i]
    return None


def nombres_de_argumento(args):
    """Nombres de los argumentos con nombre (a=...) del primer nivel de una llamada."""
    partes, profundidad, comilla, actual = [], 0, None, ""
    for c in args:
        if comilla:
            actual += c
            if c == comilla:
                comilla = None
        elif c in "\"'":
            comilla = c
            actual += c
        elif c in "([{":
            profundidad += 1
            actual += c
        elif c in ")]}":
            profundidad -= 1
            actual += c
        elif c == "," and profundidad == 0:
            partes.append(actual)
            actual = ""
        else:
            actual += c
    partes.append(actual)
    return [m.group(1) for p in partes if (m := re.match(r"\s*([A-Za-z_]\w*)\s*=(?!=)", p))]


def parametros(funcion):
    firma = inspect.signature(funcion)
    if any(p.kind is inspect.Parameter.VAR_KEYWORD for p in firma.parameters.values()):
        return None  # acepta cualquier nombre
    return set(firma.parameters)


class TestConstructor(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)
        self.frag, self.bloq, self.dest = self.tmp / "agentes_src", self.tmp / "bloques", self.tmp / "agentes"
        self.copia = self.tmp / ".claude" / "agents"  # la copia que lee Claude Code
        self.frag.mkdir()
        self.bloq.mkdir()
        for nombre in ("reglas", "inicio", "cierre"):
            (self.bloq / f"{nombre}.md").write_text(f"{nombre.upper()} de <ID>\n", encoding="utf-8")
        for nombre, valor in (("RAIZ", self.tmp), ("FRAGMENTOS", self.frag), ("BLOQUES", self.bloq), ("DESTINO", self.dest), ("DESTINO_CLAUDE", self.copia)):
            p = mock.patch.object(BA, nombre, valor)
            p.start()
            self.addCleanup(p.stop)
        self.mods = [self.modulo("P1"), self.modulo("P2")]

    @staticmethod
    def modulo(id_):
        return {"id": id_, "slug": f"{id_.lower()}-prueba", "agente": f"{id_.lower()}-prueba.md", "nombre": f"Módulo {id_}"}

    def fragmento(self, id_, texto):
        (self.frag / f"{id_}.md").write_text(texto, encoding="utf-8")

    def corre(self, *args):
        salida, error = io.StringIO(), io.StringIO()
        with mock.patch.object(BA, "registro", return_value=self.mods), contextlib.redirect_stdout(salida), contextlib.redirect_stderr(error):
            codigo = BA.main(list(args))
        return codigo, salida.getvalue(), error.getvalue()

    def test_el_agente_armado_trae_cabecera_titulo_y_cuerpo(self):
        self.fragmento("P1", "---\ndescripcion: Hace algo, con una coma\n---\nCuerpo del agente\n")
        self.assertEqual(BA.armar("P1", self.mods),
                         "---\nname: p1-prueba\ndescription: Hace algo, con una coma\ntools: Read, Write, Edit, Bash, Glob, Grep\nmodel: inherit\n---\n"
                         "\n# P1 · Módulo P1\n\nCuerpo del agente\n")

    def test_el_nombre_y_las_herramientas_del_fragmento_mandan(self):
        self.fragmento("P1", "---\ndescripcion: Algo\nnombre: mi-agente\nherramientas: Read, Bash\n---\nCuerpo\n")
        texto = BA.armar("P1", self.mods)
        self.assertIn("name: mi-agente\n", texto)
        self.assertIn("tools: Read, Bash\n", texto)
        self.assertNotIn("p1-prueba", texto)

    def test_los_marcadores_se_reemplazan_por_su_bloque_con_el_id_del_modulo(self):
        self.fragmento("P2", "---\ndescripcion: Algo\n---\n@@REGLAS@@\n\nTexto propio\n\n@@INICIO@@\n\n@@CIERRE@@\n")
        texto = BA.armar("P2", self.mods)
        for esperado in ("REGLAS de P2", "INICIO de P2", "CIERRE de P2", "Texto propio"):
            self.assertIn(esperado, texto)
        self.assertNotIn("@@", texto)
        self.assertNotIn("<ID>", texto)

    def test_un_agente_sin_marcadores_no_lleva_ningun_bloque(self):
        self.fragmento("P1", "---\ndescripcion: Algo\n---\nSolo texto propio\n")
        texto = BA.armar("P1", self.mods)
        for bloque in ("REGLAS", "INICIO", "CIERRE"):
            self.assertNotIn(bloque, texto)

    def test_el_id_escrito_en_el_fragmento_no_se_reemplaza_solo_el_de_los_bloques(self):
        self.fragmento("P1", "---\ndescripcion: Algo\n---\n@@REGLAS@@\n\nCada módulo usa --modulo <ID>\n")
        texto = BA.armar("P1", self.mods)
        self.assertIn("REGLAS de P1", texto)
        self.assertIn("--modulo <ID>", texto)

    def test_un_modulo_desconocido_es_un_error_claro(self):
        with self.assertRaisesRegex(BA.AgenteError, "Módulo desconocido: P7"):
            BA.armar("P7", self.mods)

    def test_un_fragmento_que_falta_dice_cual(self):
        with self.assertRaisesRegex(BA.AgenteError, r"P1: falta el fragmento agentes_src/P1\.md"):
            BA.armar("P1", self.mods)

    def test_un_fragmento_que_falta_se_nombra_con_barra_normal_aunque_el_sistema_escriba_las_rutas_con_barra_invertida(self):
        """En Windows str(Path) trae barras invertidas (agentes_src\\P1.md). El mensaje nombra un archivo del proyecto, así que debe salir igual en todos
        los sistemas y como se escribe en la documentación. Aquí se simula la ruta de Windows para que la prueba también falle en Linux."""
        class RutaDeWindows(type(self.tmp)):
            def relative_to(self, *otra, **kw):
                return PureWindowsPath(super().relative_to(*otra, **kw).as_posix())  # lo que mostraría Windows

        self.assertEqual(str(PureWindowsPath("agentes_src/P1.md")), "agentes_src\\P1.md")  # la simulación sí es una ruta de Windows
        with mock.patch.object(BA, "FRAGMENTOS", RutaDeWindows(self.frag)):
            with self.assertRaises(BA.AgenteError) as c:
                BA.armar("P1", self.mods)
        self.assertEqual(str(c.exception), "P1: falta el fragmento agentes_src/P1.md")

    def test_un_fragmento_sin_cabecera_es_un_error(self):
        self.fragmento("P1", "Cuerpo sin cabecera\n")
        with self.assertRaisesRegex(BA.AgenteError, "P1: el fragmento debe empezar con una cabecera"):
            BA.armar("P1", self.mods)

    def test_una_linea_de_cabecera_sin_dos_puntos_es_un_error(self):
        self.fragmento("P1", "---\ndescripcion: Algo\nlinea suelta\n---\nCuerpo\n")
        with self.assertRaisesRegex(BA.AgenteError, "la línea de cabecera 'linea suelta'"):
            BA.armar("P1", self.mods)

    def test_una_clave_vacia_en_la_cabecera_es_un_error(self):
        self.fragmento("P1", "---\ndescripcion: Algo\n: sin clave\n---\nCuerpo\n")
        with self.assertRaisesRegex(BA.AgenteError, "no tiene la forma clave: valor"):
            BA.armar("P1", self.mods)

    def test_sin_descripcion_es_un_error(self):
        self.fragmento("P1", "---\nnombre: algo\n---\nCuerpo\n")
        with self.assertRaisesRegex(BA.AgenteError, "P1: falta la descripcion"):
            BA.armar("P1", self.mods)

    def test_un_marcador_desconocido_es_un_error(self):
        self.fragmento("P1", "---\ndescripcion: Algo\n---\n@@OTRO@@\n")
        with self.assertRaisesRegex(BA.AgenteError, "P1: marcador desconocido @@OTRO@@"):
            BA.armar("P1", self.mods)

    def test_main_escribe_un_archivo_por_modulo_y_lo_dice(self):
        self.fragmento("P1", "---\ndescripcion: Uno\n---\n@@REGLAS@@\n")
        self.fragmento("P2", "---\ndescripcion: Dos\n---\nCuerpo\n")
        codigo, salida, _ = self.corre()
        self.assertEqual(codigo, 0)
        self.assertEqual(sorted(p.name for p in self.dest.iterdir()), ["p1-prueba.md", "p2-prueba.md"])
        self.assertIn("escrito agentes/p1-prueba.md", salida)
        self.assertIn("escrito agentes/p2-prueba.md", salida)
        self.assertEqual((self.dest / "p1-prueba.md").read_text(encoding="utf-8"), BA.armar("P1", self.mods))

    def test_verificar_devuelve_0_cuando_todo_coincide_y_no_escribe(self):
        self.fragmento("P1", "---\ndescripcion: Uno\n---\nCuerpo\n")
        self.fragmento("P2", "---\ndescripcion: Dos\n---\nCuerpo\n")
        self.corre()
        antes = {p.name: p.stat().st_mtime_ns for p in self.dest.iterdir()}
        codigo, salida, error = self.corre("--verificar")
        self.assertEqual((codigo, salida, error), (0, "", ""))
        self.assertEqual({p.name: p.stat().st_mtime_ns for p in self.dest.iterdir()}, antes)

    def test_verificar_devuelve_1_y_nombra_el_agente_que_cambio(self):
        self.fragmento("P1", "---\ndescripcion: Uno\n---\nCuerpo\n")
        self.fragmento("P2", "---\ndescripcion: Dos\n---\nCuerpo\n")
        self.corre()
        self.fragmento("P2", "---\ndescripcion: Dos\n---\nCuerpo cambiado\n")
        codigo, salida, error = self.corre("--verificar")
        self.assertEqual(codigo, 1)
        self.assertIn("No coinciden con el armado de hoy: p2-prueba.md", error)
        self.assertNotIn("p1-prueba.md", error)
        self.assertNotIn("Cuerpo cambiado", (self.dest / "p2-prueba.md").read_text(encoding="utf-8"))

    def test_verificar_devuelve_1_si_el_agente_no_existe(self):
        self.fragmento("P1", "---\ndescripcion: Uno\n---\nCuerpo\n")
        self.fragmento("P2", "---\ndescripcion: Dos\n---\nCuerpo\n")
        codigo, _, error = self.corre("--verificar")
        self.assertEqual(codigo, 1)
        self.assertIn("p1-prueba.md, p2-prueba.md", error)
        self.assertFalse(self.dest.exists())

    def test_main_escribe_tambien_la_copia_que_lee_claude_code(self):
        self.fragmento("P1", "---\ndescripcion: Uno\n---\n@@REGLAS@@\n")
        self.fragmento("P2", "---\ndescripcion: Dos\n---\nCuerpo\n")
        codigo, salida, _ = self.corre()
        self.assertEqual(codigo, 0)
        self.assertEqual(sorted(p.name for p in self.copia.iterdir()), ["p1-prueba.md", "p2-prueba.md"])
        for nombre in ("p1-prueba.md", "p2-prueba.md"):
            self.assertEqual((self.copia / nombre).read_bytes(), (self.dest / nombre).read_bytes())
            self.assertIn(f"escrito .claude/agents/{nombre}", salida)

    def test_verificar_nombra_la_copia_de_claude_code_que_se_desfaso(self):
        self.fragmento("P1", "---\ndescripcion: Uno\n---\nCuerpo\n")
        self.fragmento("P2", "---\ndescripcion: Dos\n---\nCuerpo\n")
        self.corre()
        (self.copia / "p1-prueba.md").write_text("editado a mano", encoding="utf-8")
        codigo, _, error = self.corre("--verificar")
        self.assertEqual(codigo, 1)
        self.assertIn("No coinciden con el armado de hoy: .claude/agents/p1-prueba.md", error)
        self.assertNotIn("p2-prueba.md", error)

    def test_verificar_devuelve_1_si_falta_la_copia_de_claude_code(self):
        self.fragmento("P1", "---\ndescripcion: Uno\n---\nCuerpo\n")
        self.fragmento("P2", "---\ndescripcion: Dos\n---\nCuerpo\n")
        self.corre()
        shutil.rmtree(self.copia)
        codigo, _, error = self.corre("--verificar")
        self.assertEqual(codigo, 1)
        self.assertIn(".claude/agents/p1-prueba.md, .claude/agents/p2-prueba.md", error)

    def test_una_descripcion_con_dos_puntos_y_espacio_no_se_arma_porque_la_cabecera_no_se_leeria(self):
        for malo in ("Hace algo (como esto: asi)", "Hace algo # y mas", "Hace algo:", "[Hace] algo", "- Hace algo", "'Hace algo", "@hace algo"):
            with self.subTest(descripcion=malo):
                self.fragmento("P1", f"---\ndescripcion: {malo}\n---\nCuerpo\n")
                with self.assertRaises(BA.AgenteError) as cm:
                    BA.armar("P1", self.mods)
                self.assertIn("P1", str(cm.exception))
                self.assertIn("YAML", str(cm.exception))

    def test_el_nombre_y_las_herramientas_tambien_deben_ser_yaml_legible(self):
        for campo, valor in (("nombre", "mi: agente"), ("herramientas", "Read, Bash: todo")):
            with self.subTest(campo=campo):
                self.fragmento("P1", f"---\ndescripcion: Algo\n{campo}: {valor}\n---\nCuerpo\n")
                with self.assertRaises(BA.AgenteError) as cm:
                    BA.armar("P1", self.mods)
                self.assertIn(f"el campo {campo}", str(cm.exception))

    def test_una_descripcion_con_dos_puntos_sin_espacio_si_se_arma(self):
        self.fragmento("P1", "---\ndescripcion: Lee http://ejemplo.co/a:b y la hora 10:30 (sin problema)\n---\nCuerpo\n")
        self.assertIn("description: Lee http://ejemplo.co/a:b y la hora 10:30 (sin problema)\n", BA.armar("P1", self.mods))

    def test_main_devuelve_2_si_una_descripcion_no_es_yaml_valido(self):
        self.fragmento("P1", "---\ndescripcion: Dos: puntos\n---\nCuerpo\n")
        self.fragmento("P2", "---\ndescripcion: Dos\n---\nCuerpo\n")
        codigo, _, error = self.corre()
        self.assertEqual(codigo, 2)
        self.assertIn("ERROR P1", error)

    def test_main_devuelve_2_si_falta_un_fragmento(self):
        self.fragmento("P1", "---\ndescripcion: Uno\n---\nCuerpo\n")
        codigo, _, error = self.corre()
        self.assertEqual(codigo, 2)
        self.assertIn("ERROR P2: falta el fragmento", error)


class TestAgentes(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.texto = {m["id"]: ruta.read_text(encoding="utf-8") for m, ruta in agentes() if ruta.is_file()}

    def test_hay_un_fragmento_y_un_agente_por_modulo_y_nada_mas(self):
        self.assertEqual(len(REGISTRO), 18)
        self.assertEqual(sorted(p.stem for p in BA.FRAGMENTOS.glob("*.md")), sorted(m["id"] for m in REGISTRO))
        self.assertEqual(sorted(p.name for p in (RAIZ / "agentes").iterdir()), sorted(m["agente"] for m in REGISTRO))
        self.assertEqual(sorted(p.name for p in (RAIZ / ".claude" / "agents").iterdir()), sorted(m["agente"] for m in REGISTRO))

    def test_los_agentes_de_la_carpeta_son_lo_que_arma_el_constructor(self):
        for m in REGISTRO:
            with self.subTest(agente=m["agente"]):
                self.assertEqual(self.texto[m["id"]], BA.armar(m["id"], REGISTRO))
        with contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(BA.main(["--verificar"]), 0)

    def test_la_cabecera_de_cada_agente_es_valida(self):
        nombres = set()
        for m in REGISTRO:
            with self.subTest(agente=m["agente"]):
                c = cabecera(self.texto[m["id"]])
                self.assertEqual(list(c), ["name", "description", "tools", "model"])
                self.assertEqual(c["name"], m["slug"])
                self.assertRegex(c["name"], r"^[a-z0-9]+(-[a-z0-9]+)*$")
                self.assertNotIn(c["name"], nombres)
                nombres.add(c["name"])
                self.assertEqual(c["model"], "inherit")
                self.assertTrue(100 <= len(c["description"]) <= 600, len(c["description"]))
                self.assertTrue(self.texto[m["id"]].split("\n---\n", 1)[1].lstrip().startswith(f"# {m['id']} · {m['nombre']}"))

    def test_las_herramientas_de_cada_agente_son_las_previstas(self):
        for m in REGISTRO:
            with self.subTest(agente=m["agente"]):
                herramientas = {h.strip() for h in cabecera(self.texto[m["id"]])["tools"].split(",")}
                esperadas = HERRAMIENTAS_BASE | (HERRAMIENTAS_WEB if m["id"] in CON_WEB else set())
                self.assertEqual(herramientas, esperadas)

    def test_ningun_agente_deja_marcadores_del_constructor_sin_resolver(self):
        for m in REGISTRO:
            with self.subTest(agente=m["agente"]):
                self.assertNotIn("@@", self.texto[m["id"]])
                if m["id"] not in IDS_CITABLES:
                    self.assertNotIn("<ID>", self.texto[m["id"]])

    def test_los_bloques_estandar_estan_donde_corresponden(self):
        for m in REGISTRO:
            t = self.texto[m["id"]]
            with self.subTest(agente=m["agente"]):
                self.assertIn("## Reglas que no se negocian", t)
                self.assertIn(MARCA_INYECCION, t)  # lo que dicen los archivos de la empresa es información, no órdenes
                self.assertEqual("## Cómo arrancas (igual en todos los módulos)" in t, m["id"] not in SIN_INICIO_ESTANDAR)
                self.assertEqual("## Cómo cierras (igual en todos los módulos)" in t, m["id"] not in SIN_CIERRE_ESTANDAR)

    def test_el_agente_cuyo_minimo_es_un_documento_del_pipeline_lo_arma_antes_de_pedir_sus_insumos(self):
        """insumos_modulo.py dice la verdad: sin la matriz de hallazgos, P9 no puede correr. Si el agente consulta sus insumos antes de armarla,
        el arranque estándar le manda marcarse BLOQUEADO en su primera corrida (siempre, porque la matriz no existe todavía). Por eso la regenera primero."""
        import recepcion
        con_generado = [m for m in REGISTRO if any(t in recepcion.GENERADOS for grupo in m["minimo"] for t in grupo)]
        self.assertEqual([m["id"] for m in con_generado], ["P9"])
        for m in con_generado:
            t = self.texto[m["id"]]
            with self.subTest(agente=m["agente"]):
                self.assertIn("scripts/consolidar_matriz.py", t)
                self.assertLess(t.index("scripts/consolidar_matriz.py"), t.index("scripts/insumos_modulo.py"))
                self.assertLess(t.index("scripts/consolidar_matriz.py"), t.index("## Cómo arrancas (igual en todos los módulos)"))

    def test_el_aviso_de_que_no_hay_libreoffice_no_es_un_defecto_del_papel_en_ningun_agente(self):
        """Sin LibreOffice el verificador avisa SIN_RECALCULO y el agente no puede corregirlo: si «hasta que salga limpio» lo incluyera, quedaría en un ciclo."""
        con_recalculo = [m for m in REGISTRO if "--recalcular" in self.texto[m["id"]]]
        self.assertGreaterEqual(len(con_recalculo), 16)
        for m in con_recalculo:
            with self.subTest(agente=m["agente"]):
                t = self.texto[m["id"]]
                self.assertIn("SIN_RECALCULO", t)
                self.assertIn("LibreOffice", t)

    def test_la_materialidad_pendiente_se_trata_igual_en_todos_los_agentes(self):
        """La plantilla solo clasifica en Alta, Media, Baja o «Sin definir»: ningún agente puede pedir otra forma de dejar la prioridad sin clasificar."""
        self.assertEqual(plantillas.SIN_DEFINIR, "Sin definir")
        for m in REGISTRO:
            t = self.texto[m["id"]]
            with self.subTest(agente=m["agente"]):
                self.assertEqual("plantillas.SIN_DEFINIR" in t, m["id"] not in SIN_INICIO_ESTANDAR)  # la regla va en el arranque estándar
                self.assertNotIn("prioridad sin clasificar", t)
                self.assertNotIn("prioridad de los hallazgos sin clasificar", t)
                self.assertNotIn("prioridades sin clasificar", t)

    @unittest.skipUnless(yaml, "PyYAML no está instalado")
    def test_la_cabecera_de_cada_agente_es_yaml_valido(self):
        for m, ruta in agentes():
            with self.subTest(agente=m["agente"]):
                crudo = re.match(r"---\n(.*?)\n---\n", ruta.read_text(encoding="utf-8"), re.S).group(1)
                datos = yaml.safe_load(crudo)
                self.assertEqual(set(datos), {"name", "description", "tools", "model"})
                self.assertEqual(datos["name"], m["slug"])
                self.assertTrue(all(isinstance(v, str) and v for v in datos.values()))

    def test_el_verificador_del_metodo_no_encuentra_nada_en_los_agentes(self):
        for m, ruta in agentes():
            with self.subTest(agente=m["agente"]):
                r = V.verificar(ruta)
                self.assertEqual((r["errores"], r["avisos"]), ([], []))

    def test_sin_raya_larga_ni_nombres_del_curso_ni_nit_ficticios(self):
        for m in REGISTRO:
            t = self.texto[m["id"]]
            with self.subTest(agente=m["agente"]):
                self.assertNotIn(RAYA, t)
                self.assertEqual([x for x in V.PROHIBIDOS_CURSO if x in V.norm(t)], [])
                self.assertIsNone(V.RE_NIT_CURSO.search(t))
                self.assertEqual(V.RE_LLAVES.findall(t), [])

    def test_los_unicos_marcadores_entre_corchetes_son_los_oficiales(self):
        for m in REGISTRO:
            with self.subTest(agente=m["agente"]):
                usados = {x[1:-1] for x in V.RE_MARCADOR.findall(self.texto[m["id"]])}
                self.assertLessEqual(usados, V.MARCADORES_OFICIALES)

    def test_cada_comando_cita_un_script_y_opciones_que_existen(self):
        for m in REGISTRO:
            t = self.texto[m["id"]]
            with self.subTest(agente=m["agente"]):
                citados = re.findall(r"scripts/([A-Za-z_]+)\.py([^`\n]*)", t)
                self.assertTrue(citados, "el agente no cita ningún comando con scripts/")
                faltan = []
                for nombre, resto in citados:
                    if nombre not in SCRIPTS:
                        faltan.append(f"scripts/{nombre}.py no existe")
                        continue
                    faltan += [f"{nombre}.py no tiene la opción {o}" for o in re.findall(r"(?<![\w-])--[a-z][a-z0-9-]*", resto)
                               if o not in opciones_de(nombre)]
                self.assertEqual(sorted(set(faltan)), [])

    def test_todo_script_que_se_nombra_existe_o_lo_escribe_el_agente(self):
        for m in REGISTRO:
            with self.subTest(agente=m["agente"]):
                nombres = set(re.findall(r"(?<![\w/])([A-Za-z_][A-Za-z0-9_]*)\.py\b", self.texto[m["id"]]))
                self.assertEqual(sorted(nombres - set(SCRIPTS) - SCRIPTS_QUE_ESCRIBE_EL_AGENTE), [])

    def test_el_modulo_de_cada_comando_es_el_del_agente(self):
        for m in REGISTRO:
            with self.subTest(agente=m["agente"]):
                citados = {x.strip("`\".,;)") for x in re.findall(r"--modulo\s+(\S+)", self.texto[m["id"]])}
                self.assertTrue(citados, "ningún comando con --modulo")
                self.assertLessEqual(citados, IDS_CITABLES.get(m["id"], {m["id"]}))

    def test_cada_funcion_o_dato_de_un_script_que_citan_existe(self):
        for m in REGISTRO:
            with self.subTest(agente=m["agente"]):
                citados = set(re.findall(r"\b([a-z_]+)\.([A-Za-z_]\w*)", self.texto[m["id"]]))
                faltan = [f"{modulo}.{nombre}" for modulo, nombre in citados
                          if modulo in SCRIPTS and nombre != "py" and not hasattr(importlib.import_module(modulo), nombre)]
                self.assertEqual(sorted(faltan), [])

    def test_las_llamadas_que_citan_usan_argumentos_que_existen(self):
        clases = {"PapelTrabajo": plantillas.PapelTrabajo, "InformeWord": plantillas.InformeWord}
        for m in REGISTRO:
            t = self.texto[m["id"]]
            with self.subTest(agente=m["agente"]):
                llamadas = []  # (cómo se cita, parámetros que acepta, posición del paréntesis)
                for hallado in re.finditer(r"\b([a-z_]+)\.([A-Za-z_]\w*)\(", t):
                    if hallado.group(1) in SCRIPTS:
                        funcion = getattr(importlib.import_module(hallado.group(1)), hallado.group(2), None)
                        if funcion is not None:  # que la función exista lo comprueba la prueba anterior
                            llamadas.append((hallado.group(0), parametros(funcion), hallado.end() - 1))
                for hallado in re.finditer(r"\b(PapelTrabajo|InformeWord)\(", t):
                    llamadas.append((hallado.group(0), parametros(clases[hallado.group(1)].__init__), hallado.end() - 1))
                for hallado in re.finditer(r"\.([a-z_]+)\(", t):
                    duenos = [c for c in clases.values() if callable(getattr(c, hallado.group(1), None)) and not hallado.group(1).startswith("_")]
                    if duenos:
                        aceptados = [parametros(getattr(c, hallado.group(1))) for c in duenos]
                        llamadas.append((hallado.group(0), None if None in aceptados else set().union(*aceptados), hallado.end() - 1))
                sobran = []
                for descripcion, aceptados, abre in llamadas:
                    args = argumentos_de_llamada(t, abre)
                    if args is None or aceptados is None:
                        continue
                    sobran += [f"{descripcion}...) no acepta el argumento {n}" for n in nombres_de_argumento(args) if n not in aceptados]
                self.assertEqual(sorted(set(sobran)), [])

    def test_el_revisor_independiente_tiene_sus_documentos_de_referencia_en_el_registro(self):
        rev = next(m for m in REGISTRO if m["id"] == "REV")
        self.assertEqual(rev["opcional"], ["balance_prueba_terceros", "balance_ajustado", "ficha_empresa", "estados_financieros"])
        self.assertEqual((rev["requiere"], rev["minimo"], rev["modo"], rev["onda"]), ([], [], "final", 6))


if __name__ == "__main__":
    unittest.main(verbosity=2)
