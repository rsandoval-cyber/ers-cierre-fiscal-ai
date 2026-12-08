# -*- coding: utf-8 -*-
"""Pruebas de los comandos del pipeline (.claude/commands) y de la copia de agentes que lee Claude Code.

Un comando que le pide al modelo correr un script con una opción que no existe, lanzar un agente que no existe o poner un estado
que el control de estados rechaza falla en silencio en producción. Aquí falla antes.
"""
import re
import sys
import unittest
from pathlib import Path

try:
    import yaml
except ImportError:  # sin PyYAML se omite la prueba que lo usa
    yaml = None

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import estado_empresa as E  # noqa: E402
import recepcion as R  # noqa: E402
import test_agentes as TA  # noqa: E402  (solo se usan sus ayudantes, no sus pruebas)
import verificar_entregable as V  # noqa: E402

CARPETA = RAIZ / ".claude" / "commands"
COMANDOS = ("recepcion", "cierre", "estado")
RAYA = chr(0x2014)
SLUGS = {m["slug"] for m in TA.REGISTRO}


def texto(nombre):
    return (CARPETA / f"{nombre}.md").read_text(encoding="utf-8")


def partes(nombre):
    m = re.match(r"---\n(.*?)\n---\n(.*)", texto(nombre), re.S)
    if not m:
        raise AssertionError(f"{nombre}.md no tiene cabecera")
    cab = dict(linea.split(": ", 1) for linea in m.group(1).splitlines())
    return cab, m.group(2)


def llamadas(t):
    """Cada `python -I scripts/<nombre>.py <resto>` que cita el comando, con el resto de la línea de comandos."""
    return re.findall(r"python -I scripts/([A-Za-z_]+)\.py([^`\n]*)", t)


class TestComandos(unittest.TestCase):
    def test_estan_los_tres_comandos_y_ninguno_mas(self):
        self.assertEqual(sorted(p.stem for p in CARPETA.glob("*.md")), sorted(COMANDOS))

    def test_cada_comando_trae_descripcion_y_pista_de_argumentos(self):
        for c in COMANDOS:
            with self.subTest(comando=c):
                cab, cuerpo = partes(c)
                self.assertTrue(cab.get("description", "").strip())
                self.assertTrue(cab.get("argument-hint", "").strip())
                self.assertIn("$ARGUMENTS", cuerpo)

    @unittest.skipUnless(yaml, "PyYAML no está instalado")
    def test_la_cabecera_de_cada_comando_es_yaml_valido(self):
        for c in COMANDOS:
            with self.subTest(comando=c):
                datos = yaml.safe_load(re.match(r"---\n(.*?)\n---\n", texto(c), re.S).group(1))
                self.assertEqual(set(datos), {"description", "argument-hint"})
                self.assertTrue(all(isinstance(v, str) and v.strip() for v in datos.values()))

    def test_cada_opcion_que_anuncia_la_pista_de_argumentos_se_nombra_en_el_cuerpo(self):
        for c in COMANDOS:
            with self.subTest(comando=c):
                cab, cuerpo = partes(c)
                for opcion in re.findall(r"--[a-z][a-z0-9-]*", cab["argument-hint"]):
                    self.assertIn(opcion, cuerpo)

    def test_los_comandos_citan_solo_scripts_y_opciones_que_existen(self):
        for c in COMANDOS:
            with self.subTest(comando=c):
                t = texto(c)
                citados = llamadas(t)
                faltan = []
                for nombre, resto in citados:
                    if nombre not in TA.SCRIPTS:
                        faltan.append(f"scripts/{nombre}.py no existe")
                        continue
                    faltan += [f"{nombre}.py no tiene la opción {o}" for o in re.findall(r"(?<![\w-])--[a-z][a-z0-9-]*", resto)
                               if o not in TA.opciones_de(nombre)]
                self.assertEqual(sorted(set(faltan)), [])
                # todo script que se nombra, aunque sea en prosa, existe
                nombres = set(re.findall(r"scripts/([A-Za-z_]+)\.py", t))
                self.assertEqual(sorted(nombres - set(TA.SCRIPTS)), [])

    def test_ningun_comando_corre_python_sin_aislamiento(self):
        for c in COMANDOS:
            with self.subTest(comando=c):
                self.assertEqual(re.findall(r"python3? (?!-I\b)\S+", texto(c)), [])

    def test_los_agentes_que_nombran_existen_en_el_registro_y_en_la_copia_de_claude_code(self):
        copia = {p.stem for p in (RAIZ / ".claude" / "agents").glob("*.md")}
        self.assertLessEqual(SLUGS, copia)
        for c in COMANDOS:
            with self.subTest(comando=c):
                nombrados = {x for x in re.findall(r"`([a-z0-9]+(?:-[a-z0-9]+)+)`", texto(c)) if re.match(r"(\d\d|[pm]\d+|bancos)-", x)}
                self.assertLessEqual(nombrados, SLUGS)

    def test_recepcion_lanza_al_agente_00_y_cierre_al_revisor_al_final(self):
        self.assertIn("`00-recepcion-clasificacion`", texto("recepcion"))
        self.assertIn("`99-revisor-independiente`", texto("cierre"))
        self.assertIn("`slug`", texto("cierre"))  # el resto de los agentes se nombra por el slug del registro

    def test_cierre_nombra_cada_lista_que_devuelve_siguientes(self):
        modulos = {m["id"]: {"estado": "PENDIENTE", "insumos": "LISTO", "faltan_minimos": [], "faltan_requeridos": [], "entregables": []}
                   for m in R.cargar_modulos() if m["id"] != "REC"}
        listas = set(E.siguientes({"modulos": modulos}))
        self.assertTrue(listas)
        t = texto("cierre")
        self.assertEqual(sorted(x for x in listas if f"`{x}`" not in t), [])

    def test_los_estados_que_ponen_los_comandos_son_validos(self):
        for c in COMANDOS:
            with self.subTest(comando=c):
                puestos = set(re.findall(r"--estado ([A-Z_]+)", texto(c)))
                self.assertLessEqual(puestos, set(E.ESTADOS))
        self.assertLessEqual({"BLOQUEADO", "PENDIENTE"}, set(re.findall(r"--estado ([A-Z_]+)", texto("cierre"))))

    def test_cierre_cubre_los_casos_que_el_orquestador_no_puede_olvidar(self):
        t = texto("cierre")
        for clave in ("--siguiente", "--global", "--con-m7", "--empresa", "--salida", "BANCOS", "P12", "REV", "reejecutar", "en_curso",
                      "BLOQUEADO", "PENDIENTE", "sin_insumos", "bloqueados_por_dependencia", "sin detenerte"):
            with self.subTest(clave=clave):
                self.assertIn(clave, t)

    def test_cierre_no_relanza_un_modulo_porque_el_equipo_no_tiene_libreoffice(self):
        t = texto("cierre")
        self.assertIn("SIN_RECALCULO", t)
        self.assertIn("LibreOffice", t)

    def test_estado_solo_lee(self):
        t = texto("estado")
        self.assertIn("--global", t)
        self.assertIn("--mostrar", t)
        self.assertIn("--siguiente", t)
        self.assertNotIn("--estado", t)  # no cambia nada
        for nombre, _ in llamadas(t):
            self.assertEqual(nombre, "estado_empresa")

    def test_sin_raya_larga_ni_nombres_del_curso_ni_marcadores_raros(self):
        for c in COMANDOS:
            with self.subTest(comando=c):
                t = texto(c)
                self.assertNotIn(RAYA, t)
                self.assertEqual([x for x in V.PROHIBIDOS_CURSO if x in V.norm(t)], [])
                self.assertIsNone(V.RE_NIT_CURSO.search(t))
                self.assertEqual(V.RE_LLAVES.findall(t), [])
                self.assertLessEqual({x[1:-1] for x in V.RE_MARCADOR.findall(t)}, V.MARCADORES_OFICIALES)
                r = V.verificar(CARPETA / f"{c}.md")
                self.assertEqual((r["errores"], r["avisos"]), ([], []))


class TestCopiaDeAgentes(unittest.TestCase):
    def test_la_copia_de_claude_code_es_identica_a_la_carpeta_agentes(self):
        for m in TA.REGISTRO:
            with self.subTest(agente=m["agente"]):
                self.assertEqual((RAIZ / ".claude" / "agents" / m["agente"]).read_bytes(), (RAIZ / "agentes" / m["agente"]).read_bytes())

    def test_el_nombre_de_cada_agente_es_el_slug_del_registro(self):
        for m in TA.REGISTRO:
            with self.subTest(agente=m["agente"]):
                cab = TA.cabecera((RAIZ / ".claude" / "agents" / m["agente"]).read_text(encoding="utf-8"))
                self.assertEqual(cab["name"], m["slug"])


if __name__ == "__main__":
    unittest.main()
