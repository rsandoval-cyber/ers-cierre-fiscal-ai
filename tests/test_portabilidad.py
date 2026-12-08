# -*- coding: utf-8 -*-
"""Pruebas de portabilidad: el pipeline se va a usar en Windows, y allá varias cosas cambian.

- La consola o la tubería de Windows usa la página de códigos local (cp1252), y `python -I` ignora PYTHONUTF8 y PYTHONIOENCODING. Un informe con «→» o
  «−» detiene el script con UnicodeEncodeError, justo cuando el agente espera su resultado. Por eso cada script fuerza UTF-8 en su salida.
- LibreOffice, que el verificador usa para recalcular las fórmulas, en Windows no queda en el PATH y su perfil temporal se pasa como URI con
  `file:///C:/...`, no como `file://C:\\...`.
"""
import ast
import gc
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path, PurePosixPath, PureWindowsPath

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))
sys.path.insert(0, str(RAIZ / "tests"))

import cuadre_notas as CN  # noqa: E402
import lector_balance as LB  # noqa: E402
import verificar_entregable as V  # noqa: E402
import test_lector_balance as TL  # noqa: E402
import test_recepcion as TR  # noqa: E402

SCRIPTS = sorted((RAIZ / "scripts").glob("*.py"))

# Corre un script como lo vería un agente en Windows: con python -I y la salida en cp1252, que no sabe escribir «→» ni «−».
CONSOLA_CP1252 = """
import io, runpy, sys
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="cp1252", errors="strict", newline="\\n")
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="cp1252", errors="strict", newline="\\n")
sys.argv = sys.argv[1:]
try:
    runpy.run_path(sys.argv[0], run_name="__main__")
finally:
    sys.stdout.flush()
"""


def correr_en_consola_cp1252(script, *args):
    return subprocess.run([sys.executable, "-I", "-c", CONSOLA_CP1252, str(RAIZ / "scripts" / script), *map(str, args)],
                          capture_output=True, cwd=RAIZ, timeout=120)


class TestSalidaEnUtf8(unittest.TestCase):
    def test_cada_script_que_se_corre_desde_la_linea_de_comandos_fuerza_utf8_en_su_salida(self):
        con_entrada = 0
        for ruta in SCRIPTS:
            fuente = ruta.read_text(encoding="utf-8")
            for nodo in ast.parse(fuente).body:
                es_main = (isinstance(nodo, ast.If) and isinstance(nodo.test, ast.Compare) and isinstance(nodo.test.left, ast.Name)
                           and nodo.test.left.id == "__name__")
                if es_main:
                    con_entrada += 1
                    with self.subTest(script=ruta.name):
                        self.assertIn("reconfigure(", ast.get_source_segment(fuente, nodo))
        self.assertGreaterEqual(con_entrada, 11)

    def test_el_informe_del_lector_de_balance_sale_completo_aunque_la_consola_sea_cp1252(self):
        tmp = Path(tempfile.mkdtemp(prefix="cp1252_"))
        try:
            ruta = tmp / "Balance de prueba por terceros dic 2026.xlsx"
            enc = ["Código cuenta contable", "Nombre cuenta contable", "Identificación tercero", "Nombre tercero", "Saldo inicial",
                   "Movimiento débito", "Movimiento crédito", "Saldo final"]
            TR.xlsx(ruta, {"Balance": TR.titulo(TR.RAZ_A, TR.NIT_A, TR.DV_A, "Balance de prueba por terceros a 31/12/2026") + [enc,
                    ["11050501", "Caja general", "", "", 0, 100, 0, 100], ["31050501", "Capital social", "", "", 0, 0, 100, -100]]})
            r = correr_en_consola_cp1252("lector_balance.py", ruta)
            self.assertEqual(r.returncode, 0, r.stderr.decode("utf-8", "replace"))
            salida = r.stdout.decode("utf-8")  # el script la deja en UTF-8 sin importar la consola
            self.assertIn("→", salida)
            self.assertIn("−", salida)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_el_nombre_de_una_empresa_con_caracteres_que_cp1252_no_tiene_no_detiene_el_estado(self):
        """Lo que sale de los documentos de la empresa (razón social, terceros) también tiene que poder imprimirse, sea cual sea su alfabeto."""
        tmp = Path(tempfile.mkdtemp(prefix="cp1252_"))
        try:
            vinculada = tmp / "vinculada"
            vinculada.mkdir()
            TR.construir_carpeta(vinculada)
            r = subprocess.run([sys.executable, "-I", str(RAIZ / "scripts" / "recepcion.py"), str(vinculada)], capture_output=True, cwd=RAIZ)
            self.assertIn(r.returncode, (0, 1), r.stderr.decode("utf-8", "replace"))
            carpeta = next((vinculada / "_Cierre_Salidas").glob(f"{TR.NIT_A}_*"))
            datos = json.loads((carpeta / "estado.json").read_text(encoding="utf-8"))
            datos["empresa"]["razon_social"] = "ALFA \u2192 \u016d S.A.S."
            (carpeta / "estado.json").write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
            r = correr_en_consola_cp1252("estado_empresa.py", carpeta, "--mostrar")
            self.assertEqual(r.returncode, 0, r.stderr.decode("utf-8", "replace"))
            self.assertIn("ALFA \u2192 \u016d S.A.S.", r.stdout.decode("utf-8"))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_un_guion_del_agente_que_importa_plantillas_escribe_utf8_aunque_la_consola_sea_cp1252(self):
        """El agente arma cada papel con un guion propio, que no pasa por el \u00ab__main__\u00bb de ning\u00fan script. Si plantillas no fuerza UTF-8 al importarse,
        un \u00ab\u2192\u00bb en su salida lo detiene con UnicodeEncodeError y las tildes de los errores del m\u00e9todo le llegan como \u00ab\ufffd\u00bb."""
        tmp = Path(tempfile.mkdtemp(prefix="guion_cp1252_"))
        try:
            guion = tmp / "guion_del_agente.py"
            guion.write_text(f"import sys\nsys.path.insert(0, {str(RAIZ / 'scripts')!r})\nimport plantillas\n"
                             "print('saldo \u2192 cero \u2212 uno')\nraise ValueError('El entregable no cumple las reglas del m\u00e9todo: qu\u00e9 pas\u00f3')\n",
                             encoding="utf-8")
            r = subprocess.run([sys.executable, "-I", "-c", CONSOLA_CP1252, str(guion)], capture_output=True, cwd=tmp, timeout=120)
            self.assertIn("saldo \u2192 cero \u2212 uno", r.stdout.decode("utf-8"), r.stderr.decode("utf-8", "replace"))
            self.assertIn("El entregable no cumple las reglas del m\u00e9todo: qu\u00e9 pas\u00f3", r.stderr.decode("utf-8", "replace"))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


class TestLibreOffice(unittest.TestCase):
    WIN = r"C:\Program Files\LibreOffice\program\soffice.exe"

    def test_lo_encuentra_en_el_path(self):
        self.assertEqual(V.buscar_soffice(which=lambda n: "/usr/bin/soffice" if n == "soffice" else None, existe=lambda p: False), "/usr/bin/soffice")

    def test_en_windows_lo_encuentra_en_su_carpeta_de_instalacion_aunque_no_este_en_el_path(self):
        self.assertEqual(V.buscar_soffice(which=lambda n: None, existe=lambda p: p == self.WIN), self.WIN)
        x86 = r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"
        self.assertEqual(V.buscar_soffice(which=lambda n: None, existe=lambda p: p == x86), x86)

    def test_el_path_manda_sobre_las_carpetas_de_instalacion(self):
        self.assertEqual(V.buscar_soffice(which=lambda n: "/opt/lo/soffice", existe=lambda p: True), "/opt/lo/soffice")

    def test_sin_libreoffice_devuelve_none(self):
        self.assertIsNone(V.buscar_soffice(which=lambda n: None, existe=lambda p: False))

    def test_el_perfil_temporal_se_pasa_como_uri_valida_en_windows_y_en_linux(self):
        self.assertEqual(V.uri_perfil(PureWindowsPath(r"C:\Users\ers\AppData\Local\Temp\recalc_ab\perfil")),
                         "file:///C:/Users/ers/AppData/Local/Temp/recalc_ab/perfil")
        self.assertEqual(V.uri_perfil(PurePosixPath("/tmp/recalc_ab/perfil")), "file:///tmp/recalc_ab/perfil")
        # un nombre de usuario con espacio (por ejemplo «Ana Maria») no puede quedar sin codificar
        self.assertEqual(V.uri_perfil(PureWindowsPath(r"C:\Users\Ana Maria\Temp\perfil")), "file:///C:/Users/Ana%20Maria/Temp/perfil")


SUBPROCESOS = {"run", "Popen", "check_output", "check_call", "call"}
TEMPORALES = {"NamedTemporaryFile", "TemporaryFile", "SpooledTemporaryFile"}


def _kw(llamada, nombre):
    return next((k.value for k in llamada.keywords if k.arg == nombre), None)


def _literal(nodo):
    return nodo.value if isinstance(nodo, ast.Constant) else None


def _modo_es_texto(llamada, posicion):
    """True si la llamada abre en modo texto, False si es binario, None si el modo no es un literal y no se puede saber."""
    modo = _kw(llamada, "mode")
    if modo is None and len(llamada.args) > posicion:
        modo = llamada.args[posicion]
    if modo is None:
        return True  # sin modo, Python abre en texto
    texto = _literal(modo)
    return None if not isinstance(texto, str) else "b" not in texto


def llamadas_sin_codificacion(ruta):
    """Las llamadas de un archivo que leen o escriben texto sin decir la codificación y dependen de la del sistema (cp1252 en Windows)."""
    malas = []
    for c in (n for n in ast.walk(ast.parse(Path(ruta).read_text(encoding="utf-8"))) if isinstance(n, ast.Call)):
        f = c.func
        nombre = f.id if isinstance(f, ast.Name) else (f.attr if isinstance(f, ast.Attribute) else None)
        base = f.value.id if isinstance(f, ast.Attribute) and isinstance(f.value, ast.Name) else None
        con_codificacion = _kw(c, "encoding") is not None
        if base == "subprocess" and nombre in SUBPROCESOS:
            en_texto = _literal(_kw(c, "text")) is True or _literal(_kw(c, "universal_newlines")) is True
            if en_texto and not con_codificacion:
                malas.append((c.lineno, "subprocess en modo texto sin encoding: la salida de los scripts es UTF-8 y Windows la leería como cp1252"))
        elif nombre == "open" and base in (None, "io"):  # open(archivo, modo, buffering, encoding)
            if _modo_es_texto(c, 1) is not False and not con_codificacion and len(c.args) < 4:
                malas.append((c.lineno, "open() en modo texto sin encoding"))
        elif nombre == "open" and isinstance(f, ast.Attribute) and c.args and isinstance(_literal(c.args[0]), str) \
                and set(_literal(c.args[0])) <= set("rwaxbt+"):  # Path.open(modo)
            if _modo_es_texto(c, 0) is not False and not con_codificacion and len(c.args) < 3:
                malas.append((c.lineno, "Path.open() en modo texto sin encoding"))
        elif nombre in ("read_text", "write_text"):
            posicion = 0 if nombre == "read_text" else 1  # encoding es el primer argumento de read_text y el segundo de write_text
            if not con_codificacion and len(c.args) <= posicion:
                malas.append((c.lineno, f"{nombre}() sin encoding"))
        elif nombre in TEMPORALES and _modo_es_texto(c, 0) is True and _kw(c, "mode") is not None and not con_codificacion:
            malas.append((c.lineno, f"{nombre} en modo texto sin encoding"))
    return malas


class TestCodificacionExplicita(unittest.TestCase):
    """En Windows el texto por defecto es cp1252 y `python -I` ignora PYTHONUTF8. Lo que no diga su codificación se lee mal: «válido» llega como
    «vÃ¡lido», y un byte como 0x8d (de «Í») detiene la lectura con UnicodeDecodeError. Esta prueba lo detecta aquí, en cualquier sistema."""

    def _revisar(self, archivos):
        revisados = 0
        for ruta in archivos:
            revisados += 1
            with self.subTest(archivo=ruta.name):
                malas = llamadas_sin_codificacion(ruta)
                self.assertEqual(malas, [], f"{ruta.name}: " + "; ".join(f"línea {n}: {m}" for n, m in malas))
        return revisados

    def test_los_scripts_dicen_su_codificacion_al_leer_y_escribir_texto(self):
        self.assertGreaterEqual(self._revisar(SCRIPTS), 11)

    def test_las_pruebas_dicen_su_codificacion_al_leer_y_escribir_texto(self):
        self.assertGreaterEqual(self._revisar(sorted((RAIZ / "tests").glob("*.py"))), 18)

    def test_el_detector_reconoce_lo_que_debe_marcar_y_deja_pasar_lo_demas(self):
        """Sin esta prueba, un detector que no marca nada también daría verde."""
        tmp = Path(tempfile.mkdtemp(prefix="codif_"))
        try:
            malo = tmp / "malo.py"
            malo.write_text("\n".join([
                "import subprocess, tempfile",
                "subprocess.run(['x'], capture_output=True, text=True)",                  # 2
                "open('a.txt')",                                                         # 3
                "open('a.txt', 'w')",                                                    # 4
                "ruta.read_text()",                                                      # 5
                "ruta.write_text('hola')",                                               # 6
                "ruta.open('w')",                                                        # 7
                "tempfile.NamedTemporaryFile(mode='w')",                                 # 8
            ]) + "\n", encoding="utf-8")
            self.assertEqual([n for n, _ in llamadas_sin_codificacion(malo)], [2, 3, 4, 5, 6, 7, 8])
            bueno = tmp / "bueno.py"
            bueno.write_text("\n".join([
                "import subprocess, tempfile",
                "subprocess.run(['x'], capture_output=True, text=True, encoding='utf-8', errors='replace')",
                "subprocess.run(['x'], capture_output=True)",                             # bytes: no depende de la codificación
                "open('a.bin', 'rb')",
                "open('a.txt', encoding='utf-8')",
                "open('a.txt', 'w', encoding='utf-8')",
                "ruta.read_text(encoding='utf-8')",
                "ruta.write_text('hola', encoding='utf-8')",
                "ruta.open('wb')",
                "ruta.open('w', encoding='utf-8')",
                "zip.open('nombre')",                                                    # no es un archivo de texto del sistema
                "tempfile.NamedTemporaryFile(mode='w', encoding='utf-8')",
                "tempfile.NamedTemporaryFile(suffix='.xlsx')",
            ]) + "\n", encoding="utf-8")
            self.assertEqual(llamadas_sin_codificacion(bueno), [])
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


def descriptores_abiertos(ruta):
    """Descriptores de este proceso que apuntan a `ruta`. Solo se pueden ver en Linux (/proc); en Windows basta con intentar borrar el archivo,
    porque Windows se niega mientras alguien lo tenga abierto (WinError 32)."""
    carpeta = Path("/proc/self/fd")
    if not carpeta.is_dir():
        return []
    real, hallados = os.path.realpath(ruta), []
    for fd in carpeta.iterdir():
        try:
            if os.path.realpath(os.readlink(fd)) == real:
                hallados.append(fd.name)
        except OSError:
            continue
    return hallados


class TestArchivosLiberados(unittest.TestCase):
    """Un libro de openpyxl abierto en modo lectura mantiene su archivo abierto hasta que alguien lo cierra: sus hojas lo referencian en círculo y
    no se libera solo al salir de la función. En Linux nadie lo nota; en Windows el archivo no se puede borrar ni mover («WinError 32»), y el
    temporal de la prueba, o el balance que el contador quiere renombrar, falla. Cada lector tiene que cerrar el libro él mismo, tanto cuando
    lee bien como cuando se detiene con un error."""

    def setUp(self):
        self.dir = Path(tempfile.mkdtemp(prefix="liberado_"))
        self.addCleanup(shutil.rmtree, self.dir, ignore_errors=True)
        gc.disable()  # sin el recolector de ciclos, lo que no se cerró a propósito se nota: así se parece a Windows
        self.addCleanup(gc.enable)

    def balance(self, nombre="b.xlsx", con_encabezado=True):
        ruta = self.dir / nombre
        if con_encabezado:
            TL.libro(ruta, TL.ENC_CURSO, TL.FILAS_BASE)
        else:
            TL.libro(ruta, ["a", "b", "c"], [[1, 2, 3]])  # un libro que no es un balance
        return ruta

    def assertLibre(self, ruta):
        self.assertEqual(descriptores_abiertos(ruta), [], "el archivo sigue abierto")
        ruta.unlink()  # en Windows esto falla si sigue abierto
        self.assertFalse(ruta.exists())

    def test_lector_de_balances_suelta_el_archivo_despues_de_leer(self):
        ruta = self.balance()
        LB.leer_balance(ruta)
        self.assertLibre(ruta)

    def test_lector_de_balances_suelta_el_archivo_si_se_pide_una_hoja_que_no_existe(self):
        ruta = self.balance()
        with self.assertRaises(LB.BalanceError):
            LB.leer_balance(ruta, hoja="Hoja que no existe")
        self.assertLibre(ruta)

    def test_lector_de_balances_suelta_el_archivo_si_el_libro_no_es_un_balance(self):
        ruta = self.balance(con_encabezado=False)
        with self.assertRaises(LB.BalanceError):
            LB.leer_balance(ruta)
        self.assertLibre(ruta)

    def test_cuadre_de_notas_suelta_el_archivo_despues_de_leer(self):
        ruta = self.balance()
        cuentas, _, _ = CN.leer_balance(str(ruta))
        self.assertTrue(cuentas, "la prueba debe leer cuentas de verdad")
        self.assertLibre(ruta)

    def test_cuadre_de_notas_suelta_el_archivo_si_falta_el_encabezado(self):
        ruta = self.balance(con_encabezado=False)
        with self.assertRaises(SystemExit):
            CN.leer_balance(str(ruta))
        self.assertLibre(ruta)

    def test_cuadre_de_notas_suelta_el_archivo_si_faltan_columnas(self):
        ruta = self.dir / "sin_columnas.xlsx"
        TL.libro(ruta, ["Código cuenta contable", "Nombre"], [["11050501", "Caja"]])  # trae el encabezado, pero no Transaccional ni saldo
        with self.assertRaises(SystemExit):
            CN.leer_balance(str(ruta))
        self.assertLibre(ruta)


class TestLibrosDeSoloLecturaSeCierran(unittest.TestCase):
    """La misma regla, pero vista en el código: toda función que abra un libro con read_only=True debe llamar a close() en algún punto."""

    def test_cada_funcion_que_abre_un_libro_en_modo_lectura_lo_cierra(self):
        revisados = 0
        for ruta in SCRIPTS:
            arbol = ast.parse(ruta.read_text(encoding="utf-8"))
            for fn in (n for n in ast.walk(arbol) if isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef))):
                abre = [c for c in ast.walk(fn) if isinstance(c, ast.Call) and getattr(c.func, "attr", None) == "load_workbook"
                        and _literal(_kw(c, "read_only")) is True]
                if not abre:
                    continue
                revisados += 1
                cierra = any(isinstance(c, ast.Call) and getattr(c.func, "attr", None) == "close" for c in ast.walk(fn))
                with self.subTest(archivo=ruta.name, funcion=fn.name):
                    self.assertTrue(cierra, f"{ruta.name}: {fn.name}() abre un libro con read_only=True y no lo cierra")
        self.assertGreaterEqual(revisados, 4, "debe encontrar al menos los cuatro lugares conocidos")


if __name__ == "__main__":
    unittest.main()
