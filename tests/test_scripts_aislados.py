# -*- coding: utf-8 -*-
"""Todos los scripts deben arrancar con Python aislado (-I), que es como se corren sobre archivos de terceros.

En modo aislado Python no agrega la carpeta del script al path; cada script debe encargarse de encontrar a sus hermanos.
"""
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
SCRIPTS = sorted(p for p in (RAIZ / "scripts").glob("*.py") if not p.name.startswith("_"))


class TestScriptsAislados(unittest.TestCase):
    def test_hay_scripts_que_revisar(self):
        self.assertGreaterEqual(len(SCRIPTS), 7)

    def test_cada_script_arranca_y_responde_a_help_con_python_aislado(self):
        fallos = []
        with tempfile.TemporaryDirectory() as vacia:
            for s in SCRIPTS:
                r = subprocess.run([sys.executable, "-I", str(s), "--help"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120, cwd=vacia)
                if r.returncode != 0:
                    ultima = r.stderr.strip().splitlines()[-1] if r.stderr.strip() else f"salida {r.returncode}"
                    fallos.append(f"{s.name}: {ultima}")
        self.assertEqual(fallos, [])


if __name__ == "__main__":
    unittest.main(verbosity=2)
