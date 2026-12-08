# -*- coding: utf-8 -*-
"""Pruebas de tablero_cierre.py (módulo 8: tareas, cronograma y dashboard del cierre). Datos sintéticos inventados para la prueba.

Las cifras esperadas se calcularon a mano con el método: ventana de días hábiles (sin sábados, domingos ni festivos de la Ley 51 de 1983),
plazo de 1 a 20 por regla, día de inicio = techo(plazo x N / 40) y día límite = techo(plazo x N / 20). Las listas de festivos de 2026 y 2027
del material del curso sirven de oráculo independiente del cálculo de la Pascua y de los festivos trasladables.

Balance de prueba: 21 tareas con la ventana del 04/01/2027 al 29/01/2027 (19 días hábiles; el 11/01/2027 es festivo), materialidad
$ 5.000.000 y «hoy» el 15/01/2027 (tercer día hábil siguiente: 20/01/2027).
"""
import contextlib
import datetime as dt
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))
sys.path.insert(0, str(RAIZ / "tests"))

import openpyxl

import lector_balance as LB
import plantillas as P
import tablero_cierre as T
import verificar_entregable as V
from test_aplicar_asientos import ENC, crear_balance

D = dt.date
EMPRESA = {"nit": "900000001", "dv": "2", "razon_social": "ALFA SINTETICA S.A.S."}
CORTE = D(2026, 12, 31)
HOY = D(2027, 1, 15)
AHORA = dt.datetime(2027, 1, 15, 9, 30)
MATERIALIDAD = 5_000_000
RAYA = chr(0x2014)
SIN_LO = {"return_value": (False, "sin LibreOffice")}
COLUMNAS = ["Grupo", "Nombre del grupo", "Cuenta", "Nombre de la cuenta", "Saldo", "Prioridad", "Tarea", "Agente", "Cargo sugerido",
            "Responsable", "Fecha inicio", "Fecha límite", "Días hábiles", "Estado", "Situación", "Hecho el", "Nota"]
CHROME = shutil.which("google-chrome") or shutil.which("chromium") or shutil.which("chromium-browser")
NODE = shutil.which("node")
SOFFICE = shutil.which("soffice") or shutil.which("libreoffice")


def raiz_playwright():
    """Carpeta node_modules que trae Playwright (para la prueba de clics en Chrome), o None si no está."""
    candidatas = [c for c in os.environ.get("NODE_PATH", "").split(os.pathsep) if c] + ["/opt/npm-tools/node_modules"]
    if NODE and shutil.which("npm"):
        try:
            candidatas.append(subprocess.run(["npm", "root", "-g"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=30).stdout.strip())
        except (OSError, subprocess.SubprocessError):
            pass
    return next((c for c in candidatas if c and os.path.isdir(os.path.join(c, "playwright"))), None)


PLAYWRIGHT = raiz_playwright()

# Festivos de 2026 y 2027 según el material del curso (dd/mm/aaaa): oráculo independiente
FESTIVOS_CURSO = """01/01/2026, 12/01/2026, 23/03/2026, 02/04/2026, 03/04/2026, 01/05/2026, 18/05/2026, 08/06/2026,
15/06/2026, 29/06/2026, 20/07/2026, 07/08/2026, 17/08/2026, 12/10/2026, 02/11/2026, 16/11/2026, 08/12/2026, 25/12/2026,
01/01/2027, 11/01/2027, 22/03/2027, 25/03/2027, 26/03/2027, 01/05/2027, 10/05/2027, 31/05/2027, 07/06/2027, 05/07/2027,
20/07/2027, 07/08/2027, 16/08/2027, 18/10/2027, 01/11/2027, 15/11/2027, 08/12/2027, 25/12/2027"""


def fechas_curso():
    return [dt.datetime.strptime(t.strip(), "%d/%m/%Y").date() for t in FESTIVOS_CURSO.replace("\n", " ").split(",")]


# ------------------------------------------------------------------ balance de prueba (saldo: débito +, crédito -)
BASE = [  # (código, nombre, [(nit, tercero, saldo)])
    ("11050501", "Caja general", [("900000001", "ALFA SINTETICA", 250_000)]),
    ("11100501", "Bancos cuenta corriente", [("900000001", "ALFA SINTETICA", 20_000_000)]),
    ("11959501", "Cuenta PUENTE de recaudos", [("900000001", "ALFA SINTETICA", 249_999)]),
    ("13050501", "Clientes nacionales", [("800000011", "Cliente Uno", 20_000_000), ("800000012", "Cliente Dos", 10_000_000)]),
    ("13200501", "Préstamo a sociedad VINCULADA", [("800000031", "Vinculada Uno", 4_999_999)]),
    ("13359501", "Préstamos a trabajadores", [("800000041", "Trabajador Uno", 5_000_000)]),
    ("13990501", "Deterioro de cartera", [("900000001", "ALFA SINTETICA", -1_000_000)]),
    ("14350501", "Mercancías no fabricadas por la empresa", [("900000001", "ALFA SINTETICA", 12_000_000)]),
    ("15240501", "Equipo de oficina", [("900000001", "ALFA SINTETICA", 8_000_000)]),
    ("15920501", "Depreciación acumulada", [("900000001", "ALFA SINTETICA", -2_000_000)]),
    ("21050101", "Obligaciones financieras", [("900000001", "ALFA SINTETICA", -10_000_000)]),
    ("22050101", "Proveedores nacionales", [("800000021", "Proveedor Uno", -9_000_000), ("800000022", "Proveedor Dos", -6_000_000)]),
    ("24080101", "IVA por pagar", [("900000001", "ALFA SINTETICA", -3_000_000)]),
    ("28959501", "Consignaciones por identificar", [("900000001", "ALFA SINTETICA", -100_000)]),
    ("31050501", "Capital social", [("900000001", "ALFA SINTETICA", -20_000_000)]),
    ("41350501", "Comercio al por mayor", [("900000001", "ALFA SINTETICA", -60_000_000)]),
    ("41359501", "Comercio al por menor", [("900000001", "ALFA SINTETICA", -20_000_000)]),
    ("42100501", "Intereses", [("900000001", "ALFA SINTETICA", -500_000)]),
    ("51050501", "Gastos de personal", [("900000001", "ALFA SINTETICA", 18_000_000)]),
    ("51350501", "Servicios", [("900000001", "ALFA SINTETICA", 4_000_000)]),
    ("53050501", "Gastos financieros", [("900000001", "ALFA SINTETICA", 300_000)]),
    ("54050101", "Impuesto de renta", [("900000001", "ALFA SINTETICA", 0)]),           # saldo cero: se descarta
    ("61350501", "Costo de ventas", [("900000001", "ALFA SINTETICA", 40_000_000)]),
    ("81050501", "Derechos contingentes", [("900000001", "ALFA SINTETICA", 1_000_000)]),  # cuenta de orden: fuera del tablero
]
PLUG = -sum(s for c, _, ts in BASE if c[0] in "1234567" for _, _, s in ts)
CUENTAS = BASE + [("37050501", "Utilidades acumuladas", [("900000001", "ALFA SINTETICA", PLUG)])]


def filas_balance(cuentas=None, descuadre=0):
    filas = [("Clase", "No", "1", "Activo", None, None, 0, 0, 0, 777), ("Grupo", "No", "11", "Disponible", None, None, 0, 0, 0, 555)]
    for codigo, nombre, terceros in cuentas or CUENTAS:
        for nit, tercero, s in terceros:
            filas.append(("Auxiliar", "Sí", codigo, nombre, nit, tercero, 0, max(s, 0), max(-s, 0), s))
    if descuadre:
        filas.append(("Auxiliar", "Sí", "11050501", "Caja general", "900000001", "ALFA SINTETICA", 0, descuadre, 0, descuadre))
    return filas


# cuenta -> (saldo, prioridad, agentes, cargo, plazo, inicio, límite, días hábiles de la tarea)
ESPERADO = {
    "11050501": (250_000, "Media", [], "Tesorero", 2, D(2027, 1, 4), D(2027, 1, 5), 2),
    "11100501": (20_000_000, "Alta", ["BANCOS"], "Tesorero", 5, D(2027, 1, 6), D(2027, 1, 8), 3),
    "11959501": (249_999, "Baja", ["P2"], "Contador general", 5, D(2027, 1, 6), D(2027, 1, 8), 3),
    "13050501": (30_000_000, "Alta", ["P5", "P4"], "Jefe de cartera", 10, D(2027, 1, 8), D(2027, 1, 18), 6),
    "13200501": (4_999_999, "Media", ["P2", "P5"], "Contador general", 10, D(2027, 1, 8), D(2027, 1, 18), 6),
    "13359501": (5_000_000, "Alta", ["P7"], "Coordinador de nómina", 5, D(2027, 1, 6), D(2027, 1, 8), 3),
    "13990501": (-1_000_000, "Media", ["P5"], "Jefe de cartera", 10, D(2027, 1, 8), D(2027, 1, 18), 6),
    "14350501": (12_000_000, "Alta", ["P6"], "Jefe de bodega e inventarios", 7, D(2027, 1, 7), D(2027, 1, 13), 4),
    "15240501": (8_000_000, "Alta", ["P8"], "Contador general", 12, D(2027, 1, 12), D(2027, 1, 20), 7),
    "15920501": (-2_000_000, "Media", ["P8"], "Contador general", 12, D(2027, 1, 12), D(2027, 1, 20), 7),
    "21050101": (-10_000_000, "Alta", ["P9"], "Tesorero", 5, D(2027, 1, 6), D(2027, 1, 8), 3),
    "22050101": (-15_000_000, "Alta", ["P2", "P4"], "Jefe de compras", 10, D(2027, 1, 8), D(2027, 1, 18), 6),
    "24080101": (-3_000_000, "Media", ["P10"], "Analista de impuestos", 8, D(2027, 1, 7), D(2027, 1, 14), 5),
    "28959501": (-100_000, "Baja", ["P2"], "Tesorero", 5, D(2027, 1, 6), D(2027, 1, 8), 3),
    "31050501": (-20_000_000, "Alta", ["P9"], "Contador general", 20, D(2027, 1, 18), D(2027, 1, 29), 10),
    "37050501": (PLUG, "Alta", ["P9"], "Contador general", 20, D(2027, 1, 18), D(2027, 1, 29), 10),
    "41": (-80_000_000, "Alta", ["P3", "P10"], "Contador general", 7, D(2027, 1, 7), D(2027, 1, 13), 4),
    "42": (-500_000, "Media", ["P3"], "Contador general", 7, D(2027, 1, 7), D(2027, 1, 13), 4),
    "51": (22_000_000, "Alta", ["P3"], "Contador general", 7, D(2027, 1, 7), D(2027, 1, 13), 4),
    "53": (300_000, "Media", ["P3"], "Contador general", 7, D(2027, 1, 7), D(2027, 1, 13), 4),
    "61": (40_000_000, "Alta", ["P6"], "Jefe de costos", 7, D(2027, 1, 7), D(2027, 1, 13), 4),
}
ORDEN = list(ESPERADO)
DIAS = [D(2027, 1, d) for d in (4, 5, 6, 7, 8, 12, 13, 14, 15, 18, 19, 20, 21, 22, 25, 26, 27, 28, 29)]
CONTADOR = ["11959501", "13200501", "15240501", "15920501", "31050501", "37050501", "41", "42", "51", "53"]  # cargo «Contador general»
INDICADORES_INICIALES = {"total": 21, "hechas": 0, "en_curso": 0, "pendientes": 21, "vencidas": 13, "vencen_pronto": 6,
                         "alta_sin_responsable": 12, "avance": 0.0, "dias_restantes": 11, "saldo_alta": 273_199_998}
CARGA = [1, 1, 5, 12, 16, 13, 13, 7, 6, 8, 4, 4, 2, 2, 2, 2, 2, 2, 2]
PLAN = [0, 1, 1, 1, 6, 6, 12, 13, 13, 17, 17, 19, 19, 19, 19, 19, 19, 19, 21]


def editar_excel(ruta, cambios, hoja="Tareas"):
    """cambios: {cuenta: {encabezado: valor}}. Escribe en la fila de la cuenta, como lo haría el contador al diligenciar el Excel."""
    wb = openpyxl.load_workbook(ruta)
    ws = wb[hoja]
    cols = {ws.cell(6, j).value: j for j in range(1, ws.max_column + 1)}
    filas = {str(ws.cell(i, cols["Cuenta"]).value): i for i in range(7, ws.max_row + 1)}
    for cuenta, campos in cambios.items():
        for campo, valor in campos.items():
            ws.cell(filas[cuenta], cols[campo], valor)
    wb.save(ruta)


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="tablero_"))
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)
        self.balance = self.tmp / "Balance.xlsx"
        crear_balance(self.balance, filas_balance())

    def construir(self, **kw):
        args = dict(corte=CORTE, materialidad=MATERIALIDAD, hoy=HOY, ahora=AHORA)
        args.update(kw)
        return T.construir(self.balance, EMPRESA, **args)

    @staticmethod
    def fila(res, cuenta):
        return next(f for f in res["filas"] if f["cuenta"] == cuenta)

    def excel(self, res, nombre="Tablero.xlsx", recalcular=False):
        ruta = self.tmp / nombre
        if recalcular:
            T.escribir_excel(res, ruta)
        else:
            with mock.patch.object(V, "recalcular_xlsx", **SIN_LO):
                T.escribir_excel(res, ruta)
        return ruta


# ====================================================================== calendario
class TestCalendario(unittest.TestCase):
    def test_pascua_de_anios_conocidos(self):
        casos = {2008: D(2008, 3, 23), 2011: D(2011, 4, 24), 2024: D(2024, 3, 31), 2025: D(2025, 4, 20),
                 2026: D(2026, 4, 5), 2027: D(2027, 3, 28), 2038: D(2038, 4, 25)}
        for anio, esperado in casos.items():
            self.assertEqual(T.pascua(anio), esperado, anio)

    def test_festivos_de_2026_y_2027_coinciden_con_el_material_del_curso(self):
        calculados = set(T.festivos(2026)) | set(T.festivos(2027))
        self.assertEqual(sorted(calculados), sorted(fechas_curso()))
        self.assertEqual((len(T.festivos(2026)), len(T.festivos(2027))), (18, 18))

    def test_cada_festivo_tiene_su_nombre(self):
        f = T.festivos(2026)
        self.assertEqual(f[D(2026, 1, 1)], "Año Nuevo")
        self.assertEqual(f[D(2026, 1, 12)], "Día de los Reyes Magos")
        self.assertEqual(f[D(2026, 4, 2)], "Jueves Santo")
        self.assertEqual(f[D(2026, 4, 3)], "Viernes Santo")
        self.assertEqual(f[D(2026, 5, 18)], "Ascensión del Señor")
        self.assertEqual(f[D(2026, 6, 8)], "Corpus Christi")
        self.assertEqual(f[D(2026, 6, 15)], "Sagrado Corazón de Jesús")
        self.assertEqual(f[D(2026, 12, 25)], "Navidad")
        self.assertTrue(all(isinstance(n, str) and n for n in T.festivos(2030).values()))

    def test_los_festivos_trasladables_caen_en_lunes_y_los_fijos_no_se_mueven(self):
        for anio in range(1984, 2101):
            p = T.pascua(anio)
            fijos = {D(anio, 1, 1), D(anio, 5, 1), D(anio, 7, 20), D(anio, 8, 7), D(anio, 12, 8), D(anio, 12, 25),
                     p - dt.timedelta(days=3), p - dt.timedelta(days=2)}
            fest = T.festivos(anio)
            self.assertTrue(fijos <= set(fest), anio)
            for d in fest:
                self.assertEqual(d.year, anio)
                if d not in fijos:
                    self.assertEqual(d.weekday(), 0, f"{d} no es lunes")

    def test_dos_festivos_el_mismo_dia_cuentan_una_vez_y_conservan_los_dos_nombres(self):
        # 2025: el Sagrado Corazón (Pascua + 71) y San Pedro y San Pablo (29/06 pasa al lunes) caen el 30/06
        f = T.festivos(2025)
        self.assertIn("Sagrado Corazón", f[D(2025, 6, 30)])
        self.assertIn("San Pedro y San Pablo", f[D(2025, 6, 30)])
        self.assertEqual(len(f), 17)

    def test_anios_anteriores_a_la_ley_no_se_calculan(self):
        with self.assertRaisesRegex(ValueError, "1984"):
            T.festivos(1983)

    def test_calendario_junta_anios_y_aplica_ajustes_del_usuario(self):
        cal = T.calendario([2026, 2027])
        self.assertEqual(len(cal), 36)
        cal = T.calendario([2027], extra=[D(2027, 1, 5)], quitar=[D(2027, 1, 11)])
        self.assertIn(D(2027, 1, 5), cal)
        self.assertNotIn(D(2027, 1, 11), cal)
        self.assertTrue(cal[D(2027, 1, 5)])
        self.assertEqual(len(cal), 18)  # 18 - 1 + 1

    def test_dia_habil(self):
        fest = T.calendario([2027])
        self.assertTrue(T.es_habil(D(2027, 1, 4), fest))        # lunes
        self.assertFalse(T.es_habil(D(2027, 1, 9), fest))       # sábado
        self.assertFalse(T.es_habil(D(2027, 1, 10), fest))      # domingo
        self.assertFalse(T.es_habil(D(2027, 1, 11), fest))      # lunes festivo
        self.assertTrue(T.es_habil(D(2027, 1, 29), fest))       # viernes

    def test_ventana_del_ejemplo_tiene_19_dias_habiles(self):
        fest = T.calendario([2027])
        dias = T.dias_habiles(D(2027, 1, 4), D(2027, 1, 29), fest)
        self.assertEqual(dias, DIAS)
        self.assertEqual(T.dias_habiles(D(2027, 1, 9), D(2027, 1, 10), fest), [])
        self.assertEqual(T.dias_habiles(D(2027, 1, 5), D(2027, 1, 5), fest), [D(2027, 1, 5)])
        self.assertEqual(T.dias_habiles(D(2027, 1, 6), D(2027, 1, 5), fest), [])

    def test_primer_dia_habil_despues_y_anterior(self):
        fest = T.calendario([2026, 2027])
        self.assertEqual(T.siguiente_habil(D(2026, 12, 31), fest), D(2027, 1, 4))   # 1/1 festivo y fin de semana
        self.assertEqual(T.siguiente_habil(D(2027, 1, 4), fest), D(2027, 1, 5))
        self.assertEqual(T.habil_anterior(D(2027, 1, 29), fest), D(2027, 1, 29))
        self.assertEqual(T.habil_anterior(D(2027, 1, 11), fest), D(2027, 1, 8))     # festivo y fin de semana antes
        self.assertEqual(T.habil_anterior(D(2026, 12, 26), fest), D(2026, 12, 24))  # el 25/12 es festivo

    def test_sumar_dias_habiles(self):
        fest = T.calendario([2027])
        self.assertEqual(T.sumar_habiles(D(2027, 1, 15), 3, fest), D(2027, 1, 20))
        self.assertEqual(T.sumar_habiles(D(2027, 1, 16), 3, fest), D(2027, 1, 20))  # desde un sábado
        self.assertEqual(T.sumar_habiles(D(2027, 1, 7), 3, fest), D(2027, 1, 13))   # salta el fin de semana y el festivo
        self.assertEqual(T.sumar_habiles(D(2027, 1, 7), 0, fest), D(2027, 1, 7))

    def test_ventana_por_defecto(self):
        fest = T.calendario([2026, 2027])
        self.assertEqual(T.ventana_por_defecto(D(2026, 12, 31), fest), (D(2027, 1, 4), D(2027, 1, 29)))
        # inicio + 25 días cae en sábado: el día hábil anterior (el 25/12 es festivo, queda el 24)
        self.assertEqual(T.ventana_por_defecto(D(2026, 11, 30), fest), (D(2026, 12, 1), D(2026, 12, 24)))
        # el primer día hábil después del corte salta el festivo del lunes 11/01; inicio + 25 = sábado 06/02 pasa al viernes
        self.assertEqual(T.ventana_por_defecto(D(2027, 1, 8), fest), (D(2027, 1, 12), D(2027, 2, 5)))

    def test_cierre_por_semanas_termina_el_viernes_de_la_ultima_semana(self):
        fest = T.calendario([2027])
        lunes = D(2027, 1, 4)
        self.assertEqual(T.cierre_por_semanas(lunes, 1, fest), D(2027, 1, 8))
        self.assertEqual(T.cierre_por_semanas(lunes, 3, fest), D(2027, 1, 22))
        self.assertEqual(T.cierre_por_semanas(lunes, 4, fest), D(2027, 1, 29))
        self.assertEqual(T.cierre_por_semanas(lunes, 4, fest), T.cierre_por_defecto(lunes, fest))  # cuatro semanas es el defecto del método

    def test_cierre_por_semanas_retrocede_si_cae_en_festivo_o_fin_de_semana(self):
        fest = T.calendario([2027])
        # 12 semanas desde el lunes 04/01 caen en el viernes 26/03, Viernes Santo (jueves y viernes santos son festivos): queda el miércoles 24/03
        self.assertEqual(T.cierre_por_semanas(D(2027, 1, 4), 12, fest), D(2027, 3, 24))
        # desde un miércoles, 2 semanas son 11 días: el sábado 24/01 retrocede al viernes 22/01
        self.assertEqual(T.cierre_por_semanas(D(2027, 1, 13), 2, fest), D(2027, 1, 22))

    def test_cierre_por_semanas_rechaza_semanas_fuera_de_rango_o_de_otro_tipo(self):
        fest = T.calendario([2027])
        for malo in (0, 13, -1, 2.5, "4", None, True):
            with self.subTest(semanas=malo), self.assertRaisesRegex(ValueError, "entero de 1 a 12"):
                T.cierre_por_semanas(D(2027, 1, 4), malo, fest)
        for bueno in (1, 12):
            T.cierre_por_semanas(D(2027, 1, 4), bueno, fest)


# ====================================================================== programación de fechas
class TestProgramacion(unittest.TestCase):
    def test_dias_de_inicio_y_limite_con_19_dias_habiles(self):
        esperado = {1: (1, 1), 2: (1, 2), 3: (2, 3), 4: (2, 4), 5: (3, 5), 6: (3, 6), 7: (4, 7), 8: (4, 8), 9: (5, 9), 10: (5, 10),
                    11: (6, 11), 12: (6, 12), 13: (7, 13), 14: (7, 14), 15: (8, 15), 16: (8, 16), 17: (9, 17), 18: (9, 18),
                    19: (10, 19), 20: (10, 19)}
        for plazo, par in esperado.items():
            self.assertEqual((T.dia_inicio(plazo, 19), T.dia_limite(plazo, 19)), par, f"plazo {plazo}")

    def test_otras_ventanas(self):
        self.assertEqual([(T.dia_inicio(p, 1), T.dia_limite(p, 1)) for p in (1, 10, 20)], [(1, 1)] * 3)
        self.assertEqual([(T.dia_inicio(p, 2), T.dia_limite(p, 2)) for p in (1, 10, 20)], [(1, 1), (1, 1), (1, 2)])
        self.assertEqual([(T.dia_inicio(p, 10), T.dia_limite(p, 10)) for p in (5, 20)], [(2, 3), (5, 10)])
        self.assertEqual([(T.dia_inicio(p, 24), T.dia_limite(p, 24)) for p in (5, 10)], [(3, 6), (6, 12)])
        self.assertEqual((T.dia_inicio(1, 40), T.dia_limite(1, 40)), (1, 2))
        self.assertEqual(T.dia_limite(20, 40), 40)

    def test_el_limite_nunca_pasa_de_la_ventana_y_el_inicio_no_pasa_del_limite(self):
        for n in range(1, 61):
            for plazo in range(1, 21):
                i, l = T.dia_inicio(plazo, n), T.dia_limite(plazo, n)
                self.assertTrue(1 <= i <= l <= n, (plazo, n, i, l))
            self.assertEqual(T.dia_limite(20, n), n)

    def test_plazo_fuera_de_1_a_20_se_rechaza(self):
        for malo in (0, 21, -3, 5.5, "5", None):
            with self.assertRaisesRegex(ValueError, "plazo"):
                T.dia_inicio(malo, 19)

    def test_programar_devuelve_fechas_y_dias_habiles_de_la_tarea(self):
        self.assertEqual(T.programar(5, DIAS), (D(2027, 1, 6), D(2027, 1, 8), 3))
        self.assertEqual(T.programar(2, DIAS), (D(2027, 1, 4), D(2027, 1, 5), 2))
        self.assertEqual(T.programar(10, DIAS), (D(2027, 1, 8), D(2027, 1, 18), 6))
        self.assertEqual(T.programar(20, DIAS), (D(2027, 1, 18), D(2027, 1, 29), 10))
        with self.assertRaisesRegex(ValueError, "ventana"):
            T.programar(5, [])


# ====================================================================== reglas
class TestReglas(unittest.TestCase):
    def reglas(self):
        return T.cargar_reglas()

    def test_el_archivo_de_reglas_trae_las_del_curso(self):
        r = self.reglas()
        self.assertEqual((len(r["reglas_nombre"]), len(r["reglas_codigo"])), (6, 54))
        ids = {m["id"] for m in P.cargar_registro()["modulos"]}
        for regla in r["reglas_nombre"] + r["reglas_codigo"]:
            self.assertTrue(set(regla["agentes"]) <= ids, regla)
            self.assertTrue(1 <= regla["plazo"] <= 20)
        self.assertNotIn(RAYA, json.dumps(r, ensure_ascii=False))

    def test_el_archivo_de_reglas_cubre_las_clases_1_a_7_y_los_grupos_usuales(self):
        r = self.reglas()
        for clase in "1234567":
            self.assertIsNotNone(T.resolver_regla(clase + "9999999", "Cuenta cualquiera", r), clase)
        for g in ("11", "13", "14", "15", "21", "22", "23", "24", "25", "31", "36", "37", "41", "42", "51", "52", "53", "54", "61"):
            self.assertIn(g, r["grupos"])

    def regla(self, codigo, nombre="Cuenta cualquiera"):
        return T.resolver_regla(codigo, nombre, self.reglas())

    def test_gana_el_prefijo_de_codigo_mas_largo(self):
        self.assertEqual(self.regla("13990501")["tarea"], "Comparar con el deterioro calculado y ajustar la diferencia")   # 1399 le gana a 13
        self.assertEqual(self.regla("13050501")["agentes"], ["P5", "P4"])                                               # 1305 le gana a 13
        self.assertEqual(self.regla("13950501")["plazo"], 10)                                                           # solo 13
        self.assertEqual(self.regla("11050501")["plazo"], 2)                                                            # 1105 le gana a 11
        self.assertEqual(self.regla("11200501")["agentes"], ["BANCOS"])                                                 # 1120
        self.assertEqual(self.regla("11900501")["cargo"], "Tesorero")                                                   # solo 11
        self.assertEqual(self.regla("18900501")["tarea"], "Verificar el soporte del saldo")                             # solo 1
        self.assertEqual(self.regla("51050501")["tarea"], "Revisar que los gastos estén causados todos los meses")     # 5
        self.assertEqual(self.regla("54050501")["agentes"], ["P10"])                                                    # 54 le gana a 5
        self.assertEqual(self.regla("41")["agentes"], ["P3", "P10"])                                                    # grupo de dos dígitos

    def test_la_regla_por_nombre_va_primero_sin_importar_tildes_ni_mayusculas(self):
        r = self.regla("13200501", "Préstamo a sociedad VINCULADA")
        self.assertEqual(r["tarea"], "Confirmar el saldo con el vinculado: abonos del año, intereses y deterioro individual")
        self.assertEqual(r["agentes"], ["P2", "P5"])
        self.assertEqual(self.regla("11959501", "Cuenta PUENTE de recaudos")["tarea"].split(":")[0], "Dejar en cero")
        self.assertEqual(self.regla("13959501", "Partidas Transitorias")["plazo"], 5)
        self.assertEqual(self.regla("28959501", "Consignaciones POR IDENTIFICAR")["cargo"], "Tesorero")
        self.assertEqual(self.regla("13259501", "Cuentas por cobrar a socios")["plazo"], 10)
        self.assertEqual(self.regla("13359501", "Préstamos a trabajadores")["cargo"], "Coordinador de nómina")

    def test_la_regla_por_nombre_exige_que_el_codigo_empiece_por_su_prefijo(self):
        # «puente» solo aplica a la clase 1; «por identificar» solo a la clase 2; «vinculad» solo al grupo 13
        self.assertEqual(self.regla("21050101", "Obligación puente")["plazo"], 5)       # sale de la regla 21, no de la de nombre
        self.assertEqual(self.regla("21050101", "Obligación puente")["agentes"], ["P9"])
        self.assertEqual(self.regla("11050501", "Caja por identificar")["plazo"], 2)    # 1105, no la de «por identificar»
        self.assertEqual(self.regla("14350501", "Inventario vinculado")["agentes"], ["P6"])

    def test_regla_con_tilde_en_el_archivo_encuentra_el_nombre_sin_tilde(self):
        reglas = {"reglas_nombre": [{"prefijo": "13", "contiene": "préstamo", "tarea": "T", "agentes": [], "cargo": "C", "plazo": 3}],
                  "reglas_codigo": [{"prefijo": "1", "tarea": "General", "agentes": [], "cargo": "C", "plazo": 9}]}
        self.assertEqual(T.resolver_regla("13950501", "PRESTAMO A SOCIO", reglas)["tarea"], "T")
        self.assertEqual(T.resolver_regla("13950501", "Otra cosa", reglas)["tarea"], "General")

    def test_sin_regla_devuelve_none(self):
        reglas = {"reglas_nombre": [], "reglas_codigo": [{"prefijo": "1", "tarea": "General", "agentes": [], "cargo": "C", "plazo": 9}]}
        self.assertIsNone(T.resolver_regla("21050101", "Obligaciones", reglas))

    def test_la_regla_dice_cual_la_aplico(self):
        self.assertEqual(self.regla("13990501")["regla"], "codigo 1399")
        self.assertEqual(self.regla("13200501", "Préstamo vinculado")["regla"], "nombre 13 vinculad")

    # ---- validación del archivo editable
    def escribir(self, datos):
        ruta = Path(tempfile.mkdtemp(prefix="reglas_")) / "reglas.json"
        self.addCleanup(shutil.rmtree, ruta.parent, ignore_errors=True)
        ruta.write_text(json.dumps(datos, ensure_ascii=False), encoding="utf-8")
        return ruta

    def base(self):
        return json.loads(json.dumps(self.reglas()))

    def test_un_archivo_valido_y_editado_se_carga(self):
        d = self.base()
        d["reglas_codigo"][0]["plazo"] = 3
        self.assertEqual(T.cargar_reglas(self.escribir(d))["reglas_codigo"][0]["plazo"], 3)

    def test_archivos_mal_editados_se_rechazan_diciendo_que_regla_y_que_falla(self):
        casos = [
            (lambda d: d["reglas_codigo"][5].update(plazo=0), "plazo"),
            (lambda d: d["reglas_codigo"][5].update(plazo=21), "plazo"),
            (lambda d: d["reglas_codigo"][5].update(plazo="5"), "plazo"),
            (lambda d: d["reglas_codigo"][5].update(agentes=["P99"]), "P99"),
            (lambda d: d["reglas_codigo"][5].update(agentes="P2"), "agentes"),
            (lambda d: d["reglas_codigo"][5].update(tarea="  "), "tarea"),
            (lambda d: d["reglas_codigo"][5].update(cargo=""), "cargo"),
            (lambda d: d["reglas_codigo"][5].update(prefijo="13A"), "prefijo"),
            (lambda d: d["reglas_codigo"].append(dict(d["reglas_codigo"][0])), "repetid"),
            (lambda d: d["reglas_nombre"][0].pop("contiene"), "contiene"),
            (lambda d: d["reglas_nombre"][0].update(contiene=""), "contiene"),
            (lambda d: d.pop("reglas_codigo"), "reglas_codigo"),
            (lambda d: d.pop("grupos"), "grupos"),
            (lambda d: d["grupos"].update({"1": "Mal"}), "grupo"),
        ]
        for cambio, texto in casos:
            d = self.base()
            cambio(d)
            with self.assertRaisesRegex(ValueError, texto):
                T.cargar_reglas(self.escribir(d))

    def test_json_danado_o_ruta_inexistente_se_explican(self):
        ruta = self.escribir({})
        ruta.write_text("{no es json", encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "reglas"):
            T.cargar_reglas(ruta)
        with self.assertRaisesRegex(ValueError, "reglas"):
            T.cargar_reglas(ruta.parent / "no_existe.json")


# ====================================================================== prioridad y situación
class TestPrioridadYSituacion(unittest.TestCase):
    def test_prioridad_por_materialidad(self):
        m = 5_000_000
        self.assertEqual(T.prioridad(5_000_000, m), "Alta")
        self.assertEqual(T.prioridad(4_999_999, m), "Media")
        self.assertEqual(T.prioridad(250_000, m), "Media")
        self.assertEqual(T.prioridad(249_999, m), "Baja")
        self.assertEqual(T.prioridad(0.4, m), "Baja")
        self.assertEqual(T.prioridad(-5_000_000, m), "Alta")     # el saldo crédito cuenta por su valor absoluto
        self.assertEqual(T.prioridad(-250_000, m), "Media")

    def test_sin_materialidad_la_prioridad_queda_sin_definir(self):
        for m in (None, 0):
            self.assertEqual(T.prioridad(9_999_999, m), T.SIN_PRIORIDAD)
        self.assertNotIn(RAYA, T.SIN_PRIORIDAD)

    def test_situacion_frente_a_hoy(self):
        hoy, d3 = D(2027, 1, 15), D(2027, 1, 20)
        s = lambda estado, limite: T.situacion(estado, limite, hoy, d3)
        self.assertEqual(s("Pendiente", D(2027, 1, 14)), "Vencida")
        self.assertEqual(s("En curso", D(2027, 1, 14)), "Vencida")
        self.assertEqual(s("Pendiente", D(2027, 1, 15)), "Vence pronto")      # vence hoy
        self.assertEqual(s("Pendiente", D(2027, 1, 20)), "Vence pronto")      # tercer día hábil después de hoy
        self.assertEqual(s("Pendiente", D(2027, 1, 21)), "Al día")
        self.assertEqual(s("Hecho", D(2027, 1, 14)), "Hecha")                 # hecha aunque el límite ya pasó
        self.assertEqual(s("Hecho", D(2027, 1, 29)), "Hecha")


# ====================================================================== lectura del balance y armado de las filas
class TestFilas(Base):
    def test_una_fila_por_cuenta_en_las_clases_1_a_3_y_una_por_grupo_en_las_4_a_7(self):
        res = self.construir()
        self.assertEqual([f["cuenta"] for f in res["filas"]], ORDEN)
        self.assertEqual(len(res["filas"]), 21)

    def test_se_suman_los_terceros_y_no_se_cuentan_los_niveles_superiores(self):
        res = self.construir()
        self.assertEqual(self.fila(res, "13050501")["saldo"], 30_000_000)
        self.assertEqual(self.fila(res, "22050101")["saldo"], -15_000_000)
        self.assertEqual(self.fila(res, "11050501")["saldo"], 250_000)      # no suma las filas «Clase» y «Grupo» del archivo

    def test_los_grupos_de_las_clases_4_a_7_suman_sus_cuentas_y_dicen_cuantas_son(self):
        res = self.construir()
        g = {c: self.fila(res, c) for c in ("41", "42", "51", "53", "61")}
        self.assertEqual(g["41"]["nombre_cuenta"], "Ingresos operacionales (2 cuentas)")
        self.assertEqual(g["42"]["nombre_cuenta"], "Ingresos no operacionales (1 cuenta)")
        self.assertEqual(g["51"]["nombre_cuenta"], "Gastos de administración (2 cuentas)")
        self.assertEqual(g["53"]["nombre_cuenta"], "Gastos no operacionales (1 cuenta)")
        self.assertEqual(g["61"]["nombre_cuenta"], "Costo de ventas y de prestación de servicios (1 cuenta)")
        self.assertEqual((g["41"]["saldo"], g["51"]["saldo"]), (-80_000_000, 22_000_000))
        self.assertEqual({f["grupo"] for f in res["filas"] if f["cuenta"] in g}, {"41", "42", "51", "53", "61"})

    def test_nombres_de_grupo_y_de_cuenta(self):
        res = self.construir()
        self.assertEqual(self.fila(res, "11050501")["grupo"], "11")
        self.assertEqual(self.fila(res, "11050501")["nombre_grupo"], "Disponible")
        self.assertEqual(self.fila(res, "13050501")["nombre_grupo"], "Deudores")
        self.assertEqual(self.fila(res, "15240501")["nombre_grupo"], "Propiedades, planta y equipo")
        self.assertEqual(self.fila(res, "37050501")["nombre_grupo"], "Resultados de ejercicios anteriores")
        self.assertEqual(self.fila(res, "11100501")["nombre_cuenta"], "Bancos cuenta corriente")
        self.assertEqual(self.fila(res, "11100501")["clase"], "1")
        self.assertEqual(self.fila(res, "41")["clase"], "4")

    def test_las_cuentas_con_saldo_cero_se_descartan(self):
        res = self.construir()
        self.assertNotIn("54", [f["cuenta"] for f in res["filas"]])
        self.assertNotIn("54050101", [f["cuenta"] for f in res["filas"]])

    def test_cuentas_de_orden_quedan_fuera_y_se_avisa(self):
        res = self.construir()
        self.assertFalse(any(f["cuenta"].startswith("81") for f in res["filas"]))
        av = [a for a in res["avisos"] if a["codigo"] == "CUENTAS_FUERA_DEL_TABLERO"]
        self.assertEqual(len(av), 1)
        self.assertIn("81050501", av[0]["mensaje"])

    def test_cada_fila_trae_la_regla_que_la_origino(self):
        res = self.construir()
        for cuenta, (saldo, prio, agentes, cargo, plazo, ini, lim, dias) in ESPERADO.items():
            f = self.fila(res, cuenta)
            self.assertEqual((f["agentes"], f["cargo"], f["plazo"]), (agentes, cargo, plazo), cuenta)
            self.assertTrue(f["tarea"], cuenta)
            self.assertTrue(f["regla"], cuenta)
        self.assertEqual(self.fila(res, "13200501")["regla"], "nombre 13 vinculad")
        self.assertEqual(self.fila(res, "13050501")["regla"], "codigo 1305")
        self.assertEqual(self.fila(res, "11959501")["regla"], "nombre 1 puente")
        self.assertEqual(self.fila(res, "51")["regla"], "codigo 5")

    def test_grupo_sin_nombre_en_el_archivo_se_nombra_por_su_codigo_y_se_avisa(self):
        cuentas = CUENTAS + [("48050501", "Ingreso raro", [("900000001", "ALFA SINTETICA", -1_000)]),
                             ("11959502", "Ajuste de balance", [("900000001", "ALFA SINTETICA", 1_000)])]
        crear_balance(self.balance, filas_balance(cuentas))
        res = self.construir()
        f = self.fila(res, "48")
        self.assertEqual(f["nombre_cuenta"], "Grupo 48 (1 cuenta)")
        self.assertEqual(f["nombre_grupo"], "Grupo 48")
        av = [a for a in res["avisos"] if a["codigo"] == "GRUPO_SIN_NOMBRE"]
        self.assertEqual(len(av), 1)
        self.assertIn("48", av[0]["mensaje"])

    def test_cuenta_sin_regla_queda_fuera_y_se_avisa(self):
        reglas = T.cargar_reglas()
        reglas["reglas_codigo"] = [r for r in reglas["reglas_codigo"] if not r["prefijo"].startswith(("6", "7"))]
        res = self.construir(reglas=reglas)
        self.assertNotIn("61", [f["cuenta"] for f in res["filas"]])
        av = [a for a in res["avisos"] if a["codigo"] == "SIN_REGLA"]
        self.assertEqual(len(av), 1)
        self.assertIn("61", av[0]["mensaje"])

    def test_control_de_cuadre_del_balance(self):
        res = self.construir()
        self.assertEqual(res["control"], {"cuadra": True, "diferencia": 0})
        self.assertFalse([a for a in res["avisos"] if a["codigo"] == "BALANCE_NO_CUADRA"])
        crear_balance(self.balance, filas_balance(descuadre=5_000))
        res = self.construir()
        self.assertFalse(res["control"]["cuadra"])
        self.assertEqual(res["control"]["diferencia"], 5_000)
        self.assertEqual(len([a for a in res["avisos"] if a["codigo"] == "BALANCE_NO_CUADRA"]), 1)

    def test_el_saldo_ajustado_se_usa_solo_si_se_pide(self):
        enc = ENC + ["Saldo final ajustado"]
        filas = [f + (f[9] + (1_000 if f[2] == "11100501" else -1_000 if f[2] == "37050501" else 0),) for f in filas_balance()]
        crear_balance(self.balance, filas, enc)
        self.assertEqual(self.fila(self.construir(), "11100501")["saldo"], 20_000_000)
        self.assertEqual(self.fila(self.construir(usar_ajustado=True), "11100501")["saldo"], 20_001_000)

    def test_balance_ilegible_o_sin_encabezados_se_explica(self):
        self.balance.write_bytes(b"no es un excel")
        with self.assertRaises(ValueError) as cm:
            self.construir()
        self.assertTrue(str(cm.exception))
        wb = openpyxl.Workbook()
        wb.active["A1"] = "Nada que ver"
        wb.save(self.balance)
        with self.assertRaisesRegex(ValueError, "balance"):
            self.construir()


# ====================================================================== construcción completa: ventana, fechas, prioridad e indicadores
class TestConstruir(Base):
    def test_ventana_por_defecto_y_dias_habiles(self):
        res = self.construir()
        self.assertEqual((res["inicio"], res["cierre"]), (D(2027, 1, 4), D(2027, 1, 29)))
        self.assertEqual(res["dias"], DIAS)
        self.assertEqual(res["n_dias"], 19)
        self.assertEqual(res["d3"], D(2027, 1, 20))
        self.assertEqual((res["corte"], res["hoy"], res["ahora"], res["materialidad"]), (CORTE, HOY, AHORA, MATERIALIDAD))
        self.assertEqual(res["empresa"]["nit"], "900000001")

    def test_fechas_prioridad_y_dias_de_cada_tarea(self):
        res = self.construir()
        for cuenta, (saldo, prio, agentes, cargo, plazo, ini, lim, dias) in ESPERADO.items():
            f = self.fila(res, cuenta)
            self.assertEqual(
                (f["saldo"], f["prioridad"], f["inicio"], f["limite"], f["dias_habiles"], f["fecha_manual"]),
                (saldo, prio, ini, lim, dias, False), cuenta)

    def test_estado_inicial_de_cada_fila(self):
        for f in self.construir()["filas"]:
            self.assertEqual((f["estado"], f["responsable"], f["hecho_el"], f["nota"]), ("Pendiente", "", None, ""))

    def test_indicadores_con_hoy_15_de_enero(self):
        res = self.construir()
        ind = T.indicadores(res)
        self.assertEqual({k: ind[k] for k in INDICADORES_INICIALES}, INDICADORES_INICIALES)
        self.assertEqual(sorted(f["situacion"] for f in res["filas"]).count("Vencida"), 13)
        self.assertEqual(self.fila(res, "11050501")["situacion"], "Vencida")
        self.assertEqual(self.fila(res, "13050501")["situacion"], "Vence pronto")
        self.assertEqual(self.fila(res, "15240501")["situacion"], "Vence pronto")      # el límite 20/01 es el tercer día hábil
        self.assertEqual(self.fila(res, "31050501")["situacion"], "Al día")

    def test_carga_por_dia_y_curva_del_plan(self):
        res = self.construir()
        self.assertEqual(T.carga_por_dia(res), CARGA)
        self.assertEqual(max(CARGA), 16)
        curva = T.curva_s(res)
        self.assertEqual(curva["dias"], DIAS)
        self.assertEqual(curva["plan"], PLAN)
        self.assertEqual(curva["real"], [0] * 19)

    def test_sobrecarga_por_responsable_sugerido(self):
        res = self.construir()
        self.assertEqual(T.sobrecarga(res), {"Contador general (sugerido)": [D(2027, 1, d) for d in (7, 8, 12, 13, 18)]})
        self.assertEqual(T.sobrecarga(res, umbral=7), {"Contador general (sugerido)": [D(2027, 1, 12), D(2027, 1, 13)]})
        self.assertEqual(T.sobrecarga(res, umbral=8), {})
        self.assertEqual(T.responsable_efectivo(self.fila(res, "11050501")), "Tesorero (sugerido)")
        f = dict(self.fila(res, "11050501"), responsable="Ana")
        self.assertEqual(T.responsable_efectivo(f), "Ana")

    def test_sin_materialidad_no_hay_prioridad_y_se_avisa(self):
        res = self.construir(materialidad=None)
        self.assertTrue(all(f["prioridad"] == T.SIN_PRIORIDAD for f in res["filas"]))
        self.assertEqual(len([a for a in res["avisos"] if a["codigo"] == "SIN_MATERIALIDAD"]), 1)
        ind = T.indicadores(res)
        self.assertEqual((ind["alta_sin_responsable"], ind["saldo_alta"]), (0, 0))

    def test_ventana_explicita_y_festivos_ajustados(self):
        res = self.construir(inicio=D(2027, 1, 4), cierre=D(2027, 2, 5))
        self.assertEqual(res["n_dias"], 24)
        self.assertEqual((self.fila(res, "11100501")["inicio"], self.fila(res, "11100501")["limite"]), (D(2027, 1, 6), D(2027, 1, 12)))
        self.assertEqual(self.construir(festivos_extra=[D(2027, 1, 5)])["n_dias"], 18)
        self.assertEqual(self.construir(quitar_festivos=[D(2027, 1, 11)])["n_dias"], 20)

    def test_semanas_fija_el_cierre_desde_el_inicio(self):
        res = self.construir(semanas=3)
        self.assertEqual((res["inicio"], res["cierre"], res["n_dias"]), (D(2027, 1, 4), D(2027, 1, 22), 14))  # el lunes 11/01 es festivo
        res = self.construir(semanas=3, inicio=D(2027, 1, 18))
        self.assertEqual((res["inicio"], res["cierre"], res["n_dias"]), (D(2027, 1, 18), D(2027, 2, 5), 15))
        self.assertEqual(self.construir(semanas=4)["cierre"], self.construir()["cierre"])

    def test_semanas_y_cierre_a_la_vez_se_rechazan(self):
        with self.assertRaisesRegex(ValueError, "cierre.*semanas"):
            self.construir(semanas=3, cierre=D(2027, 2, 5))
        for malo in (0, 13, 2.5, "3", True):
            with self.subTest(semanas=malo), self.assertRaisesRegex(ValueError, "entero de 1 a 12"):
                self.construir(semanas=malo)

    def test_ventana_corta_avisa(self):
        res = self.construir(inicio=D(2027, 1, 4), cierre=D(2027, 1, 12))
        self.assertEqual(res["n_dias"], 6)
        self.assertEqual(len([a for a in res["avisos"] if a["codigo"] == "VENTANA_CORTA"]), 1)
        self.assertFalse([a for a in self.construir()["avisos"] if a["codigo"] == "VENTANA_CORTA"])
        f = self.fila(res, "31050501")
        self.assertEqual(f["limite"], D(2027, 1, 12))     # el plazo 20 termina el día de cierre

    def test_ventanas_invalidas_se_rechazan(self):
        with self.assertRaisesRegex(ValueError, "posterior"):
            self.construir(inicio=D(2027, 1, 20), cierre=D(2027, 1, 20))
        with self.assertRaisesRegex(ValueError, "posterior"):
            self.construir(inicio=D(2027, 1, 20), cierre=D(2027, 1, 10))
        with self.assertRaisesRegex(ValueError, "días hábiles"):
            self.construir(inicio=D(2027, 1, 9), cierre=D(2027, 1, 10))
        with self.assertRaisesRegex(ValueError, "materialidad"):
            self.construir(materialidad=-1)

    def test_hoy_por_defecto_es_la_fecha_del_sistema(self):
        with mock.patch.object(T, "hoy_del_sistema", return_value=D(2027, 1, 7)):
            res = self.construir(hoy=None)
        self.assertEqual(res["hoy"], D(2027, 1, 7))
        self.assertEqual(res["d3"], D(2027, 1, 13))
        self.assertEqual(T.indicadores(res)["dias_restantes"], 16)    # del 07/01 al 29/01 incluidos

    def test_hoy_fuera_de_la_ventana(self):
        antes = T.indicadores(self.construir(hoy=D(2026, 12, 20)))
        self.assertEqual((antes["dias_restantes"], antes["vencidas"]), (19, 0))
        despues = T.indicadores(self.construir(hoy=D(2027, 2, 15)))
        self.assertEqual((despues["dias_restantes"], despues["vencidas"]), (0, 21))

    def test_el_resultado_no_trae_rayas_ni_marcadores_sin_reemplazar(self):
        res = self.construir()
        texto = json.dumps(T.datos_para_html(res), ensure_ascii=False)
        self.assertNotIn(RAYA, texto)


# ====================================================================== avance: lo que el equipo diligencia en el Excel se conserva
class TestAvance(Base):
    def primer_excel(self):
        return self.excel(self.construir())

    def diligenciar(self, ruta):
        editar_excel(ruta, {
            **{c: {"Responsable": "Ana"} for c in CONTADOR},
            "11100501": {"Estado": "Hecho", "Hecho el": D(2027, 1, 8)},
            "13050501": {"Estado": "En curso", "Nota": "Circularización enviada"},
            "28959501": {"Estado": "Hecho"},                                   # sin fecha: toma la de «hoy»
            "13990501": {"Fecha límite": D(2027, 1, 12)},                       # fecha editada a mano
        })

    def test_leer_avance_de_un_excel_sin_tocar(self):
        av = T.leer_avance(self.primer_excel())
        self.assertEqual((av["inicio"], av["cierre"]), (D(2027, 1, 4), D(2027, 1, 29)))
        self.assertEqual(len(av["filas"]), 21)
        self.assertTrue(all(v["estado"] == "Pendiente" and v["responsable"] == "" for v in av["filas"].values()))
        self.assertEqual(av["filas"]["11100501"]["limite"], D(2027, 1, 8))
        self.assertIn(D(2027, 1, 11), av["festivos"])

    def test_se_conservan_responsables_estados_notas_y_fechas_manuales(self):
        ruta = self.primer_excel()
        self.diligenciar(ruta)
        res = self.construir(avance=ruta)
        f = lambda c: self.fila(res, c)
        self.assertTrue(all(f(c)["responsable"] == "Ana" for c in CONTADOR))
        self.assertEqual((f("11100501")["estado"], f("11100501")["hecho_el"], f("11100501")["situacion"]), ("Hecho", D(2027, 1, 8), "Hecha"))
        self.assertEqual((f("13050501")["estado"], f("13050501")["nota"]), ("En curso", "Circularización enviada"))
        self.assertEqual((f("28959501")["estado"], f("28959501")["hecho_el"]), ("Hecho", HOY))
        self.assertTrue(f("13990501")["fecha_manual"])
        self.assertEqual((f("13990501")["inicio"], f("13990501")["limite"], f("13990501")["dias_habiles"]), (D(2027, 1, 8), D(2027, 1, 12), 2))
        self.assertEqual(f("13990501")["situacion"], "Vencida")
        self.assertFalse(f("11050501")["fecha_manual"])
        self.assertEqual([a["codigo"] for a in res["avisos"] if a["codigo"].startswith("HECHO")], ["HECHO_SIN_FECHA"])

    def test_indicadores_despues_de_diligenciar(self):
        ruta = self.primer_excel()
        self.diligenciar(ruta)
        res = self.construir(avance=ruta)
        ind = T.indicadores(res)
        self.assertEqual((ind["total"], ind["hechas"], ind["en_curso"], ind["pendientes"]), (21, 2, 1, 18))
        self.assertEqual((ind["vencidas"], ind["vencen_pronto"]), (12, 5))
        self.assertAlmostEqual(ind["avance"], 2 / 21)
        self.assertEqual(ind["alta_sin_responsable"], 6)          # las Alta sin responsable que no están hechas
        self.assertEqual(ind["saldo_alta"], 253_199_998)           # las Alta que no están hechas (sin los 20.000.000 de 11100501)
        self.assertEqual(T.sobrecarga(res)["Ana"], [D(2027, 1, d) for d in (7, 8, 12, 13, 18)])
        self.assertEqual(T.curva_s(res)["real"], [0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2])
        self.assertEqual(T.curva_s(res)["plan"], [0, 1, 1, 1, 6, 7, 13, 14, 14, 17, 17, 19, 19, 19, 19, 19, 19, 19, 21])

    def test_los_hechos_no_cuentan_como_carga(self):
        ruta = self.primer_excel()
        editar_excel(ruta, {"11100501": {"Estado": "Hecho"}, "13359501": {"Estado": "Hecho"}})    # dos tareas de plazo 5
        carga = T.carga_por_dia(self.construir(avance=ruta))
        self.assertEqual(carga[2:5], [3, 10, 14])         # los días 3, 4 y 5 tienen 2 tareas menos

    def test_cambio_de_cierre_recalcula_todo_menos_las_fechas_manuales(self):
        ruta = self.primer_excel()
        self.diligenciar(ruta)
        res = self.construir(avance=ruta, cierre=D(2027, 2, 5))
        self.assertEqual(res["n_dias"], 24)
        f = lambda c: self.fila(res, c)
        self.assertEqual((f("13990501")["inicio"], f("13990501")["limite"]), (D(2027, 1, 8), D(2027, 1, 12)))   # manual: no se mueve
        self.assertEqual((f("11959501")["inicio"], f("11959501")["limite"]), (D(2027, 1, 6), D(2027, 1, 12)))   # plazo 5 con 24 días
        self.assertEqual((f("13050501")["inicio"], f("13050501")["limite"]), (D(2027, 1, 12), D(2027, 1, 20)))  # plazo 10 con 24 días
        self.assertEqual(f("31050501")["limite"], D(2027, 2, 5))
        self.assertEqual(f("13050501")["estado"], "En curso")

    def test_sin_avance_no_se_toma_nada(self):
        ruta = self.primer_excel()
        self.diligenciar(ruta)
        res = self.construir()
        self.assertTrue(all(f["responsable"] == "" and f["estado"] == "Pendiente" for f in res["filas"]))

    def test_valores_invalidos_se_avisan_y_no_se_inventan(self):
        ruta = self.primer_excel()
        editar_excel(ruta, {
            "11050501": {"Estado": "Terminado"},
            "11100501": {"Fecha inicio": "no sé"},
            "11959501": {"Fecha inicio": D(2027, 1, 20), "Fecha límite": D(2027, 1, 12)},   # límite anterior al inicio
            "13050501": {"Fecha límite": D(2027, 2, 10)},                                    # fuera de la ventana: se conserva y se avisa
            "13200501": {"Fecha límite": D(2027, 1, 16)},                                    # sábado: se conserva y se avisa
            "13359501": {"Hecho el": D(2027, 1, 14)},                                        # con estado distinto de Hecho se borra
        })
        res = self.construir(avance=ruta)
        f = lambda c: self.fila(res, c)
        codigos = [a["codigo"] for a in res["avisos"]]
        self.assertEqual(f("11050501")["estado"], "Pendiente")
        self.assertIn("ESTADO_INVALIDO", codigos)
        self.assertEqual(f("11100501")["inicio"], D(2027, 1, 6))
        self.assertIn("FECHA_INVALIDA", codigos)
        self.assertEqual((f("11959501")["inicio"], f("11959501")["limite"], f("11959501")["fecha_manual"]), (D(2027, 1, 6), D(2027, 1, 8), False))
        self.assertIn("FECHA_LIMITE_ANTERIOR", codigos)
        self.assertEqual((f("13050501")["limite"], f("13050501")["fecha_manual"]), (D(2027, 2, 10), True))
        self.assertIn("FECHA_FUERA_DE_VENTANA", codigos)
        self.assertEqual(f("13200501")["limite"], D(2027, 1, 16))
        self.assertIn("FECHA_NO_HABIL", codigos)
        self.assertIsNone(f("13359501")["hecho_el"])
        self.assertTrue(f("13050501")["fuera_ventana"])
        self.assertFalse(f("11050501")["fuera_ventana"])

    def test_cuentas_que_ya_no_estan_en_el_balance_se_avisan(self):
        ruta = self.primer_excel()
        editar_excel(ruta, {"31050501": {"Responsable": "Beto"}})
        crear_balance(self.balance, filas_balance([c for c in CUENTAS if c[0] != "31050501"] +
                                                  [("31059501", "Capital suscrito", [("900000001", "ALFA SINTETICA", -20_000_000)])]))
        res = self.construir(avance=ruta)
        av = [a for a in res["avisos"] if a["codigo"] == "AVANCE_SIN_CUENTA"]
        self.assertEqual(len(av), 1)
        self.assertIn("31050501", av[0]["mensaje"])

    def test_archivo_que_no_es_un_tablero_se_rechaza(self):
        otro = self.tmp / "otro.xlsx"
        wb = openpyxl.Workbook()
        wb.active["A1"] = "cualquier cosa"
        wb.save(otro)
        with self.assertRaisesRegex(ValueError, "Tablero"):
            T.leer_avance(otro)
        with self.assertRaisesRegex(ValueError, "avance"):
            T.leer_avance(self.tmp / "no_existe.xlsx")

    def test_limpio_quita_lo_que_el_verificador_rechaza(self):
        self.assertEqual(T.limpio("a\x07b"), "ab")
        self.assertEqual(T.limpio("x " + RAYA + " y"), "x - y")
        self.assertEqual(T.limpio("[ABC] [POR VERIFICAR] [Ab]"), "(ABC) [POR VERIFICAR] [Ab]")
        self.assertEqual(T.limpio("{ABC} {a}"), "(ABC) {a}")
        self.assertEqual(T.limpio("  hola  "), "  hola  ")
        self.assertEqual(T.limpio(5), 5)
        self.assertIsNone(T.limpio(None))

    def test_el_texto_que_escribe_el_equipo_se_deja_limpio_para_el_verificador(self):
        ruta = self.primer_excel()
        editar_excel(ruta, {"11050501": {"Responsable": "  Ana " + RAYA + " Pérez  ", "Nota": "Revisar [ABC] con el banco"}})
        res = self.construir(avance=ruta)
        f = self.fila(res, "11050501")
        self.assertEqual(f["responsable"], "Ana - Pérez")
        self.assertEqual(f["nota"], "Revisar (ABC) con el banco")
        nuevo = self.excel(res, "Nuevo.xlsx")
        self.assertEqual(V.verificar(nuevo, modulo="M8")["errores"], [])


# ====================================================================== Excel
class TestExcel(Base):
    def setUp(self):
        super().setUp()
        self.res = self.construir()
        self.ruta = self.excel(self.res)
        self.wb = openpyxl.load_workbook(self.ruta)

    def test_hojas_y_titulo(self):
        self.assertEqual(self.wb.sheetnames, ["Tareas", "Cronograma", "Resumen"])
        ws = self.wb["Tareas"]
        self.assertIn("TABLERO", ws["A1"].value)
        self.assertIn("ALFA SINTETICA S.A.S.", ws["A2"].value)
        self.assertIn("900000001-2", ws["A2"].value)
        a3 = ws["A3"].value
        for trozo in ("Corte 31/12/2026", "Ventana 04/01/2027 a 29/01/2027 (19 días hábiles)", "Materialidad $ 5.000.000", "Hoy 15/01/2027",
                      "Generado 15/01/2027 09:30"):
            self.assertIn(trozo, a3)
        self.assertIn("La IA propone", ws["A4"].value)
        self.assertIn("Responsable", ws["A5"].value)        # leyenda: qué columnas se diligencian

    def test_tareas_tiene_las_17_columnas_en_el_orden_del_curso(self):
        ws = self.wb["Tareas"]
        self.assertEqual([ws.cell(6, j).value for j in range(1, 18)], COLUMNAS)
        self.assertIsNone(ws.cell(6, 18).value)
        self.assertEqual(ws.max_row, 6 + 21)
        self.assertEqual(ws.freeze_panes, "A7")
        self.assertEqual(ws.auto_filter.ref, "A6:Q27")

    def test_filas_de_tareas(self):
        ws = self.wb["Tareas"]
        col = {ws.cell(6, j).value: j for j in range(1, 18)}
        fila = {str(ws.cell(i, 3).value): i for i in range(7, 28)}
        self.assertEqual(list(fila), ORDEN)
        i = fila["11100501"]
        self.assertEqual(ws.cell(i, col["Grupo"]).value, "11")
        self.assertEqual(ws.cell(i, col["Nombre del grupo"]).value, "Disponible")
        self.assertEqual(ws.cell(i, col["Saldo"]).value, 20_000_000)
        self.assertEqual(ws.cell(i, col["Prioridad"]).value, "Alta")
        self.assertEqual(ws.cell(i, col["Agente"]).value, "BANCOS")
        self.assertEqual(ws.cell(i, col["Cargo sugerido"]).value, "Tesorero")
        self.assertIn("Conciliar con el extracto bancario", ws.cell(i, col["Tarea"]).value)
        self.assertEqual(ws.cell(i, col["Fecha inicio"]).value, dt.datetime(2027, 1, 6))
        self.assertEqual(ws.cell(i, col["Fecha límite"]).value, dt.datetime(2027, 1, 8))
        self.assertEqual(ws.cell(i, col["Fecha inicio"]).number_format, "dd/mm/yyyy")
        self.assertEqual(ws.cell(i, col["Estado"]).value, "Pendiente")
        self.assertIn(ws.cell(i, col["Responsable"]).value, (None, ""))
        self.assertEqual(ws.cell(fila["13050501"], col["Agente"]).value, "P5 · P4")
        self.assertEqual(ws.cell(fila["11050501"], col["Agente"]).value, T.SIN_AGENTE)
        self.assertEqual(ws.cell(fila["13990501"], col["Saldo"]).value, -1_000_000)
        self.assertEqual(ws.cell(fila["41"], col["Nombre de la cuenta"]).value, "Ingresos operacionales (2 cuentas)")

    def test_dias_habiles_y_situacion_son_formulas_que_siguen_las_fechas_y_el_estado(self):
        ws = self.wb["Tareas"]
        self.assertTrue(ws["M7"].value.startswith("=NETWORKDAYS(K7,L7,"))
        self.assertTrue(ws["O7"].value.startswith("="))
        self.assertIn('"Hecho"', ws["O7"].value)
        self.assertIn("N7", ws["O7"].value)
        self.assertIn("L7", ws["O7"].value)
        for i in range(7, 28):
            self.assertTrue(str(ws.cell(i, 13).value).startswith("=NETWORKDAYS("), i)
            self.assertTrue(str(ws.cell(i, 15).value).startswith("=IF("), i)

    def test_columnas_que_se_diligencian_van_en_amarillo_y_estado_tiene_lista(self):
        ws = self.wb["Tareas"]
        for nombre in ("Responsable", "Fecha inicio", "Fecha límite", "Estado", "Hecho el", "Nota"):
            j = COLUMNAS.index(nombre) + 1
            self.assertEqual(ws.cell(7, j).fill.fgColor.rgb[-6:], "FFF2CC", nombre)
            self.assertEqual(ws.cell(27, j).fill.fgColor.rgb[-6:], "FFF2CC", nombre)
        self.assertNotEqual(ws.cell(7, COLUMNAS.index("Tarea") + 1).fill.fgColor.rgb[-6:], "FFF2CC")
        dv = ws.data_validations.dataValidation
        self.assertEqual(len(dv), 1)
        self.assertEqual(dv[0].type, "list")
        self.assertEqual(dv[0].formula1, '"Pendiente,En curso,Hecho"')
        self.assertEqual(str(dv[0].sqref), "N7:N27")

    def test_fechas_fuera_de_la_ventana_van_en_ambar(self):
        ruta = self.excel(self.construir(), "Base.xlsx")
        editar_excel(ruta, {"13050501": {"Fecha límite": D(2027, 2, 10)}})
        res = self.construir(avance=ruta)
        nuevo = self.excel(res, "Nuevo.xlsx")
        ws = openpyxl.load_workbook(nuevo)["Tareas"]
        fila = {str(ws.cell(i, 3).value): i for i in range(7, 28)}
        self.assertEqual(ws.cell(fila["13050501"], 12).fill.fgColor.rgb[-6:], "FFC000")
        self.assertNotEqual(ws.cell(fila["13050501"], 11).fill.fgColor.rgb[-6:], "FFC000")
        self.assertNotEqual(ws.cell(fila["11050501"], 12).fill.fgColor.rgb[-6:], "FFC000")

    def test_cronograma_una_columna_por_dia_habil_con_barras_por_situacion(self):
        ws = self.wb["Cronograma"]
        self.assertEqual([ws.cell(6, j).value for j in range(1, 6)], ["Cuenta", "Tarea", "Responsable", "Inicio", "Límite"])
        self.assertEqual(ws.max_column, 5 + 19)
        self.assertTrue(ws.cell(6, 6).value.startswith("04/01"))
        self.assertTrue(ws.cell(6, 24).value.startswith("29/01"))
        self.assertIn("Cierre", ws.cell(6, 24).value)
        self.assertNotIn("Cierre", ws.cell(6, 23).value)
        self.assertEqual(ws.cell(6, 5 + 9).fill.fgColor.rgb[-6:], "FFC000")      # columna de «hoy» (15/01 es el día 9)
        self.assertNotEqual(ws.cell(6, 5 + 8).fill.fgColor.rgb[-6:], "FFC000")
        self.assertEqual(ws.freeze_panes, "F7")
        fila = {str(ws.cell(i, 1).value): i for i in range(7, 28)}
        colores = lambda c: [ws.cell(fila[c], j).fill.fgColor.rgb[-6:] for j in range(6, 25) if ws.cell(fila[c], j).fill.fill_type == "solid"]
        self.assertEqual(colores("11100501"), ["FF7C80"] * 3)         # 06/01 al 08/01, vencida
        self.assertEqual(colores("31050501"), ["D9D9D9"] * 10)        # 18/01 al 29/01, pendiente al día
        self.assertEqual(ws.cell(fila["31050501"], 24).fill.fill_type, "solid")   # termina en la columna «Cierre»
        self.assertEqual(ws.cell(fila["11100501"], 6 + 2).value, "A")              # inicial de la prioridad dentro de la barra
        self.assertEqual(ws.cell(fila["11959501"], 6 + 2).value, "B")
        self.assertEqual(ws.cell(fila["13200501"], 6 + 4).value, "M")
        self.assertIsNone(ws.cell(fila["11100501"], 6).value)                      # fuera de la barra no hay nada

    def test_cronograma_usa_el_color_de_hecha_y_en_curso(self):
        ruta = self.excel(self.construir(), "Base.xlsx")
        editar_excel(ruta, {"11100501": {"Estado": "Hecho"}, "13050501": {"Estado": "En curso"}, "31050501": {"Estado": "En curso"}})
        res = self.construir(avance=ruta)
        ws = openpyxl.load_workbook(self.excel(res, "Nuevo.xlsx"))["Cronograma"]
        fila = {str(ws.cell(i, 1).value): i for i in range(7, 28)}
        color = lambda c, j: ws.cell(fila[c], j).fill.fgColor.rgb[-6:]
        self.assertEqual(color("11100501", 8), "A9D08E")
        self.assertEqual(color("13050501", 5 + 5), "9DC3E6")       # límite 18/01, aún no vencida
        self.assertEqual(color("31050501", 5 + 10), "9DC3E6")

    def test_cronograma_muestra_el_cargo_sugerido_si_no_hay_responsable(self):
        ws = self.wb["Cronograma"]
        fila = {str(ws.cell(i, 1).value): i for i in range(7, 28)}
        self.assertEqual(ws.cell(fila["11100501"], 3).value, "Tesorero")
        self.assertEqual(ws.cell(fila["11100501"], 3).font.color.rgb[-6:], "808080")
        res = self.construir(avance=self.diligentado())
        ws2 = openpyxl.load_workbook(self.excel(res, "Nuevo.xlsx"))["Cronograma"]
        fila2 = {str(ws2.cell(i, 1).value): i for i in range(7, 28)}
        self.assertEqual(ws2.cell(fila2["31050501"], 3).value, "Ana")

    def diligentado(self):
        ruta = self.excel(self.construir(), "Base.xlsx")
        editar_excel(ruta, {c: {"Responsable": "Ana"} for c in CONTADOR})
        return ruta

    def buscar(self, ws, texto, columna=1):
        for i in range(1, ws.max_row + 1):
            if ws.cell(i, columna).value == texto:
                return i
        self.fail(f"No encontré «{texto}» en la hoja {ws.title}")

    def test_resumen_trae_los_parametros_y_los_festivos_usados(self):
        ws = self.wb["Resumen"]
        i = self.buscar(ws, "Hoy")
        self.assertEqual(ws.cell(i, 2).value, dt.datetime(2027, 1, 15))
        self.assertEqual(ws.cell(self.buscar(ws, "Corte"), 2).value, dt.datetime(2026, 12, 31))
        self.assertEqual(ws.cell(self.buscar(ws, "Inicio del cierre"), 2).value, dt.datetime(2027, 1, 4))
        self.assertEqual(ws.cell(self.buscar(ws, "Fecha de cierre"), 2).value, dt.datetime(2027, 1, 29))
        self.assertEqual(ws.cell(self.buscar(ws, "Materialidad"), 2).value, 5_000_000)
        self.assertTrue(str(ws.cell(self.buscar(ws, "Tercer día hábil después de hoy"), 2).value).startswith("=WORKDAY("))
        self.assertTrue(str(ws.cell(self.buscar(ws, "Días hábiles de la ventana"), 2).value).startswith("=NETWORKDAYS("))
        self.assertEqual(ws.cell(i, 2).fill.fgColor.rgb[-6:], "FFF2CC")          # «Hoy» se puede cambiar
        self.assertEqual(ws.cell(self.buscar(ws, "Control de cuadre del balance"), 2).value, "El balance cuadra")
        festivos = [ws.cell(r, 10).value for r in range(7, ws.max_row + 1) if isinstance(ws.cell(r, 10).value, dt.datetime)]
        self.assertEqual([f.date() for f in festivos], sorted(T.festivos(2027)))
        self.assertEqual(ws.cell(self.buscar(ws, "Festivos considerados", 10) + 1, 11).value, "Festivo")

    def test_resumen_con_contadores_en_formulas(self):
        ws = self.wb["Resumen"]
        i = self.buscar(ws, "Tareas por situación")
        self.assertEqual([ws.cell(i + 1, j).value for j in (1, 2)], ["Situación", "Tareas"])
        self.assertEqual([ws.cell(i + k, 1).value for k in range(2, 7)], ["Vencida", "Vence pronto", "Al día", "Hecha", "Total"])
        self.assertTrue(ws.cell(i + 2, 2).value.startswith("=COUNTIFS(Tareas!$O$7:$O$27,"))
        j = self.buscar(ws, "Tareas por prioridad")
        self.assertEqual([ws.cell(j + k, 1).value for k in range(2, 8)], ["Alta", "Media", "Baja", T.SIN_PRIORIDAD, "Total", None])
        k = self.buscar(ws, "Tareas por responsable")
        self.assertEqual([ws.cell(k + 1, c).value for c in range(1, 8)], ["Responsable", "Tareas", "Pendientes", "En curso", "Hechas", "Vencidas", "% avance"])
        self.assertEqual(ws.cell(k + 2, 1).value, "(sin responsable)")
        self.assertIn('Tareas!$J$7:$J$27,""', ws.cell(k + 2, 2).value)
        self.assertIn('Tareas!$N$7:$N$27,"Pendiente"', ws.cell(k + 2, 3).value)
        c = self.buscar(ws, "Tareas por cargo sugerido")
        cargos = [ws.cell(c + 2 + n, 1).value for n in range(8)]
        self.assertEqual(sorted(cargos), sorted({e[3] for e in ESPERADO.values()}))
        self.assertEqual(ws.cell(c + 10, 1).value, "Total")

    def test_resumen_por_responsable_lista_a_quienes_ya_tienen_tareas(self):
        res = self.construir(avance=self.diligentado())
        ws = openpyxl.load_workbook(self.excel(res, "Nuevo.xlsx"))["Resumen"]
        k = self.buscar(ws, "Tareas por responsable")
        self.assertEqual([ws.cell(k + n, 1).value for n in (2, 3, 4)], ["Ana", "(sin responsable)", "Total"])
        self.assertEqual(ws.cell(k + 2, 2).value, f'=COUNTIFS(Tareas!$J$7:$J$27,$A{k + 2})')

    def test_controles_del_resumen_y_avisos(self):
        ws = self.wb["Resumen"]
        i = self.buscar(ws, "Controles")
        self.assertEqual([ws.cell(i + 1, j).value for j in range(1, 6)], ["Control", "Esperado", "Obtenido", "Diferencia", "Estado"])
        controles = [ws.cell(i + 2 + n, 1).value for n in range(5)]
        self.assertTrue(any("responsable" in c for c in controles))
        self.assertTrue(any("balance" in c for c in controles))
        self.assertTrue(str(ws.cell(i + 2, 5).value).startswith("=IF("))
        crear_balance(self.balance, filas_balance())
        j = self.buscar(openpyxl.load_workbook(self.excel(self.construir(materialidad=None), "Sin.xlsx"))["Resumen"], "Avisos del armado")
        self.assertGreater(j, 0)

    def test_el_verificador_aprueba_el_excel(self):
        inf = V.verificar(self.ruta, modulo="M8")
        self.assertEqual(inf["errores"], [])

    def test_una_diferencia_de_999_millones_en_el_texto_no_se_confunde_con_un_nit_del_curso(self):
        crear_balance(self.balance, filas_balance(descuadre=999_500_000))
        res = self.construir()
        self.assertFalse(res["control"]["cuadra"])
        ruta = self.excel(res, "Descuadrado.xlsx")
        ws = openpyxl.load_workbook(ruta)["Resumen"]
        textos = [c.value for fila in ws.iter_rows() for c in fila if isinstance(c.value, str)]
        self.assertTrue(any("$ 999.500.000" in x for x in textos))
        self.assertEqual(V.verificar(ruta, modulo="M8")["errores"], [])

    def test_ruta_de_salida_invalida(self):
        with self.assertRaisesRegex(ValueError, "carpeta"):
            T.escribir_excel(self.res, self.tmp)
        with self.assertRaisesRegex(ValueError, r"\.xlsx"):
            T.escribir_excel(self.res, self.tmp / "tablero.csv")

    def test_si_no_cumple_las_reglas_no_pisa_el_archivo_anterior(self):
        previo = self.tmp / "previo.xlsx"
        previo.write_bytes(b"contenido anterior")
        malo = dict(self.res, empresa=dict(EMPRESA, razon_social="Logística Caribe S.A.S."))    # dato de las empresas del curso
        with mock.patch.object(V, "recalcular_xlsx", **SIN_LO):
            with self.assertRaises(ValueError):
                T.escribir_excel(malo, previo)
        self.assertEqual(previo.read_bytes(), b"contenido anterior")


@unittest.skipUnless(SOFFICE, "LibreOffice no está instalado")
class TestExcelRecalculado(Base):
    """Con LibreOffice se comprueba que las fórmulas calculan lo mismo que el cálculo en Python."""

    @classmethod
    def setUpClass(cls):
        cls.tmp_cls = Path(tempfile.mkdtemp(prefix="tablero_lo_"))
        balance = cls.tmp_cls / "Balance.xlsx"
        crear_balance(balance, filas_balance())
        cls.res = T.construir(balance, EMPRESA, corte=CORTE, materialidad=MATERIALIDAD, hoy=HOY, ahora=AHORA)
        cls.ruta = cls.tmp_cls / "Tablero.xlsx"
        T.escribir_excel(cls.res, cls.ruta)
        cls.vals = openpyxl.load_workbook(cls.ruta, data_only=True)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp_cls, ignore_errors=True)

    def setUp(self):  # no usa el balance de la clase base
        pass

    def buscar(self, ws, texto):
        for i in range(1, ws.max_row + 1):
            if ws.cell(i, 1).value == texto:
                return i
        self.fail(texto)

    def test_la_situacion_de_cada_fila_coincide_con_la_de_python(self):
        ws = self.vals["Tareas"]
        for i, f in enumerate(self.res["filas"], 7):
            self.assertEqual(ws.cell(i, 3).value, f["cuenta"])
            self.assertEqual(ws.cell(i, 15).value, f["situacion"], f["cuenta"])
            self.assertEqual(ws.cell(i, 13).value, f["dias_habiles"], f["cuenta"])

    def test_parametros_calculados(self):
        ws = self.vals["Resumen"]
        self.assertEqual(ws.cell(self.buscar(ws, "Tercer día hábil después de hoy"), 2).value, dt.datetime(2027, 1, 20))
        self.assertEqual(ws.cell(self.buscar(ws, "Días hábiles de la ventana"), 2).value, 19)
        self.assertEqual(ws.cell(self.buscar(ws, "Días hábiles restantes"), 2).value, 11)

    def test_contadores_del_resumen(self):
        ws = self.vals["Resumen"]
        i = self.buscar(ws, "Tareas por situación")
        self.assertEqual([ws.cell(i + k, 2).value for k in range(2, 7)], [13, 6, 2, 0, 21])
        j = self.buscar(ws, "Tareas por prioridad")
        self.assertEqual([ws.cell(j + k, 2).value for k in range(2, 7)], [12, 7, 2, 0, 21])
        k = self.buscar(ws, "Tareas por responsable")
        self.assertEqual([ws.cell(k + 2, c).value for c in range(1, 8)], ["(sin responsable)", 21, 21, 0, 0, 13, 0])
        c = self.buscar(ws, "Tareas por cargo sugerido")
        por_cargo = {ws.cell(c + 2 + n, 1).value: ws.cell(c + 2 + n, 2).value for n in range(8)}
        self.assertEqual(por_cargo, {"Contador general": 10, "Tesorero": 4, "Jefe de cartera": 2, "Coordinador de nómina": 1,
                                     "Jefe de bodega e inventarios": 1, "Jefe de compras": 1, "Analista de impuestos": 1, "Jefe de costos": 1})
        self.assertEqual(ws.cell(c + 10, 2).value, 21)

    def test_controles_en_ok_y_sin_errores_de_formula(self):
        ws = self.vals["Resumen"]
        i = self.buscar(ws, "Controles")
        estados = [ws.cell(i + 2 + n, 5).value for n in range(5)]
        self.assertEqual(estados, ["OK"] * 5)
        for hoja in self.vals:
            for fila in hoja.iter_rows():
                for celda in fila:
                    self.assertNotIn(celda.value, V.ERRORES_FORMULA, f"{hoja.title}!{celda.coordinate}")

    def test_cambios_del_equipo_se_reflejan_al_recalcular(self):
        copia = self.tmp_cls / "Editado.xlsx"
        shutil.copy(self.ruta, copia)
        editar_excel(copia, {"11050501": {"Estado": "Hecho"}, "11100501": {"Responsable": "Ana", "Estado": "En curso"}})
        ok, msg = V.recalcular_xlsx(copia)
        self.assertTrue(ok, msg)
        ws = openpyxl.load_workbook(copia, data_only=True)["Resumen"]
        i = self.buscar(ws, "Tareas por situación")
        self.assertEqual([ws.cell(i + k, 2).value for k in range(2, 7)], [12, 6, 2, 1, 21])      # una vencida pasó a hecha
        k = self.buscar(ws, "Tareas por responsable")
        self.assertEqual([ws.cell(k + 2, c).value for c in range(1, 8)], ["(sin responsable)", 20, 19, 0, 1, 11, 0.05])
        # «Ana» es un nombre nuevo que la tabla no lista: el control lo delata
        c = self.buscar(ws, "Controles")
        self.assertEqual([ws.cell(c + 2 + n, 5).value for n in range(5)], ["REVISAR", "OK", "OK", "OK", "OK"])
        self.assertEqual(openpyxl.load_workbook(copia, data_only=True)["Tareas"]["O7"].value, "Hecha")


# ====================================================================== dashboard HTML
def bloque(html, id_):
    m = re.search(r'<script id="%s"[^>]*>(.*?)</script>' % id_, html, re.S)
    assert m, id_
    return m.group(1)


class TestHtml(Base):
    def setUp(self):
        super().setUp()
        self.res = self.construir()
        self.ruta = self.tmp / "Dashboard.html"
        T.escribir_html(self.res, self.ruta)
        self.html = self.ruta.read_text(encoding="utf-8")

    def datos(self):
        return json.loads(bloque(self.html, "datos").replace("<\\/", "</"))

    def test_es_un_solo_archivo_que_funciona_sin_internet(self):
        self.assertTrue(self.html.startswith("<!DOCTYPE html>"))
        for prohibido in ("http", "<link", "<img", "@import", "url(", "src="):
            self.assertNotIn(prohibido, self.html, prohibido)
        self.assertIn("<style>", self.html)
        self.assertEqual(len(re.findall(r"<script", self.html)), 3)

    def test_los_datos_van_dentro_del_archivo_como_json(self):
        d = self.datos()
        self.assertEqual(d["empresa"]["razon_social"], "ALFA SINTETICA S.A.S.")
        self.assertEqual(d["empresa"]["nit"], "900000001-2")
        self.assertEqual((d["corte"], d["inicio"], d["cierre"], d["hoy"], d["d3"]), ("2026-12-31", "2027-01-04", "2027-01-29", "2027-01-15", "2027-01-20"))
        self.assertEqual(d["materialidad"], MATERIALIDAD)
        self.assertEqual(d["dias"], [x.isoformat() for x in DIAS])
        self.assertEqual([f["cuenta"] for f in d["filas"]], ORDEN)
        f = next(f for f in d["filas"] if f["cuenta"] == "11100501")
        self.assertEqual((f["inicio"], f["limite"], f["dias_habiles"], f["prioridad"], f["agentes"], f["cargo"], f["saldo"]),
                         ("2027-01-06", "2027-01-08", 3, "Alta", ["BANCOS"], "Tesorero", 20_000_000))
        self.assertEqual(d["control"], {"cuadra": True, "diferencia": 0})
        self.assertEqual(d["generado"], "2027-01-15 09:30")
        self.assertEqual(len(d["festivos"]), 18)

    def test_encabezado_de_foto_de_solo_lectura(self):
        self.assertIn("Foto del 15/01/2027 09:30", self.html)
        self.assertIn("Hoy 15/01/2027", self.html)

    def test_estan_las_seis_subpestanas(self):
        for tab in ("resumen", "cronograma", "responsables", "cuentas", "riesgos", "gantt"):
            self.assertIn(f'data-tab="{tab}"', self.html)
            self.assertIn(f'id="panel-{tab}"', self.html)

    def test_el_texto_incrustado_no_puede_cerrar_el_script(self):
        res = dict(self.res)
        res["filas"] = [dict(f) for f in res["filas"]]
        res["filas"][0]["nota"] = "</script><b>x</b> <!-- y -->"
        res["filas"][0]["responsable"] = "Ana & <Beto>"
        ruta = self.tmp / "Escape.html"
        T.escribir_html(res, ruta)
        html = ruta.read_text(encoding="utf-8")
        self.assertEqual(len(re.findall(r"</script>", html)), 3)
        self.assertNotIn("<!--", bloque(html, "datos"))
        d = json.loads(bloque(html, "datos").replace("<\\/", "</"))
        self.assertEqual(d["filas"][0]["nota"], "</script><b>x</b> <!-- y -->")
        self.assertEqual(d["filas"][0]["responsable"], "Ana & <Beto>")

    def test_el_verificador_aprueba_el_html(self):
        self.assertEqual(V.verificar(self.ruta, modulo="M8")["errores"], [])

    def test_un_saldo_de_999_millones_en_los_datos_no_se_confunde_con_un_nit_del_curso(self):
        crear_balance(self.balance, filas_balance(descuadre=999_500_000))
        res = self.construir()
        ruta = self.tmp / "Grande999.html"
        T.escribir_html(res, ruta)
        self.assertIn("999500000", ruta.read_text(encoding="utf-8"))
        self.assertEqual(V.verificar(ruta, modulo="M8")["errores"], [])

    def test_pesa_menos_de_un_megabyte_con_200_tareas(self):
        cuentas = ([(f"1105{i:04d}", f"Cuenta de caja número {i}", [("900000001", "ALFA SINTETICA", 1_000 + i)]) for i in range(100)] +
                   [(f"2205{i:04d}", f"Proveedor número {i}", [("900000001", "ALFA SINTETICA", -(1_000 + i))]) for i in range(100)])
        crear_balance(self.balance, filas_balance(cuentas))
        res = self.construir()
        self.assertEqual(len(res["filas"]), 200)
        ruta = self.tmp / "Grande.html"
        T.escribir_html(res, ruta)
        self.assertLess(ruta.stat().st_size, 1_000_000)

    def test_ruta_de_salida_invalida(self):
        with self.assertRaisesRegex(ValueError, "carpeta"):
            T.escribir_html(self.res, self.tmp)
        with self.assertRaisesRegex(ValueError, r"\.html"):
            T.escribir_html(self.res, self.tmp / "tablero.txt")

    # ---- el núcleo de cálculo del navegador debe dar lo mismo que Python
    @unittest.skipUnless(NODE, "Node no está instalado")
    def test_el_nucleo_de_javascript_calcula_lo_mismo_que_python(self):
        for avance in (None, "diligenciado"):
            res = self.res
            if avance:
                ruta = self.excel(self.res, "Base.xlsx")
                editar_excel(ruta, {**{c: {"Responsable": "Ana"} for c in CONTADOR}, "11100501": {"Estado": "Hecho", "Hecho el": D(2027, 1, 8)},
                                    "13050501": {"Estado": "En curso"}, "13990501": {"Fecha límite": D(2027, 1, 12)}})
                res = self.construir(avance=ruta)
            html = self.tmp / "p.html"
            T.escribir_html(res, html)
            texto = html.read_text(encoding="utf-8")
            programa = ("const vm = require('vm'); const ctx = {}; vm.createContext(ctx);\n"
                        "vm.runInContext('var DATOS = ' + %s + ';', ctx);\n"
                        "vm.runInContext(%s, ctx);\n"
                        "console.log(JSON.stringify(vm.runInContext('({ind: Nucleo.indicadores(DATOS, DATOS.filas), carga: Nucleo.cargaPorDia(DATOS, DATOS.filas),"
                        " curva: Nucleo.curvaS(DATOS, DATOS.filas), sobre: Nucleo.sobrecarga(DATOS, DATOS.filas, 5)})', ctx)));\n"
                        % (json.dumps(bloque(texto, "datos").replace("<\\/", "</")), json.dumps(bloque(texto, "nucleo"))))
            r = subprocess.run([NODE, "-e", programa], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=60)
            self.assertEqual(r.returncode, 0, r.stderr)
            js = json.loads(r.stdout)
            py = T.indicadores(res)
            for k, v in py.items():
                self.assertAlmostEqual(js["ind"][k], v, places=6, msg=f"{avance} {k}")
            self.assertEqual(js["carga"], T.carga_por_dia(res))
            curva = T.curva_s(res)
            self.assertEqual((js["curva"]["plan"], js["curva"]["real"]), (curva["plan"], curva["real"]))
            esperado = {k: [d.isoformat() for d in v] for k, v in T.sobrecarga(res).items()}
            self.assertEqual(js["sobre"], esperado)

    # ---- en un navegador de verdad
    @unittest.skipUnless(CHROME, "Chrome no está instalado")
    def test_en_chrome_carga_sin_errores_y_muestra_las_cifras(self):
        r = subprocess.run([CHROME, "--headless=new", "--no-sandbox", "--disable-gpu", "--enable-logging=stderr", "--v=0", "--dump-dom",
                            f"file://{self.ruta}"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120)
        errores = [l for l in r.stderr.splitlines() if "CONSOLE" in l and ("Uncaught" in l or "Error" in l)]
        self.assertEqual(errores, [])
        dom = r.stdout
        kpi = lambda k: re.search(r'data-kpi="%s"[^>]*>.*?<b>([^<]*)</b>' % k, dom, re.S).group(1).strip()
        self.assertEqual(kpi("avance"), "0 %")
        self.assertEqual(kpi("hechas"), "0/21")
        self.assertEqual(kpi("vencidas"), "13")
        self.assertEqual(kpi("vencen"), "6")
        self.assertEqual(kpi("alta_sin_responsable"), "12")
        self.assertEqual(kpi("dias_restantes"), "11")
        self.assertEqual(kpi("saldo_alta"), "$ 273.199.998")
        self.assertIn("Foto del 15/01/2027 09:30", dom)
        for ind, valor in (("total", "21"), ("hechas", "0"), ("en_curso", "0"), ("pendientes", "21"), ("vencidas", "13")):
            self.assertEqual(re.search(r'data-ind="%s"[^>]*>.*?<b>([^<]*)</b>' % ind, dom, re.S).group(1).strip(), valor, ind)
        for tab in ("resumen", "cronograma", "responsables", "cuentas", "riesgos", "gantt"):
            self.assertIn(f'id="panel-{tab}"', dom)

    @unittest.skipUnless(CHROME and PLAYWRIGHT, "falta Chrome o Playwright")
    def test_en_chrome_el_drilldown_filtra_todos_los_paneles(self):
        npm_raiz = PLAYWRIGHT
        corredor = self.tmp / "corredor.js"
        corredor.write_text(r"""
const { chromium } = require('playwright');
(async () => {
  const b = await chromium.launch({ executablePath: process.argv[3], args: ['--no-sandbox'] });
  const p = await b.newPage({ viewport: { width: 1500, height: 950 } });
  const errores = [];
  p.on('pageerror', e => errores.push(String(e)));
  p.on('console', m => { if (m.type() === 'error') errores.push(m.text()); });
  await p.goto('file://' + process.argv[2]);
  const kpi = async k => (await p.textContent('[data-kpi="' + k + '"] b')).trim();
  const s = {};
  s.inicial = { hechas: await kpi('hechas'), vencidas: await kpi('vencidas') };
  await p.click('[data-tab="responsables"]');
  await p.click('tr[data-dim="responsable"][data-val="Contador general (sugerido)"]');
  s.filtrado = { hechas: await kpi('hechas'), vencidas: await kpi('vencidas'), ruta: (await p.textContent('#ruta')).trim() };
  s.chips = await p.locator('.chip').count();
  s.filas_responsables = await p.locator('#panel-responsables tbody tr').count();
  await p.click('#limpiar');
  s.limpio = { hechas: await kpi('hechas'), chips: await p.locator('.chip').count() };
  await p.selectOption('#f-estado', 'Hecho');
  s.sin_datos = { hechas: await kpi('hechas'), texto: await p.innerText('#panel-resumen') };
  await p.click('#limpiar');
  await p.selectOption('#f-prioridad', 'Alta');
  s.alta = { hechas: await kpi('hechas'), vencidas: await kpi('vencidas') };
  await p.click('#limpiar');
  for (const t of ['resumen', 'cronograma', 'responsables', 'cuentas', 'riesgos', 'gantt']) {
    await p.click('[data-tab="' + t + '"]');
    s['tab_' + t] = (await p.innerText('#panel-' + t)).length;
  }
  await p.click('[data-tab="gantt"]');
  s.columnas_gantt = await p.locator('#panel-gantt th.dia').count();
  s.errores = errores;
  console.log(JSON.stringify(s));
  await b.close();
})();
""", encoding="utf-8")
        r = subprocess.run([NODE, str(corredor), str(self.ruta), CHROME], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=180,
                           env=dict(os.environ, NODE_PATH=npm_raiz))
        self.assertEqual(r.returncode, 0, r.stderr[-800:])
        s = json.loads(r.stdout.strip().splitlines()[-1])
        self.assertEqual(s["errores"], [])
        self.assertEqual(s["inicial"], {"hechas": "0/21", "vencidas": "13"})
        self.assertEqual(s["filtrado"]["hechas"], "0/10")
        self.assertEqual(s["filtrado"]["vencidas"], "5")
        self.assertIn("Contador general (sugerido)", s["filtrado"]["ruta"])
        self.assertEqual(s["chips"], 1)
        self.assertEqual(s["filas_responsables"], 1)
        self.assertEqual(s["limpio"], {"hechas": "0/21", "chips": 0})
        self.assertEqual(s["sin_datos"]["hechas"], "0/0")
        self.assertIn("Sin datos con estos filtros", s["sin_datos"]["texto"])
        self.assertEqual(s["alta"], {"hechas": "0/12", "vencidas": "7"})
        for t in ("resumen", "cronograma", "responsables", "cuentas", "riesgos", "gantt"):
            self.assertGreater(s["tab_" + t], 50, t)
        self.assertEqual(s["columnas_gantt"], 19)


# ====================================================================== línea de comandos
class TestCli(Base):
    def setUp(self):
        super().setUp()
        self.salidas = self.tmp / "_Cierre_Salidas"
        self.carpeta = self.salidas / "900000001_alfa-sintetica"
        self.carpeta.mkdir(parents=True)
        mods = {}
        for m in P.cargar_registro()["modulos"]:
            if m["id"] != "REC":
                mods[m["id"]] = {"insumos": "LISTO", "estado": "PENDIENTE", "faltan_requeridos": [], "faltan_minimos": [], "entregables": [], "hallazgos": 0, "notas": ""}
        (self.carpeta / "estado.json").write_text(json.dumps({"empresa": {"id": "900000001", "nit": "900000001", "dv": "2", "razon_social": EMPRESA["razon_social"],
                                                                         "slug": self.carpeta.name}, "actualizado": "2026-12-20T10:00:00", "modulos": mods}), encoding="utf-8")

    def correr(self, *args):
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err), mock.patch.object(V, "recalcular_xlsx", **SIN_LO):
            codigo = T.main([str(a) for a in args])
        return codigo, out.getvalue(), err.getvalue()

    def basicos(self):
        return [self.carpeta, "--balance", self.balance, "--corte", "2026-12-31", "--materialidad", "5000000", "--hoy", "2027-01-15"]

    def test_deja_el_excel_y_el_dashboard_en_la_carpeta_de_la_empresa(self):
        codigo, out, err = self.correr(*self.basicos())
        self.assertEqual((codigo, err), (0, ""))
        self.assertTrue((self.carpeta / "Tablero_Cierre_ALFA_SINTETICA.xlsx").is_file())
        self.assertTrue((self.carpeta / "Dashboard_Cierre_ALFA_SINTETICA.html").is_file())
        self.assertIn("21 tareas", out)
        self.assertIn("12 Alta, 7 Media, 2 Baja", out)
        self.assertIn("Ventana: 04/01/2027 a 29/01/2027 (19 días hábiles)", out)
        self.assertIn("13 vencidas, 6 vencen pronto, 2 al día, 0 hechas", out)
        self.assertIn("Tablero_Cierre_ALFA_SINTETICA.xlsx", out)
        self.assertNotIn(RAYA, out)

    def test_salida_en_json(self):
        codigo, out, err = self.correr(*self.basicos(), "--json")
        self.assertEqual(codigo, 0)
        d = json.loads(out)
        self.assertEqual(d["indicadores"]["vencidas"], 13)
        self.assertEqual(d["ventana"], {"inicio": "2027-01-04", "cierre": "2027-01-29", "dias_habiles": 19})
        self.assertTrue(d["excel"].endswith("Tablero_Cierre_ALFA_SINTETICA.xlsx"))
        self.assertTrue(d["dashboard"].endswith("Dashboard_Cierre_ALFA_SINTETICA.html"))
        self.assertIsInstance(d["avisos"], list)

    def test_salidas_en_otras_rutas(self):
        codigo, _, _ = self.correr(*self.basicos(), "--salida-excel", self.tmp / "otro" / "T.xlsx", "--salida-html", self.tmp / "otro" / "D.html")
        self.assertEqual(codigo, 0)
        self.assertTrue((self.tmp / "otro" / "T.xlsx").is_file() and (self.tmp / "otro" / "D.html").is_file())
        self.assertFalse((self.carpeta / "Tablero_Cierre_ALFA_SINTETICA.xlsx").exists())

    def test_ventana_festivos_y_anio(self):
        codigo, out, _ = self.correr(self.carpeta, "--balance", self.balance, "--anio", "2026", "--materialidad", "5000000", "--hoy", "2027-01-15",
                                     "--inicio", "2027-01-04", "--cierre", "2027-02-05", "--festivos-extra", "2027-01-05,2027-01-06", "--quitar-festivos", "2027-01-11", "--json")
        self.assertEqual(codigo, 0)
        d = json.loads(out)
        self.assertEqual(d["ventana"]["dias_habiles"], 24 - 2 + 1)

    def test_semanas_fija_la_duracion_del_cierre(self):
        codigo, out, err = self.correr(*self.basicos(), "--semanas", "3", "--json")
        self.assertEqual((codigo, err), (0, ""))
        self.assertEqual(json.loads(out)["ventana"], {"inicio": "2027-01-04", "cierre": "2027-01-22", "dias_habiles": 14})
        codigo, out, err = self.correr(*self.basicos(), "--inicio", "2027-01-18", "--semanas", "3", "--json")
        self.assertEqual((codigo, err), (0, ""))
        self.assertEqual(json.loads(out)["ventana"], {"inicio": "2027-01-18", "cierre": "2027-02-05", "dias_habiles": 15})

    def test_semanas_invalidas_o_con_cierre_no_dejan_archivos(self):
        for extra, texto in ((["--semanas", "0"], "1 a 12"), (["--semanas", "13"], "1 a 12"), (["--semanas", "tres"], "--semanas"),
                             (["--semanas", "2.5"], "--semanas"), (["--semanas", "3", "--cierre", "2027-02-05"], "semanas")):
            codigo, _, err = self.correr(*self.basicos(), *extra)
            self.assertEqual(codigo, 2, extra)
            self.assertIn(texto, err, extra)
            self.assertFalse(list(self.carpeta.glob("Tablero_*")), extra)

    def test_encuentra_el_balance_en_el_inventario_de_la_recepcion(self):
        destino = self.tmp / "originales"
        destino.mkdir()
        otro = destino / "Balance_de_prueba.xlsx"
        shutil.copy(self.balance, otro)
        inv = {"archivos": [{"id": "F001", "nombre": otro.name, "ruta_rel": otro.name, "ruta_abs": str(otro), "tipo": "balance_prueba_terceros",
                             "tipos": ["balance_prueba_terceros"], "empresa_nit": "900000001"},
                            {"id": "F002", "nombre": "Cartera.xlsx", "ruta_rel": "Cartera.xlsx", "ruta_abs": str(destino / "Cartera.xlsx"),
                             "tipo": "cartera_edades", "tipos": ["cartera_edades"], "empresa_nit": "900000001"},
                            {"id": "F003", "nombre": "Otro.xlsx", "ruta_rel": "Otro.xlsx", "ruta_abs": str(destino / "Otro.xlsx"),
                             "tipo": "balance_prueba_terceros", "tipos": ["balance_prueba_terceros"], "empresa_nit": "800000099"}]}
        (self.salidas.parent / "_recepcion").mkdir(exist_ok=True)
        (self.salidas.parent / "_recepcion" / "inventario.json").write_text(json.dumps(inv), encoding="utf-8")
        (self.salidas / "_recepcion").mkdir(exist_ok=True)
        (self.salidas / "_recepcion" / "inventario.json").write_text(json.dumps(inv), encoding="utf-8")
        codigo, out, err = self.correr(self.carpeta, "--corte", "2026-12-31", "--materialidad", "5000000", "--hoy", "2027-01-15", "--json")
        self.assertEqual((codigo, err), (0, ""))
        self.assertEqual(json.loads(out)["indicadores"]["total"], 21)

    def test_sin_balance_se_explica_que_hacer(self):
        codigo, out, err = self.correr(self.carpeta, "--corte", "2026-12-31")
        self.assertEqual(codigo, 2)
        self.assertIn("--balance", err)
        self.assertFalse(list(self.carpeta.glob("Tablero_*")))

    def test_sin_corte_se_pide(self):
        codigo, _, err = self.correr(self.carpeta, "--balance", self.balance)
        self.assertEqual(codigo, 2)
        self.assertIn("--corte", err)

    def test_fechas_invalidas_no_dejan_archivos(self):
        for extra, texto in ((["--cierre", "2027-01-04", "--inicio", "2027-01-04"], "posterior"), (["--hoy", "15/13/2027"], "fecha"),
                             (["--materialidad", "-5"], "materialidad"), (["--materialidad", "mucho"], "materialidad")):
            args = [a for a in self.basicos()]
            if extra[0] in ("--hoy", "--materialidad"):
                i = args.index(extra[0])
                args[i + 1] = extra[1]
            else:
                args += extra
            codigo, _, err = self.correr(*args)
            self.assertEqual(codigo, 2, extra)
            self.assertIn(texto, err, extra)
            self.assertFalse(list(self.carpeta.glob("Tablero_*")), extra)

    def test_carpeta_sin_estado_json(self):
        codigo, _, err = self.correr(self.tmp, "--balance", self.balance, "--corte", "2026-12-31")
        self.assertEqual(codigo, 2)
        self.assertIn("estado.json", err)

    def test_al_volver_a_correr_conserva_lo_que_el_equipo_diligencio(self):
        self.correr(*self.basicos())
        excel = self.carpeta / "Tablero_Cierre_ALFA_SINTETICA.xlsx"
        editar_excel(excel, {"11100501": {"Responsable": "Ana", "Estado": "Hecho", "Hecho el": D(2027, 1, 8)}})
        codigo, out, err = self.correr(*self.basicos(), "--json")
        self.assertEqual((codigo, err), (0, ""))
        d = json.loads(out)
        self.assertEqual(d["indicadores"]["hechas"], 1)
        self.assertEqual(d["indicadores"]["vencidas"], 12)
        self.assertTrue(any("avance" in a.lower() for a in d["avisos"]))
        self.assertEqual(self.fila_de(excel, "11100501")["Responsable"], "Ana")
        # --sin-avance empieza de cero
        codigo, out, _ = self.correr(*self.basicos(), "--sin-avance", "--json")
        self.assertEqual(json.loads(out)["indicadores"]["hechas"], 0)
        self.assertEqual(self.fila_de(excel, "11100501")["Responsable"], None)

    def fila_de(self, ruta, cuenta):
        ws = openpyxl.load_workbook(ruta)["Tareas"]
        cols = {ws.cell(6, j).value: j for j in range(1, 18)}
        for i in range(7, ws.max_row + 1):
            if str(ws.cell(i, 3).value) == cuenta:
                return {k: ws.cell(i, j).value for k, j in cols.items()}

    def test_un_avance_que_no_es_un_tablero_detiene_sin_pisar_nada(self):
        otro = self.tmp / "otro.xlsx"
        wb = openpyxl.Workbook()
        wb.active["A1"] = "x"
        wb.save(otro)
        codigo, _, err = self.correr(*self.basicos(), "--avance", otro)
        self.assertEqual(codigo, 2)
        self.assertIn("Tablero", err)
        self.assertFalse(list(self.carpeta.glob("Tablero_*")))

    def test_avance_de_otra_ruta(self):
        self.correr(*self.basicos(), "--salida-excel", self.tmp / "previo.xlsx", "--salida-html", self.tmp / "previo.html")
        editar_excel(self.tmp / "previo.xlsx", {"11100501": {"Estado": "En curso"}})
        codigo, out, _ = self.correr(*self.basicos(), "--avance", self.tmp / "previo.xlsx", "--json")
        self.assertEqual(json.loads(out)["indicadores"]["en_curso"], 1)

    def test_corte_desde_el_titulo_del_balance(self):
        wb = openpyxl.load_workbook(self.balance)
        wb.active["A3"] = "Balance de prueba a 31/12/2026"
        wb.save(self.balance)
        codigo, out, err = self.correr(self.carpeta, "--balance", self.balance, "--materialidad", "5000000", "--hoy", "2027-01-15", "--json")
        self.assertEqual((codigo, err), (0, ""))
        self.assertEqual(json.loads(out)["ventana"]["inicio"], "2027-01-04")


if __name__ == "__main__":
    unittest.main(verbosity=2)
