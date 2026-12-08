# -*- coding: utf-8 -*-
"""Pruebas de estado_empresa.py: avance por módulo, qué sigue y resumen de todas las empresas. Datos sintéticos inventados."""
import contextlib
import hashlib
import io
import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))

import estado_empresa as E
import recepcion as R

RAYA = chr(0x2014)
AHORA = "2026-03-01T10:00:00"


def modulos_registro():
    return [m for m in R.cargar_modulos() if m["id"] != "REC"]


def crear_empresa(base, nombre="900000001_alfa_sintetica", insumos=None, estados=None, razon="ALFA SINTETICA S.A.S.", nit="900000001"):
    """Carpeta de una empresa como la deja la recepción: estado.json y ESTADO_EMPRESA.md con los 17 módulos."""
    carpeta = Path(base) / nombre
    carpeta.mkdir(parents=True, exist_ok=True)
    insumos, estados = insumos or {}, estados or {}
    modulos = {}
    for m in modulos_registro():
        ins = insumos.get(m["id"], "LISTO")
        modulos[m["id"]] = {"insumos": ins, "estado": estados.get(m["id"], "PENDIENTE"),
                            "faltan_requeridos": ["politica_cxc_deterioro | manual_politicas"] if ins == "PARCIAL" else [],
                            "faltan_minimos": ["balance_prueba_terceros"] if ins == "SIN_INSUMOS" else [],
                            "entregables": [], "hallazgos": 0, "notas": ""}
    estado = {"empresa": {"id": "E1", "nit": nit, "razon_social": razon, "slug": nombre, "dv": "2"}, "actualizado": "2026-01-01T00:00:00", "modulos": modulos}
    (carpeta / "estado.json").write_text(json.dumps(estado, ensure_ascii=False, indent=1), encoding="utf-8")
    nombres = {m["id"]: m["nombre"] for m in R.cargar_modulos()}
    (carpeta / "ESTADO_EMPRESA.md").write_text(R.render_estado_md(estado["empresa"], estado, nombres), encoding="utf-8")
    return carpeta


def leer(carpeta):
    return json.loads((Path(carpeta) / "estado.json").read_text(encoding="utf-8"))


def huella(carpeta):
    return {n: hashlib.sha1((Path(carpeta) / n).read_bytes()).hexdigest() for n in ("estado.json", "ESTADO_EMPRESA.md")}


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="estado_"))
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)

    def crear(self, **kw):
        return crear_empresa(self.tmp, **kw)

    def ejecutar(self, *args):
        salida, error = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(salida), contextlib.redirect_stderr(error):
            codigo = E.main([str(a) for a in args])
        return codigo, salida.getvalue(), error.getvalue()


class TestActualizar(Base):
    def test_completar_un_modulo_con_insumos_listos(self):
        emp = self.crear()
        (emp / "PT-P2_Depuracion_Saldos_ALFA.xlsx").write_bytes(b"x")
        E.actualizar(emp, "P2", "COMPLETADO", entregables=["PT-P2_Depuracion_Saldos_ALFA.xlsx"], hallazgos=7, nota="Sin novedades", ahora=AHORA)
        d = leer(emp)
        m = d["modulos"]["P2"]
        self.assertEqual((m["estado"], m["entregables"], m["hallazgos"], m["notas"]), ("COMPLETADO", ["PT-P2_Depuracion_Saldos_ALFA.xlsx"], 7, "Sin novedades"))
        self.assertEqual(d["actualizado"], AHORA)
        self.assertEqual(m["actualizado"], AHORA)
        self.assertEqual(d["modulos"]["P3"]["estado"], "PENDIENTE")
        md = (emp / "ESTADO_EMPRESA.md").read_text(encoding="utf-8")
        self.assertIn("COMPLETADO", md)
        self.assertIn("PT-P2_Depuracion_Saldos_ALFA.xlsx", md)
        self.assertIn(AHORA, md)

    def test_completado_con_insumos_parciales_se_rechaza_y_no_cambia_nada(self):
        emp = self.crear(insumos={"P5": "PARCIAL"})
        antes = huella(emp)
        with self.assertRaises(E.EstadoError) as cm:
            E.actualizar(emp, "P5", "COMPLETADO", ahora=AHORA)
        self.assertIn("PARCIAL", str(cm.exception))
        self.assertEqual(huella(emp), antes)

    def test_completado_sin_insumos_se_rechaza_y_sugiere_bloqueado(self):
        emp = self.crear(insumos={"P6": "SIN_INSUMOS"})
        with self.assertRaises(E.EstadoError) as cm:
            E.actualizar(emp, "P6", "COMPLETADO", ahora=AHORA)
        self.assertIn("BLOQUEADO", str(cm.exception))

    def test_parcial_bloqueado_y_no_aplica_exigen_una_nota_en_la_misma_llamada(self):
        for estado in ("PARCIAL", "BLOQUEADO", "NO_APLICA"):
            with self.subTest(estado=estado):
                emp = self.crear(nombre=f"900000001_{estado.lower()}")
                antes = huella(emp)
                for nota in (None, "", "   "):
                    with self.assertRaises(E.EstadoError) as cm:
                        E.actualizar(emp, "P3", estado, nota=nota, ahora=AHORA)
                    self.assertIn("nota", str(cm.exception).lower())
                self.assertEqual(huella(emp), antes)
                E.actualizar(emp, "P3", estado, nota="Motivo declarado", ahora=AHORA)
                self.assertEqual(leer(emp)["modulos"]["P3"]["estado"], estado)
                self.assertEqual(leer(emp)["modulos"]["P3"]["notas"], "Motivo declarado")

    def test_una_nota_anterior_no_sirve_para_justificar_un_estado_nuevo(self):
        emp = self.crear()
        E.actualizar(emp, "P3", "COMPLETADO", nota="todo bien", ahora=AHORA)
        with self.assertRaises(E.EstadoError):
            E.actualizar(emp, "P3", "BLOQUEADO", ahora=AHORA)

    def test_parcial_con_insumos_parciales_y_nota_se_acepta(self):
        emp = self.crear(insumos={"P5": "PARCIAL"})
        E.actualizar(emp, "P5", "PARCIAL", nota="Falta la política de deterioro; se aplicó el criterio mínimo declarado.", ahora=AHORA)
        self.assertEqual(leer(emp)["modulos"]["P5"]["estado"], "PARCIAL")

    def test_modulo_o_estado_desconocido_dice_cuales_son_los_validos(self):
        emp = self.crear()
        with self.assertRaises(E.EstadoError) as cm:
            E.actualizar(emp, "P99", "COMPLETADO", ahora=AHORA)
        self.assertIn("P99", str(cm.exception))
        self.assertIn("P1", str(cm.exception))
        with self.assertRaises(E.EstadoError) as cm:
            E.actualizar(emp, "P2", "TERMINADO", ahora=AHORA)
        self.assertIn("COMPLETADO", str(cm.exception))

    def test_el_modulo_y_el_estado_se_leen_sin_importar_mayusculas_ni_espacios(self):
        emp = self.crear()
        E.actualizar(emp, " p2 ", " completado ", ahora=AHORA)
        self.assertEqual(leer(emp)["modulos"]["P2"]["estado"], "COMPLETADO")

    def test_el_entregable_debe_existir_en_la_carpeta_de_la_empresa(self):
        emp = self.crear()
        antes = huella(emp)
        with self.assertRaises(E.EstadoError) as cm:
            E.actualizar(emp, "P2", "COMPLETADO", entregables=["no_existe.xlsx"], ahora=AHORA)
        self.assertIn("no_existe.xlsx", str(cm.exception))
        self.assertEqual(huella(emp), antes)

    def test_un_entregable_en_subcarpeta_se_acepta_con_ruta_relativa(self):
        emp = self.crear()
        (emp / "papeles").mkdir()
        (emp / "papeles" / "a.xlsx").write_bytes(b"x")
        E.actualizar(emp, "P2", "COMPLETADO", entregables=["papeles/a.xlsx"], ahora=AHORA)
        self.assertEqual(leer(emp)["modulos"]["P2"]["entregables"], ["papeles/a.xlsx"])

    def test_un_entregable_fuera_de_la_carpeta_se_rechaza(self):
        emp = self.crear()
        (self.tmp / "afuera.xlsx").write_bytes(b"x")
        for ruta in ("../afuera.xlsx", str(self.tmp / "afuera.xlsx"), "papeles/../../afuera.xlsx"):
            with self.subTest(ruta=ruta):
                with self.assertRaises(E.EstadoError):
                    E.actualizar(emp, "P2", "COMPLETADO", entregables=[ruta], ahora=AHORA)

    def test_un_entregable_que_es_una_carpeta_se_rechaza(self):
        emp = self.crear()
        (emp / "papeles").mkdir()
        with self.assertRaises(E.EstadoError):
            E.actualizar(emp, "P2", "COMPLETADO", entregables=["papeles"], ahora=AHORA)

    def test_un_modulo_bloqueado_o_que_no_aplica_no_lleva_entregables(self):
        emp = self.crear()
        (emp / "a.xlsx").write_bytes(b"x")
        for estado in ("BLOQUEADO", "NO_APLICA"):
            with self.subTest(estado=estado):
                with self.assertRaises(E.EstadoError):
                    E.actualizar(emp, "P3", estado, entregables=["a.xlsx"], nota="motivo", ahora=AHORA)

    def test_los_entregables_no_se_duplican_y_conservan_el_orden(self):
        emp = self.crear()
        for n in ("b.xlsx", "a.docx"):
            (emp / n).write_bytes(b"x")
        E.actualizar(emp, "P2", "EN_CURSO", entregables=["b.xlsx"], ahora=AHORA)
        E.actualizar(emp, "P2", "COMPLETADO", entregables=["a.docx", "b.xlsx"], ahora=AHORA)
        self.assertEqual(leer(emp)["modulos"]["P2"]["entregables"], ["b.xlsx", "a.docx"])

    def test_hallazgos_debe_ser_un_entero_no_negativo(self):
        emp = self.crear()
        antes = huella(emp)
        for malo in (-1, "x", 2.5, True, float("nan")):
            with self.subTest(malo=malo):
                with self.assertRaises(E.EstadoError):
                    E.actualizar(emp, "P2", "COMPLETADO", hallazgos=malo, ahora=AHORA)
        self.assertEqual(huella(emp), antes)
        E.actualizar(emp, "P2", "COMPLETADO", hallazgos=0, ahora=AHORA)
        self.assertEqual(leer(emp)["modulos"]["P2"]["hallazgos"], 0)

    def test_lo_que_no_se_indica_se_conserva(self):
        emp = self.crear()
        (emp / "a.xlsx").write_bytes(b"x")
        E.actualizar(emp, "P2", "EN_CURSO", entregables=["a.xlsx"], hallazgos=4, nota="avance", ahora=AHORA)
        E.actualizar(emp, "P2", "COMPLETADO", ahora="2026-03-02T09:00:00")
        m = leer(emp)["modulos"]["P2"]
        self.assertEqual((m["entregables"], m["hallazgos"], m["notas"]), (["a.xlsx"], 4, "avance"))

    def test_en_curso_se_acepta_desde_cualquier_estado(self):
        emp = self.crear(estados={"P2": "COMPLETADO", "P3": "BLOQUEADO", "P5": "PARCIAL"})
        for mid in ("P2", "P3", "P5", "P6"):
            E.actualizar(emp, mid, "EN_CURSO", ahora=AHORA)
            self.assertEqual(leer(emp)["modulos"][mid]["estado"], "EN_CURSO")

    def test_en_curso_sin_insumos_minimos_se_rechaza(self):
        emp = self.crear(insumos={"P6": "SIN_INSUMOS"})
        antes = huella(emp)
        with self.assertRaises(E.EstadoError) as cm:
            E.actualizar(emp, "P6", "EN_CURSO", ahora=AHORA)
        self.assertIn("BLOQUEADO", str(cm.exception))
        self.assertEqual(huella(emp), antes)

    def test_actualizar_limpia_la_marca_de_reejecutar(self):
        emp = self.crear(estados={"P2": "COMPLETADO"})
        d = leer(emp)
        d["modulos"]["P2"]["reejecutar"] = True
        (emp / "estado.json").write_text(json.dumps(d), encoding="utf-8")
        E.actualizar(emp, "P2", "COMPLETADO", ahora=AHORA)
        self.assertNotIn("reejecutar", leer(emp)["modulos"]["P2"])

    def test_la_raya_larga_en_la_nota_se_reemplaza(self):
        emp = self.crear()
        E.actualizar(emp, "P2", "COMPLETADO", nota=f"Sin novedades {RAYA} todo conciliado", ahora=AHORA)
        nota = leer(emp)["modulos"]["P2"]["notas"]
        self.assertNotIn(RAYA, nota)
        self.assertIn("Sin novedades", nota)
        for n in ("estado.json", "ESTADO_EMPRESA.md"):
            self.assertNotIn(RAYA, (emp / n).read_text(encoding="utf-8"))

    def test_si_falla_la_escritura_no_queda_nada_a_medias(self):
        emp = self.crear()
        antes = huella(emp)
        with mock.patch.object(R, "render_estado_md", side_effect=RuntimeError("falla")):
            with self.assertRaises(RuntimeError):
                E.actualizar(emp, "P2", "COMPLETADO", ahora=AHORA)
        self.assertEqual(huella(emp), antes)
        self.assertEqual(sorted(p.name for p in emp.iterdir()), ["ESTADO_EMPRESA.md", "estado.json"])

    def test_estado_ilegible_da_un_error_claro_y_no_se_toca(self):
        emp = self.crear()
        (emp / "estado.json").write_text("{esto no es json", encoding="utf-8")
        antes = (emp / "estado.json").read_bytes()
        with self.assertRaises(E.EstadoError) as cm:
            E.actualizar(emp, "P2", "COMPLETADO", ahora=AHORA)
        self.assertIn("estado.json", str(cm.exception))
        self.assertEqual((emp / "estado.json").read_bytes(), antes)

    def test_estado_con_estructura_rara_da_un_error_claro(self):
        emp = self.crear()
        for contenido in ("[]", '{"modulos": []}', '{"empresa": {}, "modulos": {"P2": 5}}'):
            with self.subTest(contenido=contenido):
                (emp / "estado.json").write_text(contenido, encoding="utf-8")
                with self.assertRaises(E.EstadoError):
                    E.actualizar(emp, "P2", "COMPLETADO", ahora=AHORA)

    def test_sin_estado_json_dice_que_corra_la_recepcion(self):
        vacia = self.tmp / "vacia"
        vacia.mkdir()
        with self.assertRaises(E.EstadoError) as cm:
            E.actualizar(vacia, "P2", "COMPLETADO", ahora=AHORA)
        self.assertIn("recepci", str(cm.exception).lower())
        with self.assertRaises(E.EstadoError):
            E.actualizar(self.tmp / "no_existe", "P2", "COMPLETADO", ahora=AHORA)

    def test_la_tabla_de_estado_refleja_todos_los_modulos(self):
        emp = self.crear()
        E.actualizar(emp, "P2", "COMPLETADO", ahora=AHORA)
        md = (emp / "ESTADO_EMPRESA.md").read_text(encoding="utf-8")
        for m in modulos_registro():
            self.assertIn(f"| {m['id']} |", md)
        self.assertIn("Preparado con asistencia de inteligencia artificial", md)


class TestCascadaAlRepetir(Base):
    """Repetir un módulo terminado deja viejos a los que se apoyaron en él: se marcan para repetir."""

    def marcados(self, emp):
        return sorted(mid for mid, m in leer(emp)["modulos"].items() if m.get("reejecutar"))

    def test_devolver_a_pendiente_un_modulo_terminado_marca_a_los_terminados_que_lo_usan(self):
        emp = self.crear(estados={"P1": "COMPLETADO", "P2": "COMPLETADO", "P9": "PARCIAL"})
        E.actualizar(emp, "P1", "PENDIENTE", ahora=AHORA)
        d = leer(emp)
        self.assertEqual(self.marcados(emp), ["P2", "P9"])
        self.assertEqual((d["modulos"]["P2"]["estado"], d["modulos"]["P9"]["estado"]), ("COMPLETADO", "PARCIAL"))
        self.assertIn("Cambió P1 el 2026-03-01", d["modulos"]["P2"]["notas"])
        self.assertNotIn("reejecutar", d["modulos"]["P1"])
        fila = next(l for l in (emp / "ESTADO_EMPRESA.md").read_text(encoding="utf-8").splitlines() if l.startswith("| P2 "))
        self.assertIn("REEJECUTAR", fila)

    def test_arrancar_la_repeticion_de_un_modulo_terminado_tambien_marca(self):
        emp = self.crear(estados={"P1": "COMPLETADO", "P2": "COMPLETADO"})
        E.actualizar(emp, "P1", "EN_CURSO", ahora=AHORA)
        self.assertEqual(self.marcados(emp), ["P2"])

    def test_arrancar_un_modulo_por_primera_vez_no_marca_a_nadie(self):
        emp = self.crear(estados={"P2": "COMPLETADO"})
        E.actualizar(emp, "P1", "EN_CURSO", ahora=AHORA)
        self.assertEqual(self.marcados(emp), [])

    def test_terminar_una_repeticion_no_marca_a_nadie_mas(self):
        emp = self.crear(estados={"P1": "COMPLETADO", "P2": "COMPLETADO", "P3": "COMPLETADO"})
        E.actualizar(emp, "P1", "EN_CURSO", ahora=AHORA)
        E.actualizar(emp, "P3", "COMPLETADO", ahora=AHORA)  # P3 ya se repitió: queda limpio
        E.actualizar(emp, "P1", "COMPLETADO", ahora=AHORA)  # terminar la repetición de P1 no vuelve a marcar a P3
        self.assertEqual(self.marcados(emp), ["P2"])

    def test_si_el_cambio_se_rechaza_no_se_marca_a_nadie(self):
        emp = self.crear(estados={"P1": "COMPLETADO", "P2": "COMPLETADO"})
        d = leer(emp)
        d["modulos"]["P1"]["insumos"] = "SIN_INSUMOS"
        d["modulos"]["P1"]["faltan_minimos"] = ["balance_prueba_terceros"]
        (emp / "estado.json").write_text(json.dumps(d), encoding="utf-8")
        antes = huella(emp)
        with self.assertRaises(E.EstadoError):
            E.actualizar(emp, "P1", "EN_CURSO", ahora=AHORA)
        self.assertEqual(huella(emp), antes)

    def test_el_asesor_fiscal_bajo_demanda_no_se_marca(self):
        emp = self.crear(estados={"P1": "COMPLETADO", "M7": "COMPLETADO"})
        E.actualizar(emp, "P1", "PENDIENTE", ahora=AHORA)
        self.assertEqual(self.marcados(emp), [])

    def test_por_la_linea_de_comandos_tambien_se_marca(self):
        emp = self.crear(estados={"P1": "COMPLETADO", "P2": "COMPLETADO"})
        codigo, _, error = self.ejecutar(emp, "--modulo", "P1", "--estado", "PENDIENTE")
        self.assertEqual((codigo, error), (0, ""))
        self.assertEqual(self.marcados(emp), ["P2"])


class TestSiguientes(Base):
    def estado(self, **kw):
        return leer(self.crear(**kw))

    def test_al_inicio_solo_corren_los_que_no_dependen_de_nada(self):
        s = E.siguientes(self.estado())
        self.assertEqual(s["listos"], ["P1", "BANCOS", "P12"])
        self.assertEqual(s["bajo_demanda"], ["M7"])
        self.assertEqual(s["esperando"]["P2"], ["P1"])
        self.assertEqual(s["esperando"]["M9"], ["P9", "P10", "P11"])
        self.assertEqual(s["esperando"]["P11"], ["P1", "P10"])

    def test_los_blandos_de_onda_inferior_se_esperan_y_los_de_onda_superior_no(self):
        est = self.estado(estados={"P1": "COMPLETADO"})
        s = E.siguientes(est)
        self.assertEqual(s["listos"], ["P2", "P3", "P5", "P6", "P7", "BANCOS", "P8", "P10", "P12", "M8"])
        self.assertEqual(sorted(s["esperando"]["P4"]), ["P2", "P3", "P5"])
        self.assertNotIn("P5", s["esperando"])

    def test_un_modulo_sin_insumos_no_hace_esperar_a_los_que_lo_usan_de_forma_blanda(self):
        est = self.estado(estados={"P1": "COMPLETADO", "P2": "COMPLETADO", "P3": "COMPLETADO", "P5": "COMPLETADO"})
        self.assertIn("P4", E.siguientes(est)["listos"])
        est = self.estado(estados={"P1": "COMPLETADO", "P2": "COMPLETADO", "P3": "COMPLETADO"}, insumos={"P5": "SIN_INSUMOS"})
        s = E.siguientes(est)
        self.assertIn("P4", s["listos"])
        self.assertEqual(s["sin_insumos"]["P5"], ["balance_prueba_terceros"])

    def test_un_modulo_sin_insumos_minimos_se_reporta_con_lo_que_le_falta(self):
        est = self.estado(estados={"P1": "COMPLETADO"}, insumos={"P6": "SIN_INSUMOS"})
        s = E.siguientes(est)
        self.assertNotIn("P6", s["listos"])
        self.assertIn("P6", s["sin_insumos"])
        self.assertNotIn("P6", s["esperando"])

    def test_los_dependientes_de_un_modulo_muerto_quedan_bloqueados_por_dependencia(self):
        est = self.estado(insumos={"P1": "SIN_INSUMOS", "M8": "SIN_INSUMOS"})
        s = E.siguientes(est)
        self.assertEqual(s["listos"], ["BANCOS", "P12"])
        self.assertIn("P1", s["sin_insumos"])
        for mid in ("P2", "P3", "P4", "P5", "P6", "P7", "P8", "P9", "P10", "P11", "M9"):
            with self.subTest(mid=mid):
                self.assertIn(mid, s["bloqueados_por_dependencia"])
        self.assertEqual(s["bloqueados_por_dependencia"]["P2"], ["P1"])
        self.assertEqual(s["bloqueados_por_dependencia"]["M9"], ["P9"])

    def test_un_modulo_bloqueado_o_que_no_aplica_tambien_bloquea_a_sus_dependientes(self):
        for estado in ("BLOQUEADO", "NO_APLICA"):
            with self.subTest(estado=estado):
                s = E.siguientes(self.estado(estados={"P1": estado}))
                self.assertNotIn("P2", s["listos"])
                self.assertEqual(s["bloqueados_por_dependencia"]["P2"], ["P1"])

    def test_parcial_cuenta_como_terminado_para_los_dependientes(self):
        s = E.siguientes(self.estado(estados={"P1": "PARCIAL"}, insumos={"P1": "PARCIAL"}))
        self.assertIn("P2", s["listos"])
        self.assertIn("P1", s["terminados"])

    def test_un_modulo_en_curso_no_se_vuelve_a_lanzar_y_los_demas_lo_esperan(self):
        s = E.siguientes(self.estado(estados={"P1": "EN_CURSO"}))
        self.assertEqual(s["en_curso"], ["P1"])
        self.assertNotIn("P1", s["listos"])
        self.assertEqual(s["esperando"]["P2"], ["P1"])

    def test_el_modulo_bajo_demanda_no_se_lanza_solo(self):
        est = self.estado(estados={m["id"]: "COMPLETADO" for m in modulos_registro() if m["id"] not in ("M7", "REV")})
        s = E.siguientes(est)
        self.assertEqual(s["listos"], ["REV"])
        self.assertEqual(s["bajo_demanda"], ["M7"])

    def test_la_revision_espera_a_todos_los_demas_menos_bajo_demanda_y_sin_insumos(self):
        est = self.estado(estados={m["id"]: "COMPLETADO" for m in modulos_registro() if m["id"] not in ("M7", "REV", "P12", "M9")})
        self.assertEqual(sorted(E.siguientes(est)["esperando"]["REV"]), ["M9", "P12"])
        est = self.estado(estados={m["id"]: "COMPLETADO" for m in modulos_registro() if m["id"] not in ("M7", "REV", "P6", "M9", "P9")},
                          insumos={"P6": "SIN_INSUMOS"})
        s = E.siguientes(est)
        self.assertEqual(sorted(s["esperando"]["REV"]), ["M9", "P9"])
        self.assertNotIn("P6", s["esperando"]["REV"])

    def test_la_marca_de_reejecutar_vuelve_a_poner_el_modulo_en_la_lista(self):
        est = self.estado(estados={"P1": "COMPLETADO", "P2": "COMPLETADO"})
        est["modulos"]["P2"]["reejecutar"] = True
        s = E.siguientes(est)
        self.assertIn("P2", s["listos"])
        self.assertEqual(s["reejecutar"], ["P2"])
        self.assertNotIn("P2", s["terminados"])

    def test_un_bajo_demanda_terminado_y_marcado_no_se_lanza_solo(self):
        est = self.estado(estados={"P1": "COMPLETADO", "M7": "COMPLETADO"})
        est["modulos"]["M7"]["reejecutar"] = True
        s = E.siguientes(est)
        self.assertIn("M7", s["bajo_demanda"])
        self.assertNotIn("M7", s["listos"])
        self.assertNotIn("M7", s["reejecutar"])
        self.assertNotIn("M7", s["terminados"])

    def test_los_que_usan_a_un_modulo_marcado_para_reejecutar_lo_esperan(self):
        est = self.estado(estados={"P1": "COMPLETADO", "P2": "COMPLETADO", "P3": "COMPLETADO", "P5": "COMPLETADO"})
        self.assertIn("P4", E.siguientes(est)["listos"])
        est["modulos"]["P2"]["reejecutar"] = True
        s = E.siguientes(est)
        self.assertNotIn("P4", s["listos"])
        self.assertEqual(s["esperando"]["P4"], ["P2"])

    def test_reejecutar_respeta_las_dependencias(self):
        est = self.estado(estados={"P1": "EN_CURSO", "P2": "COMPLETADO"})
        est["modulos"]["P2"]["reejecutar"] = True
        s = E.siguientes(est)
        self.assertNotIn("P2", s["listos"])
        self.assertEqual(s["esperando"]["P2"], ["P1"])

    def test_el_recorrido_completo_sigue_las_olas_del_metodo(self):
        emp = self.crear()
        lotes = []
        for _ in range(12):
            s = E.siguientes(leer(emp))
            if not s["listos"]:
                break
            lotes.append(s["listos"])
            for mid in s["listos"]:
                E.actualizar(emp, mid, "COMPLETADO", ahora=AHORA)
        self.assertEqual(lotes, [["P1", "BANCOS", "P12"], ["P2", "P3", "P5", "P6", "P7", "P8", "P10", "M8"], ["P4", "P11"], ["P9"], ["M9"], ["REV"]])
        final = E.siguientes(leer(emp))
        self.assertEqual((final["listos"], final["bajo_demanda"], sorted(final["terminados"])),
                         ([], ["M7"], sorted(m["id"] for m in modulos_registro() if m["id"] != "M7")))
        self.assertEqual((final["esperando"], final["sin_insumos"], final["bloqueados_por_dependencia"], final["en_curso"]), ({}, {}, {}, []))

    def test_un_recorrido_con_modulos_sin_insumos_termina_sin_trabarse(self):
        emp = self.crear(insumos={"P6": "SIN_INSUMOS", "P7": "SIN_INSUMOS", "P4": "PARCIAL"})
        for _ in range(12):
            s = E.siguientes(leer(emp))
            if not s["listos"]:
                break
            for mid in s["listos"]:
                parcial = leer(emp)["modulos"][mid]["insumos"] == "PARCIAL"
                E.actualizar(emp, mid, "PARCIAL" if parcial else "COMPLETADO", nota="Se declaró lo que faltó." if parcial else None, ahora=AHORA)
        final = E.siguientes(leer(emp))
        self.assertEqual(sorted(final["sin_insumos"]), ["P6", "P7"])
        self.assertEqual((final["listos"], final["esperando"], final["bloqueados_por_dependencia"]), ([], {}, {}))
        self.assertIn("REV", final["terminados"])


class TestResumenGlobal(Base):
    def test_cuenta_los_estados_de_cada_empresa_y_ignora_lo_que_no_es_empresa(self):
        crear_empresa(self.tmp, "900000001_alfa", estados={"P1": "COMPLETADO", "P2": "PARCIAL", "P3": "BLOQUEADO"}, razon="ALFA SINTETICA S.A.S.")
        crear_empresa(self.tmp, "900000002_beta", razon="BETA SINTETICA S.A.S.", nit="900000002", insumos={"P6": "SIN_INSUMOS"})
        (self.tmp / "_recepcion").mkdir()
        (self.tmp / "suelto.txt").write_text("x", encoding="utf-8")
        (self.tmp / "sin_estado").mkdir()
        filas = E.resumen_global(self.tmp)
        self.assertEqual([f["slug"] for f in filas], ["900000001_alfa", "900000002_beta"])
        fa = filas[0]
        self.assertEqual((fa["razon_social"], fa["nit"]), ("ALFA SINTETICA S.A.S.", "900000001"))
        self.assertEqual((fa["conteo"]["COMPLETADO"], fa["conteo"]["PARCIAL"], fa["conteo"]["BLOQUEADO"], fa["conteo"]["PENDIENTE"]), (1, 1, 1, 14))
        self.assertEqual(sum(fa["conteo"].values()), 17)
        self.assertEqual(filas[1]["sin_insumos"], ["P6"])

    def test_una_empresa_con_estado_ilegible_se_reporta_sin_romper_el_resumen(self):
        crear_empresa(self.tmp, "900000001_alfa")
        mala = crear_empresa(self.tmp, "900000002_mala")
        (mala / "estado.json").write_text("{no es json", encoding="utf-8")
        filas = E.resumen_global(self.tmp)
        self.assertEqual([f["slug"] for f in filas], ["900000001_alfa", "900000002_mala"])
        self.assertIn("ilegible", filas[1]["error"].lower())
        self.assertNotIn("error", filas[0])

    def test_una_carpeta_inexistente_da_error(self):
        with self.assertRaises(E.EstadoError):
            E.resumen_global(self.tmp / "no_existe")


class TestCli(Base):
    def test_actualizar_por_linea_de_comandos(self):
        emp = self.crear()
        (emp / "a.xlsx").write_bytes(b"x")
        codigo, salida, error = self.ejecutar(emp, "--modulo", "P2", "--estado", "COMPLETADO", "--entregable", "a.xlsx", "--hallazgos", "3", "--nota", "listo")
        self.assertEqual((codigo, error), (0, ""))
        self.assertIn("P2", salida)
        self.assertEqual(leer(emp)["modulos"]["P2"]["hallazgos"], 3)
        self.assertNotIn(RAYA, salida)

    def test_varios_entregables_repitiendo_la_opcion(self):
        emp = self.crear()
        for n in ("a.xlsx", "b.docx"):
            (emp / n).write_bytes(b"x")
        codigo, _, _ = self.ejecutar(emp, "--modulo", "P2", "--estado", "COMPLETADO", "--entregable", "a.xlsx", "--entregable", "b.docx")
        self.assertEqual(codigo, 0)
        self.assertEqual(leer(emp)["modulos"]["P2"]["entregables"], ["a.xlsx", "b.docx"])

    def test_un_error_de_uso_sale_con_2_y_explica(self):
        emp = self.crear(insumos={"P5": "PARCIAL"})
        antes = huella(emp)
        codigo, salida, error = self.ejecutar(emp, "--modulo", "P5", "--estado", "COMPLETADO")
        self.assertEqual((codigo, salida), (2, ""))
        self.assertIn("PARCIAL", error)
        self.assertEqual(huella(emp), antes)

    def test_hallazgos_que_no_es_numero_sale_con_2_sin_traza(self):
        emp = self.crear()
        codigo, _, error = self.ejecutar(emp, "--modulo", "P2", "--estado", "COMPLETADO", "--hallazgos", "muchos")
        self.assertEqual(codigo, 2)
        self.assertNotIn("Traceback", error)

    def test_modulo_sin_estado_o_estado_sin_modulo_sale_con_2(self):
        emp = self.crear()
        self.assertEqual(self.ejecutar(emp, "--modulo", "P2")[0], 2)
        self.assertEqual(self.ejecutar(emp, "--estado", "COMPLETADO")[0], 2)

    def test_mostrar_imprime_la_tabla_y_con_json_el_estado(self):
        emp = self.crear()
        codigo, salida, _ = self.ejecutar(emp, "--mostrar")
        self.assertEqual(codigo, 0)
        self.assertIn("| P2 |", salida)
        codigo, salida, _ = self.ejecutar(emp, "--mostrar", "--json")
        self.assertEqual(json.loads(salida)["empresa"]["nit"], "900000001")

    def test_siguiente_en_texto_y_en_json(self):
        emp = self.crear()
        codigo, salida, _ = self.ejecutar(emp, "--siguiente")
        self.assertEqual(codigo, 0)
        self.assertIn("P1", salida)
        self.assertIn("ALFA SINTETICA S.A.S.", salida)
        self.assertNotIn(RAYA, salida)
        codigo, salida, _ = self.ejecutar(emp, "--siguiente", "--json")
        self.assertEqual(json.loads(salida)["listos"], ["P1", "BANCOS", "P12"])

    def test_siguiente_dice_que_hacer_con_lo_que_no_tiene_insumos(self):
        emp = self.crear(estados={"P1": "COMPLETADO"}, insumos={"P6": "SIN_INSUMOS"})
        _, salida, _ = self.ejecutar(emp, "--siguiente")
        self.assertIn("P6", salida)
        self.assertIn("BLOQUEADO", salida)
        self.assertIn("balance_prueba_terceros", salida)

    def test_global_en_texto_y_en_json(self):
        crear_empresa(self.tmp, "900000001_alfa")
        codigo, salida, _ = self.ejecutar("--global", self.tmp)
        self.assertEqual(codigo, 0)
        self.assertIn("ALFA SINTETICA S.A.S.", salida)
        codigo, salida, _ = self.ejecutar("--global", self.tmp, "--json")
        self.assertEqual(json.loads(salida)[0]["slug"], "900000001_alfa")

    def test_global_de_una_carpeta_inexistente_sale_con_2(self):
        self.assertEqual(self.ejecutar("--global", self.tmp / "no_existe")[0], 2)

    def test_sin_ninguna_accion_sale_con_2_y_explica(self):
        emp = self.crear()
        codigo, _, error = self.ejecutar(emp)
        self.assertEqual(codigo, 2)
        self.assertIn("--siguiente", error)


if __name__ == "__main__":
    unittest.main(verbosity=2)
