import tempfile
import unittest
from datetime import date, time
from pathlib import Path

from openpyxl import Workbook, load_workbook

from control_biometrico.analisis.cumplimiento_horas import calcular
from control_biometrico.dominio.modelos import Jornada
from control_biometrico.infraestructura.reporte import exportar
from control_biometrico.infraestructura.lector_excel import cargar, inspeccionar_libro
from control_biometrico.aplicacion.servicio import generar
from control_biometrico.aplicacion import horas_semanales
from control_biometrico.presentacion.ventana import (
    generar_plantilla_ayuda, generar_plantilla_semanal,
)


class CumplimientoHorasTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.source = Path(self.tmp.name) / "fuente.xlsx"
        libro = Workbook()
        horarios = libro.active
        horarios.title = "HORARIOS AE"
        horarios.append(["Docente", "Dia", "Hora de entrada", "Hora de salida", "Feriados", "Cedula"])
        for dia in ("LUNES", "MARTES", "MIERCOLES", "JUEVES"):
            horarios.append(["DOCENTE UNO", dia, time(10), time(15), None, "00123"])
        dedicacion = libro.create_sheet("DEDICACION")
        dedicacion.append(["Identificación", "Apellidos y nombres", "Descripción", "Horas devengar"])
        dedicacion.append(["00123", "DOCENTE UNO", "MEDIO TIEMPO", 20])
        biometrico = libro.create_sheet("BIOMETRICO")
        biometrico.append(["Cedula", "Apellidos y nombres", "Fecha", "Observaciones", "CCV", "SCV", "Justificacion"])
        libro.save(self.source)

    def _crear_docentes(self, docentes, biometricas=()):
        libro = Workbook()
        horarios = libro.active
        horarios.title = "HORARIOS AE"
        horarios.append(["Docente", "Dia", "Hora de entrada", "Hora de salida", "Feriados", "Cedula"])
        dedicacion = libro.create_sheet("DEDICACION")
        dedicacion.append(["Identificacion", "Apellidos y nombres", "Descripcion", "Horas devengar"])
        for identificacion, nombre, turnos, horas in docentes:
            for dia, entrada, salida in turnos:
                horarios.append([nombre, dia, entrada, salida, None, identificacion])
            dedicacion.append([identificacion, nombre, "JORNADA", horas])
        biometrico = libro.create_sheet("BIOMETRICO")
        biometrico.append(["Cedula", "Apellidos y nombres", "Fecha", "Observaciones", "CCV", "SCV", "Justificacion"])
        for fila in biometricas:
            biometrico.append(fila)
        libro.save(self.source)

    def test_dedicacion_y_calendario_mensual_dinamicos(self):
        filas = calcular(self.source, "03/2026", [], hoja_horarios="HORARIOS AE")
        fila = filas[0]
        self.assertEqual(fila["identificacion"], "00123")
        self.assertEqual(fila["horas_semanales"], 20 / 24)
        # Marzo 2026 tiene 18 días de lunes a jueves.
        self.assertEqual(fila["planificadas"], 90 / 24)
        self.assertEqual(fila["faltantes"], 90 / 24)
        self.assertEqual(len(fila["semanas"]), 5)
        self.assertTrue(fila["semanas"][-1]["parcial"])

    def _crear_horario(self, turnos, dedicacion_horas):
        libro = Workbook()
        horarios = libro.active
        horarios.title = "HORARIOS AE"
        horarios.append(["Docente", "Dia", "Hora de entrada", "Hora de salida", "Feriados", "Cedula"])
        for dia, entrada, salida in turnos:
            horarios.append(["DOCENTE UNO", dia, entrada, salida, None, "00123"])
        dedicacion = libro.create_sheet("DEDICACION")
        dedicacion.append(["Identificación", "Apellidos y nombres", "Descripción", "Horas devengar"])
        dedicacion.append(["00123", "DOCENTE UNO", "JORNADA", dedicacion_horas])
        biometrico = libro.create_sheet("BIOMETRICO")
        biometrico.append(["Cedula", "Apellidos y nombres", "Fecha", "Observaciones", "CCV", "SCV", "Justificacion"])
        libro.save(self.source)

    def test_salida_autorizada_reduce_deber_antes_de_faltantes(self):
        dias = ("LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES")
        self._crear_horario([(d, time(8), time(16)) for d in dias], 40)
        jornadas = []
        for numero in range(2, 7):
            fecha = date(2026, 3, numero)
            fin = time(13, 30) if fecha == date(2026, 3, 4) else time(16)
            jornadas.append(Jornada("00123", "DOCENTE UNO", fecha, time(8), time(16), time(8), fin))
        fila = calcular(self.source, "03/2026", jornadas, salidas_excepcionales={date(2026, 3, 4): time(13, 30)})[0]
        detalle = next(d for d in fila["diario"] if d["fecha"] == date(2026, 3, 4))
        self.assertEqual((detalle["planificadas"], detalle["justificadas"], detalle["por_cumplir"], detalle["faltantes"]), (480, 150, 330, 0))
        semana = next(s for s in fila["semanas"] if s["inicio"] <= date(2026, 3, 4) <= s["fin"])
        self.assertEqual((semana["planificadas"], semana["por_cumplir"], semana["faltantes"]), (2400, 2250, 0))
        self.assertIn("04/03: salida autorizada 13:30 — 02:30 h justificadas.", fila["observaciones"])

    def test_exclusion_total_y_marcacion_incompleta(self):
        self._crear_horario([("LUNES", time(10), time(15)), ("MARTES", time(10), time(15)), ("MIERCOLES", time(10), time(15))], 15)
        lunes, martes, miercoles = date(2026, 3, 2), date(2026, 3, 3), date(2026, 3, 4)
        jornadas = [
            Jornada("00123", "DOCENTE UNO", miercoles, time(10), time(15), time(10), None, salida_invalida=True),
        ]
        fila = calcular(self.source, "03/2026", jornadas, {lunes}, {lunes: time(13, 30)})[0]
        d_lunes = next(d for d in fila["diario"] if d["fecha"] == lunes)
        d_miercoles = next(d for d in fila["diario"] if d["fecha"] == miercoles)
        self.assertEqual((d_lunes["justificadas"], d_lunes["por_cumplir"], d_lunes["faltantes"]), (300, 0, 0))
        self.assertEqual((d_miercoles["pendientes"], d_miercoles["faltantes"]), (0, 300))
        self.assertEqual(fila["justificadas"], 300 / 1440)
        self.assertEqual(fila["faltantes"], sum(s["faltantes"] for s in fila["semanas"]) / 1440)
        self.assertIn("04/03: marcación incompleta; jornada no contabilizada.", fila["observaciones"])

    def test_entrada_sin_salida_y_salida_sin_entrada_no_acreditan_horas(self):
        dias = [("LUNES", time(8), time(12)), ("MARTES", time(8), time(12))]
        self._crear_horario(dias, 8)
        lunes, martes = date(2026, 3, 2), date(2026, 3, 3)
        jornadas = [
            Jornada("00123", "DOCENTE UNO", lunes, time(8), time(12), time(8), None),
            Jornada("00123", "DOCENTE UNO", martes, time(8), time(12), None, time(12)),
        ]

        fila = calcular(self.source, "03/2026", jornadas)[0]
        for fecha in (lunes, martes):
            detalle = next(d for d in fila["diario"] if d["fecha"] == fecha)
            self.assertEqual((detalle["registradas"], detalle["trabajadas_elegibles"]), (0, 0))
            self.assertEqual((detalle["pendientes"], detalle["faltantes"]), (0, 240))
        self.assertIn("02/03: falta salida; jornada no contabilizada.", fila["observaciones"])
        self.assertIn("03/03: falta entrada; jornada no contabilizada.", fila["observaciones"])

    def test_intervalos_independientes_se_suman_y_solapes_no_se_duplican(self):
        self._crear_horario([("LUNES", time(8), time(16))], 8)
        fecha = date(2026, 3, 2)
        jornada = Jornada(
            "00123", "DOCENTE UNO", fecha, time(8), time(16), None, None,
            duplicada=True, marcas_fuente=(
                "fila 1: entrada 08:00:00, salida 12:00:00",
                "fila 2: entrada 10:00:00, salida 14:00:00",
                "fila 3: entrada 14:30:00, salida 15:30:00",
            ),
        )

        fila = calcular(self.source, "03/2026", [jornada])[0]
        detalle = next(d for d in fila["diario"] if d["fecha"] == fecha)
        self.assertEqual((detalle["registradas"], detalle["trabajadas_elegibles"]), (420, 420))
        semana = next(s for s in fila["semanas"] if s["inicio"] == fecha)
        self.assertEqual(semana["faltantes"], 60)

    def test_identificacion_de_nueve_digitos_se_conserva_sin_reglas_especiales(self):
        identificacion = "123456789"
        self._crear_docentes([
            (identificacion, "DOCENTE NUEVE", [("LUNES", time(8), time(12))], 4),
        ])

        fila = calcular(self.source, "03/2026", [])[0]
        self.assertEqual(fila["identificacion"], identificacion)

    def test_semana_de_40_horas_con_33_12_y_marca_incompleta_falta_6_48(self):
        dias = ("LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES")
        self._crear_horario([(d, time(8), time(16)) for d in dias], 40)
        jornadas = [
            Jornada("00123", "DOCENTE UNO", date(2026, 3, n), time(8), time(16), time(8), time(16))
            for n in range(1, 32) if date(2026, 3, n).weekday() < 5
        ]
        jornadas = [j for j in jornadas if j.fecha != date(2026, 3, 6)]
        jornadas.append(Jornada(
            "00123", "DOCENTE UNO", date(2026, 3, 6), time(8), time(16), None, None,
            duplicada=True, marcas_fuente=(
                "fila 1: entrada 08:00:00, salida 09:12:00",
                "fila 2: entrada 10:00:00, salida —",
            ),
        ))

        fila = calcular(self.source, "03/2026", jornadas)[0]
        semana = next(s for s in fila["semanas"] if s["inicio"] == date(2026, 3, 2))
        self.assertEqual((semana["trabajadas_elegibles"], semana["faltantes"]), (1992, 408))
        self.assertEqual(fila["faltantes"], 408 / 1440)
        self.assertEqual(fila["cumplimiento_semanal"],
                         "S1 (02/03–08/03): 33:12 de 40:00 h; faltan 06:48 h.")
        self.assertIn("06/03: marcación incompleta; solo se contabilizan intervalos válidos.",
                      fila["observaciones"])

    def test_semana_cumplida_con_marca_incompleta_sigue_incluida(self):
        dias = ("LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES")
        self._crear_horario([(d, time(8), time(12)) for d in dias], 20)
        jornadas = [
            Jornada("00123", "DOCENTE UNO", date(2026, 3, n), time(8), time(12), time(8), time(12))
            for n in range(1, 32) if date(2026, 3, n).weekday() < 5
        ]
        jornadas = [j for j in jornadas if j.fecha != date(2026, 3, 6)]
        jornadas.append(Jornada(
            "00123", "DOCENTE UNO", date(2026, 3, 6), time(8), time(12), None, None,
            duplicada=True, marcas_fuente=(
                "fila 1: entrada 08:00:00, salida 15:19:00",
                "fila 2: entrada 10:00:00, salida —",
            ),
        ))

        fila = calcular(self.source, "03/2026", jornadas)[0]
        semana = next(s for s in fila["semanas"] if s["inicio"] == date(2026, 3, 2))
        self.assertEqual((semana["trabajadas_elegibles"], semana["faltantes"]), (1399, 0))
        self.assertEqual(fila["faltantes"], 0)
        self.assertTrue(fila["revisar"])
        self.assertEqual(fila["cumplimiento_semanal"], "Cumple las horas semanales.")
        self.assertIn("marcación incompleta", fila["observaciones"])

    def test_marcaciones_en_feriado_o_dia_sin_turno_no_compensan(self):
        self._crear_horario([("LUNES", time(8), time(16)), ("MARTES", time(8), time(16))], 16)
        lunes, martes = date(2026, 3, 2), date(2026, 3, 3)
        marcas = [
            Jornada("00123", "DOCENTE UNO", lunes, time(8), time(16), time(8), time(16)),
            Jornada("00123", "DOCENTE UNO", martes, time(8), time(16), time(8), time(16)),
        ]
        fila = calcular(self.source, "03/2026", marcas, {lunes})[0]
        semana = next(s for s in fila["semanas"] if s["inicio"] == lunes)
        self.assertEqual((semana["registradas"], semana["trabajadas_elegibles"], semana["faltantes"]), (960, 480, 0))
        self.assertNotIn("Registradas fuera del balance", fila["observaciones"])
        self.assertEqual(semana["registradas"] - semana["trabajadas_elegibles"], 480)

    def test_horario_posterior_a_corte_justifica_jornada_completa(self):
        self._crear_horario([("LUNES", time(14), time(18))], 4)
        fecha = date(2026, 3, 2)
        fila = calcular(self.source, "03/2026", [], salidas_excepcionales={fecha: time(13, 30)})[0]
        lunes = next(d for d in fila["diario"] if d["fecha"] == fecha)
        self.assertEqual((lunes["planificadas"], lunes["justificadas"], lunes["por_cumplir"]), (240, 240, 0))

    def test_duracion_real_usa_todo_el_intervalo_biometrico_valido(self):
        self._crear_horario([("LUNES", time(7), time(15))], 8)
        fecha = date(2026, 3, 2)
        marcas = [Jornada("00123", "DOCENTE UNO", fecha, time(7), time(15), time(7, 10), time(15, 10))]
        fila = calcular(self.source, "03/2026", marcas)[0]
        d = next(x for x in fila["diario"] if x["fecha"] == fecha)
        self.assertEqual((d["registradas"], d["trabajadas_elegibles"], d["faltantes"]), (480, 480, 0))
        self.assertEqual(fila["trabajadas"], 8 / 24)

    def test_compensacion_semanal_entre_dias_y_excedente(self):
        dias = ("LUNES", "MARTES")
        self._crear_horario([(dia, time(8), time(12)) for dia in dias], 8)
        jornadas = [
            Jornada("00123", "DOCENTE UNO", date(2026, 3, 2), time(8), time(12), time(8), time(13)),
            Jornada("00123", "DOCENTE UNO", date(2026, 3, 3), time(8), time(12), time(8), time(11)),
        ]
        fila = calcular(self.source, "03/2026", jornadas)[0]
        semana = next(s for s in fila["semanas"] if s["por_cumplir"] == 480)
        self.assertEqual((semana["trabajadas_elegibles"], semana["faltantes"], semana["excedentes"]), (480, 0, 0))

    def test_excedente_no_se_transfiere_a_otra_semana(self):
        self._crear_horario([("LUNES", time(8), time(12))], 4)
        marcas = [
            Jornada("00123", "DOCENTE UNO", date(2026, 3, 2), time(8), time(12), time(7), time(13)),
            Jornada("00123", "DOCENTE UNO", date(2026, 3, 9), time(8), time(12), time(8), time(10)),
        ]
        fila = calcular(self.source, "03/2026", marcas)[0]
        sem1 = next(s for s in fila["semanas"] if s["inicio"] == date(2026, 3, 2))
        sem2 = next(s for s in fila["semanas"] if s["inicio"] == date(2026, 3, 9))
        self.assertEqual((sem1["excedentes"], sem1["faltantes"]), (120, 0))
        self.assertEqual((sem2["trabajadas_elegibles"], sem2["faltantes"]), (120, 120))
        self.assertEqual(fila["faltantes"], sum(s["faltantes"] for s in fila["semanas"]) / 1440)

    def test_falta_total_de_marcaciones_es_faltante_verificable(self):
        self._crear_horario([("LUNES", time(10), time(15))], 5)
        fila = calcular(self.source, "03/2026", [])[0]
        d = next(x for x in fila["diario"] if x["fecha"] == date(2026, 3, 2))
        self.assertEqual((d["faltantes"], d["pendientes"]), (300, 0))

    def test_distribucion_de_12_horas_segun_horario_individual(self):
        self._crear_horario([(d, time(9), time(13)) for d in ("LUNES", "MARTES", "MIERCOLES")], 12)
        fila = calcular(self.source, "03/2026", [])[0]
        self.assertEqual(fila["horas_semanales"], 12 / 24)
        self.assertNotIn("Diferencia de planificación", fila["observaciones"])

    def test_inconsistencia_de_dedicacion_no_se_suma_como_faltante(self):
        self._crear_horario([(d, time(10), time(15)) for d in ("LUNES", "MARTES", "MIERCOLES", "JUEVES")], 22)
        fila = calcular(self.source, "03/2026", [])[0]
        self.assertIn("Horario asignado: 20 h; dedicación: 22 h.", fila["observaciones"])
        self.assertEqual(fila["horas_semanales"], 22 / 24)

    def test_corte_antes_de_entrada_justifica_todo_sin_negativos(self):
        self._crear_horario([("LUNES", time(14), time(18))], 4)
        fecha = date(2026, 3, 2)
        fila = calcular(self.source, "03/2026", [], salidas_excepcionales={fecha: time(13, 30)})[0]
        d = next(x for x in fila["diario"] if x["fecha"] == fecha)
        self.assertEqual((d["planificadas"], d["justificadas"], d["por_cumplir"]), (240, 240, 0))
        self.assertTrue(all(x >= 0 for x in (d["faltantes"], d["pendientes"])))

    def test_docentes_de_dedicacion_fuera_de_horarios_no_se_incluyen(self):
        dedicacion = load_workbook(self.source)
        dedicacion["DEDICACION"].append(["00999", "OTRO DOCENTE", "JORNADA", 40])
        dedicacion.save(self.source)
        filas = calcular(self.source, "03/2026", [])
        self.assertEqual([fila["nombre"] for fila in filas], ["DOCENTE UNO"])

    def test_falta_pestana_dedicacion_informa_sin_inventar(self):
        libro = load_workbook(self.source)
        del libro["DEDICACION"]
        libro.save(self.source)
        with self.assertRaisesRegex(ValueError, "No existe la pestaña DEDICACION"):
            calcular(self.source, "03/2026", [])

    def test_exportacion_filtra_docentes_sin_novedades_y_resumen_cuenta_todos(self):
        docentes = [
            ("00101", "LIMPIO", [("LUNES", time(8), time(12))], 4),
            ("00102", "EXCEDENTE", [("MARTES", time(8), time(12))], 4),
            ("00103", "JUSTIFICADO", [("MIERCOLES", time(8), time(12))], 4),
            ("00104", "INCOMPLETO", [("JUEVES", time(8), time(12))], 4),
            ("00105", "DESAJUSTE", [("VIERNES", time(8), time(12))], 8),
        ]
        biometricas = [
            ["00103", "JUSTIFICADO", date(2026, 3, n), "Permiso aprobado",
             "Autorizado jornada completa", None, "Permiso de jornada completa"]
            for n in range(1, 32) if date(2026, 3, n).weekday() == 2
        ]
        self._crear_docentes(docentes, biometricas)
        jornadas = []
        for numero in range(1, 32):
            fecha = date(2026, 3, numero)
            dia = fecha.weekday()
            if dia == 0:
                jornadas.append(Jornada("00101", "LIMPIO", fecha, time(8), time(12), time(8), time(12)))
            elif dia == 1:
                jornadas.append(Jornada("00102", "EXCEDENTE", fecha, time(8), time(12), time(8), time(14)))
            elif dia == 3:
                if fecha == date(2026, 3, 5):
                    jornadas.append(Jornada(
                        "00104", "INCOMPLETO", fecha, time(8), time(12), None, None,
                        duplicada=True, marcas_fuente=(
                            "fila 1: entrada 08:00:00, salida 14:00:00",
                            "fila 2: entrada 10:00:00, salida —",
                        ),
                    ))
                else:
                    jornadas.append(Jornada("00104", "INCOMPLETO", fecha, time(8), time(12), time(8), time(12)))
            elif dia == 4:
                jornadas.append(Jornada("00105", "DESAJUSTE", fecha, time(8), time(12), time(8), time(12)))

        filas = calcular(self.source, "03/2026", jornadas)
        por_nombre = {fila["nombre"]: fila for fila in filas}
        self.assertEqual(len(filas), 5)
        self.assertFalse(por_nombre["LIMPIO"]["revisar"])
        self.assertFalse(por_nombre["EXCEDENTE"]["revisar"])
        self.assertFalse(por_nombre["JUSTIFICADO"]["revisar"])
        self.assertTrue(por_nombre["INCOMPLETO"]["revisar"])
        self.assertEqual(por_nombre["INCOMPLETO"]["faltantes"], 0)
        self.assertTrue(por_nombre["DESAJUSTE"]["revisar"])
        self.assertEqual(por_nombre["DESAJUSTE"]["faltantes"], 0)

        salida = Path(self.tmp.name) / "filtrado.xlsx"
        exportar(salida, "03/2026", {"Marcaciones": [], "Atrasos": [],
                 "Salidas anticipadas": [], "Horas extra": []}, filas)
        libro = load_workbook(salida)
        hoja = libro["Cumplimiento de horas"]
        nombres_mostrados = {hoja.cell(n, 2).value for n in range(6, hoja.max_row + 1)}
        self.assertEqual(nombres_mostrados, {"INCOMPLETO", "DESAJUSTE"})
        self.assertEqual(hoja["A2"].value,
                         "Docentes analizados: 5 | Sin novedades: 3 | Con novedades: 2.")
        self.assertEqual(hoja["A1"].value, "NOVEDADES DE CUMPLIMIENTO DE HORAS DOCENTES · 03/2026")
        self.assertIn("no acreditado mediante marcaciones válidas", hoja["A3"].value)
        self.assertEqual(hoja.max_column, 9)
        self.assertEqual(hoja.freeze_panes, "C6")
        self.assertEqual(hoja.tables["Tabla5"].ref, "A5:I7")
        libro.close()

    def test_docente_sin_horario_valido_se_muestra_como_no_evaluable(self):
        self._crear_docentes([("00101", "SIN HORARIO", [("DIA INVALIDO", "INVALIDA", "INVALIDA")], 8)])
        fila = calcular(self.source, "03/2026", [])[0]
        self.assertEqual(fila["cumplimiento_semanal"], "No evaluable.")
        self.assertTrue(fila["revisar"])
        self.assertIsNone(fila["justificadas"])
        self.assertIsNone(fila["exigibles"])
        self.assertIsNone(fila["trabajadas"])
        self.assertIsNone(fila["faltantes"])

        salida = Path(self.tmp.name) / "no_evaluable.xlsx"
        exportar(salida, "03/2026", {"Marcaciones": [], "Atrasos": [],
                 "Salidas anticipadas": [], "Horas extra": []}, [fila])
        libro = load_workbook(salida)
        hoja = libro["Cumplimiento de horas"]
        self.assertEqual(hoja["B6"].value, "SIN HORARIO")
        self.assertEqual(hoja["H6"].value, "No evaluable.")
        self.assertIsNone(hoja["D6"].value)
        self.assertIsNone(hoja["G6"].value)
        libro.close()

    def test_reporte_sin_novedades_conserva_encabezados_y_resumen(self):
        self._crear_horario([("LUNES", time(10), time(15))], 5)
        jornadas = [
            Jornada("00123", "DOCENTE UNO", date(2026, 3, n), time(10), time(15), time(10), time(15))
            for n in (2, 9, 16, 23, 30)
        ]
        filas = calcular(self.source, "03/2026", jornadas)
        self.assertFalse(filas[0]["revisar"])
        salida = Path(self.tmp.name) / "sin_novedades.xlsx"
        exportar(salida, "03/2026", {"Marcaciones": [], "Atrasos": [],
                 "Salidas anticipadas": [], "Horas extra": []}, filas)
        libro = load_workbook(salida)
        hoja = libro["Cumplimiento de horas"]
        self.assertEqual(hoja["A2"].value,
                         "Docentes analizados: 1 | Sin novedades: 1 | Con novedades: 0.")
        self.assertEqual(hoja["A6"].value, "No se encontraron novedades en el período seleccionado")
        self.assertEqual(hoja["A5"].value, "Identificación")
        self.assertEqual(hoja.tables["Tabla5"].ref, "A5:I5")
        libro.close()

    def test_salida_habitual_antes_del_corte_no_se_modifica(self):
        self._crear_horario([("LUNES", time(8), time(12))], 4)
        fecha = date(2026, 3, 2)
        fila = calcular(self.source, "03/2026", [], salidas_excepcionales={fecha: time(13, 30)})[0]
        d = next(x for x in fila["diario"] if x["fecha"] == fecha)
        self.assertEqual((d["planificadas"], d["justificadas"], d["por_cumplir"]), (240, 0, 240))

    def test_feriado_en_dia_sin_horario_no_crea_tiempo(self):
        self._crear_horario([("LUNES", time(8), time(12))], 4)
        fecha_sin_turno = date(2026, 3, 3)
        fila = calcular(self.source, "03/2026", [], {fecha_sin_turno})[0]
        d = next(x for x in fila["diario"] if x["fecha"] == fecha_sin_turno)
        self.assertEqual((d["planificadas"], d["justificadas"], d["por_cumplir"]), (0, 0, 0))

    def test_feriado_de_horarios_ae_se_reutiliza_en_el_calculo(self):
        self._crear_horario([("LUNES", time(10), time(15))], 5)
        libro = load_workbook(self.source)
        libro["HORARIOS AE"]["E2"] = date(2026, 3, 2)
        libro.save(self.source)
        fila = calcular(self.source, "03/2026", [])[0]
        lunes = next(d for d in fila["diario"] if d["fecha"] == date(2026, 3, 2))
        self.assertEqual((lunes["planificadas"], lunes["justificadas"], lunes["por_cumplir"], lunes["faltantes"]), (300, 300, 0, 0))

    def test_mes_bisiesto_conserva_el_dia_29_y_totales_semanales(self):
        self._crear_horario([("LUNES", time(8), time(12)), ("VIERNES", time(8), time(12))], 8)
        fila = calcular(self.source, "02/2024", [])[0]
        self.assertEqual(len(fila["diario"]), 29)
        self.assertEqual(fila["planificadas"], 32 / 24)
        self.assertEqual(fila["planificadas"], sum(s["planificadas"] for s in fila["semanas"]) / 1440)

    def test_hoja_conserva_duraciones_mayores_a_24_horas(self):
        filas = [{"identificacion": "00123", "nombre": "DOCENTE UNO", "dedicacion": "JORNADA – 40 h",
                  "horas_semanales": 40 / 24, "planificadas": 30 / 24, "justificadas": 0,
                  "exigibles": 30 / 24, "trabajadas": 26 / 24, "faltantes": 4 / 24,
                  "cumplimiento_semanal": "Semana 1: trabajó 26:00 de 30:00 h — Faltan 04:00 h.",
                  "observaciones": "Sin novedades.", "revisar": False}]
        salida = Path(self.tmp.name) / "mayor_24.xlsx"
        exportar(salida, "03/2026", {"Marcaciones": [], "Atrasos": [], "Salidas anticipadas": [], "Horas extra": []}, filas)
        libro = load_workbook(salida)
        hoja = libro["Cumplimiento de horas"]
        self.assertEqual(hoja["F6"].number_format, "[h]:mm")
        self.assertEqual(hoja["F6"].value.total_seconds(), 26 * 3600)
        libro.close()

    def test_mes_que_comienza_martes_solo_evalua_dias_del_mes(self):
        self._crear_horario([(d, time(10), time(15)) for d in ("LUNES", "MARTES", "MIERCOLES", "JUEVES")], 20)
        fila = calcular(self.source, "09/2026", [])[0]
        self.assertEqual(date(2026, 9, 1).weekday(), 1)
        self.assertEqual(len(fila["diario"]), 30)
        self.assertEqual(fila["diario"][0]["planificadas"], 300)
        self.assertEqual(fila["diario"][0]["fecha"], date(2026, 9, 1))

    def test_cierre_de_mes_parcial_se_indica_en_detalle_semanal(self):
        self._crear_horario([(d, time(10), time(15)) for d in ("LUNES", "MARTES", "MIERCOLES", "JUEVES")], 20)
        fila = calcular(self.source, "03/2026", [])[0]
        ultima = next(s for s in fila["semanas"] if s["fin"] == date(2026, 3, 31))
        self.assertTrue(ultima["parcial"])
        self.assertIn("S5 (30/03–31/03)", ultima["resumen"])
        self.assertEqual(ultima["por_cumplir"], 600)

    def test_semana_de_40_horas_completa_se_marca_cumplida(self):
        dias = ("LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES")
        self._crear_horario([(d, time(8), time(16)) for d in dias], 40)
        jornadas = [Jornada("00123", "DOCENTE UNO", date(2026, 3, n), time(8), time(16), time(8), time(16)) for n in range(2, 7)]
        fila = calcular(self.source, "03/2026", jornadas)[0]
        semana = next(s for s in fila["semanas"] if s["planificadas"] == 2400)
        self.assertEqual((semana["reconocidas"], semana["faltantes"], semana["estado"]), (2400, 0, "Cumple"))

    def test_semana_de_20_horas_completa_se_marca_cumplida(self):
        dias = ("LUNES", "MARTES", "MIERCOLES", "JUEVES")
        self._crear_horario([(d, time(10), time(15)) for d in dias], 20)
        jornadas = [Jornada("00123", "DOCENTE UNO", date(2026, 3, n), time(10), time(15), time(10), time(15)) for n in range(2, 6)]
        fila = calcular(self.source, "03/2026", jornadas)[0]
        semana = next(s for s in fila["semanas"] if s["planificadas"] == 1200)
        self.assertEqual((semana["por_cumplir"], semana["reconocidas"], semana["faltantes"]), (1200, 1200, 0))

    def test_resumen_semanal_muestra_cumplidas_y_con_faltantes(self):
        self._crear_horario([("LUNES", time(10), time(15))], 5)
        marca = Jornada("00123", "DOCENTE UNO", date(2026, 3, 2), time(10), time(15), time(10), time(15))
        fila = calcular(self.source, "03/2026", [marca])[0]
        estados = [s["estado"] for s in fila["semanas"] if s["planificadas"]]
        self.assertIn("Cumple", estados)
        self.assertTrue(any(estado.startswith("Faltan") for estado in estados))
        self.assertEqual(fila["faltantes"], sum(s["faltantes"] for s in fila["semanas"]) / 1440)
        self.assertNotIn("S1 (02/03–08/03)", fila["cumplimiento_semanal"])
        self.assertIn("S2 (09/03–15/03)", fila["cumplimiento_semanal"])

    def test_numeracion_semanal_es_comun_entre_docentes(self):
        libro = load_workbook(self.source)
        h = libro["HORARIOS AE"]
        h.append(["DOCENTE DOS", "LUNES", time(9), time(12), None, "00456"])
        d = libro["DEDICACION"]
        d.append(["00456", "DOCENTE DOS", "PARCIAL", 3])
        libro.save(self.source)
        filas = calcular(self.source, "03/2026", [])
        self.assertEqual(len(filas), 2)
        self.assertEqual([s["numero"] for s in filas[0]["semanas"]], [s["numero"] for s in filas[1]["semanas"]])

    def test_horario_duplicado_mantiene_horas_pendientes(self):
        self._crear_horario([("LUNES", time(8), time(12)), ("LUNES", time(13), time(17))], 8)
        fecha = date(2026, 3, 2)
        j = Jornada("00123", "DOCENTE UNO", fecha, None, None, time(8), time(17))
        fila = calcular(self.source, "03/2026", [j])[0]
        d = next(x for x in fila["diario"] if x["fecha"] == fecha)
        self.assertEqual(d["pendientes"], 480)
        self.assertEqual(d["faltantes"], 480)

    def test_totales_diarios_semanales_y_mensuales_son_coherentes(self):
        dias = ("LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES")
        self._crear_horario([(d, time(8), time(16)) for d in dias], 40)
        fechas = [date(2026, 3, n) for n in range(2, 7)]
        jornadas = [Jornada("00123", "DOCENTE UNO", f, time(8), time(16), time(8), time(16)) for f in fechas]
        filas = calcular(self.source, "03/2026", jornadas, {date(2026, 3, 4)})
        fila = filas[0]
        for key in ("planificadas", "justificadas", "por_cumplir", "registradas", "reconocidas", "adicionales", "faltantes", "pendientes"):
            self.assertEqual(sum(d[key] for d in fila["diario"]) / 1440, sum(s[key] for s in fila["semanas"]) / 1440)
        self.assertEqual(fila["planificadas"], fila["justificadas"] + fila["exigibles"])
        excedentes = sum(s["excedentes"] for s in fila["semanas"]) / 1440
        self.assertEqual(fila["exigibles"] + excedentes,
                         fila["trabajadas"] + fila["faltantes"])

    def test_turnos_solapados_no_duplifican_minutos(self):
        self._crear_horario([("LUNES", time(9), time(13)), ("LUNES", time(12), time(16))], 8)
        fila = calcular(self.source, "03/2026", [])[0]
        lunes = next(d for d in fila["diario"] if d["fecha"] == date(2026, 3, 2))
        self.assertEqual(lunes["planificadas"], 420)
        self.assertEqual(lunes["por_cumplir"], 420)

    def test_encabezados_reordenados_desplazados_y_en_filas_distintas(self):
        libro = Workbook()
        h = libro.active
        h.title = "horarios ae"
        h.append(["Plantilla de horarios"])
        h.append(["Hora salida", "Día", "Identificación", "Columna nueva", "Docente", "Hora de entrada"])
        h.append([time(15), "LUNES", "00123", "x", "DOCENTE UNO", time(10)])
        d = libro.create_sheet("Dedicación")
        d.append(["Información institucional"])
        d.append(["Horas semanales", "Nombre completo", "Tipo de dedicación", "Identificación"])
        d.append([20, "DOCENTE UNO", "MEDIO TIEMPO", "00123"])
        b = libro.create_sheet("Biométrico")
        b.append(["Datos de marcación"])
        b.append(["SCV", "Justificación", "Fecha biométrica", "Nombre completo", "Identificación", "CCV", "Observaciones"])
        b.append([None, None, date(2026, 3, 2), "DOCENTE UNO", "00123", "Autorizado jornada completa", "Permiso aprobado"])
        libro.save(self.source)
        fila = calcular(self.source, "03/2026", [])[0]
        lunes = next(x for x in fila["diario"] if x["fecha"] == date(2026, 3, 2))
        self.assertEqual((lunes["planificadas"], lunes["justificadas"], lunes["por_cumplir"]), (300, 300, 0))
        self.assertEqual(fila["semanas"][0]["estado"], "Jornada justificada")

    def test_permiso_parcial_autorizado_usa_intervalo_y_no_horas_fijas(self):
        self._crear_horario([("LUNES", time(8), time(16))], 8)
        libro = load_workbook(self.source)
        b = libro["BIOMETRICO"]
        b.append(["00123", "DOCENTE UNO", date(2026, 3, 2), "Permiso institucional", "Autorizado", None, "Permiso autorizado de 10:00 a 12:00"])
        libro.save(self.source)
        marca = Jornada("00123", "DOCENTE UNO", date(2026, 3, 2), time(8), time(16), time(8), time(16))
        fila = calcular(self.source, "03/2026", [marca])[0]
        lunes = next(x for x in fila["diario"] if x["fecha"] == date(2026, 3, 2))
        self.assertEqual((lunes["justificadas"], lunes["por_cumplir"], lunes["trabajadas_elegibles"], lunes["faltantes"]), (120, 360, 360, 0))
        self.assertIn("permiso CCV", fila["observaciones"])

    def test_estados_ccv_scv_independientes_y_agrupacion_por_tipo(self):
        self._crear_horario([("LUNES", time(8), time(16)), ("MARTES", time(8), time(16))], 16)
        libro = load_workbook(self.source)
        b = libro["BIOMETRICO"]
        b.append(["00123", "DOCENTE UNO", date(2026, 3, 2), "Permiso aprobado", "Autorizado", "Pendiente",
                  "Autorizado de 10:00 a 12:00"])
        b.append(["00123", "DOCENTE UNO", date(2026, 3, 3), "Permiso aprobado",
                  "Autorizado jornada completa", None, "Permiso de jornada completa"])
        libro.save(self.source)

        fila = calcular(self.source, "03/2026", [])[0]
        lunes = next(d for d in fila["diario"] if d["fecha"] == date(2026, 3, 2))
        self.assertEqual((lunes["justificadas_permiso"], lunes["pendientes"], lunes["faltantes"]), (120, 360, 360))
        self.assertIn("02–03/03: permiso CCV — 10:00 h justificadas", fila["observaciones"])
        self.assertIn("02/03: permiso SCV pendiente de validación", fila["observaciones"])
        self.assertNotIn("permiso SCV —", fila["observaciones"])
        self.assertEqual(fila["observaciones"].count("permiso SCV pendiente"), 1)
        self.assertNotIn("?", fila["observaciones"])
        self.assertNotIn("Permiso permiso", fila["observaciones"])

    def test_certificado_medico_y_no_exposicion_de_detalle_fuente(self):
        self._crear_horario([("LUNES", time(8), time(16))], 8)
        libro = load_workbook(self.source)
        libro["BIOMETRICO"].append([
            "00123", "DOCENTE UNO", date(2026, 3, 2), None, None, None,
            "Certificado médico aprobado de jornada completa; diagnóstico reservado",
        ])
        libro.save(self.source)

        fila = calcular(self.source, "03/2026", [])[0]
        lunes = next(d for d in fila["diario"] if d["fecha"] == date(2026, 3, 2))
        self.assertEqual((lunes["justificadas_permiso"], lunes["por_cumplir"]), (480, 0))
        self.assertIn("permiso certificado médico", fila["observaciones"])
        self.assertNotIn("diagnóstico reservado", fila["observaciones"])

    def test_identificacion_se_recupera_desde_dedicacion(self):
        libro = Workbook()
        horarios = libro.active
        horarios.title = "HORARIOS AE"
        horarios.append(["Docente", "Dia", "Hora de entrada", "Hora de salida", "Feriados"])
        horarios.append(["DOCENTE UNO", "LUNES", time(10), time(15), None])
        dedicacion = libro.create_sheet("DEDICACION")
        dedicacion.append(["Identificacion", "Apellidos y nombres", "Descripcion", "Horas devengar"])
        dedicacion.append(["00123", "DOCENTE UNO", "MEDIO TIEMPO", 5])
        biometrico = libro.create_sheet("BIOMETRICO")
        biometrico.append(["Cedula", "Apellidos y nombres", "Fecha", "Observaciones", "CCV", "SCV", "Justificacion"])
        libro.save(self.source)

        fila = calcular(self.source, "03/2026", [])[0]
        self.assertEqual(fila["identificacion"], "00123")

    def test_todos_los_horarios_vacios_son_no_evaluables_con_dedicacion(self):
        turnos = [(dia, None, None) for dia in ("LUNES", "MARTES", "MIERCOLES")]
        self._crear_docentes([("00123", "SIN ASIGNACION", turnos, 12)])

        fila = calcular(self.source, "03/2026", [])[0]
        self.assertTrue(fila["revisar"])
        self.assertIn("No tiene horario asignado", fila["observaciones"])
        self.assertEqual(fila["cumplimiento_semanal"], "No evaluable.")
        self.assertIsNone(fila["faltantes"])
        self.assertIn("JORNADA", fila["dedicacion"])

    def test_horario_valido_y_dias_libres_no_incluyen_al_docente(self):
        turnos = [("LUNES", time(8), time(12)), ("MARTES", None, None)]
        self._crear_docentes([("00123", "CON DIA LIBRE", turnos, 4)])
        jornadas = [
            Jornada("00123", "CON DIA LIBRE", date(2026, 3, 2), time(8), time(12), time(8), time(12)),
            Jornada("00123", "CON DIA LIBRE", date(2026, 3, 9), time(8), time(12), time(8), time(12)),
            Jornada("00123", "CON DIA LIBRE", date(2026, 3, 16), time(8), time(12), time(8), time(12)),
            Jornada("00123", "CON DIA LIBRE", date(2026, 3, 23), time(8), time(12), time(8), time(12)),
            Jornada("00123", "CON DIA LIBRE", date(2026, 3, 30), time(8), time(12), time(8), time(12)),
        ]

        fila = calcular(self.source, "03/2026", jornadas)[0]
        self.assertFalse(fila["revisar"])
        self.assertNotIn("No tiene horario asignado", fila["observaciones"])

    def test_horarios_completamente_invalidos_se_muestran_no_evaluables(self):
        turnos = [("LUNES", "INVALIDA", time(12)), ("MARTES", time(8), "INVALIDA")]
        self._crear_docentes([("00123", "HORARIO INVALIDO", turnos, 8)])

        fila = calcular(self.source, "03/2026", [])[0]
        self.assertTrue(fila["revisar"])
        self.assertIn("Horario incompleto o inválido", fila["observaciones"])
        self.assertIn("Sin horario válido", fila["observaciones"])
        self.assertEqual(fila["cumplimiento_semanal"], "No evaluable.")
        self.assertIsNone(fila["faltantes"])

    def test_docente_no_evaluable_se_incluye_obligatoriamente_en_excel(self):
        self._crear_docentes([("00123", "NO EVALUABLE", [("LUNES", None, None)], 8)])
        fila = calcular(self.source, "03/2026", [])[0]
        salida = Path(self.tmp.name) / "no_evaluable_v62.xlsx"
        exportar(salida, "03/2026", {
            "Marcaciones": [], "Atrasos": [], "Salidas anticipadas": [], "Horas extra": [],
        }, [fila])

        libro = load_workbook(salida)
        hoja = libro["Cumplimiento de horas"]
        self.assertEqual(hoja["B6"].value, "NO EVALUABLE")
        self.assertEqual(hoja["H6"].value, "No evaluable.")
        libro.close()

    def test_ceros_resueltos_desde_dedicacion_eliminan_conflicto(self):
        self._crear_docentes([("123456789", "DOCENTE CEROS", [("LUNES", time(8), time(12))], 4)])
        libro = load_workbook(self.source)
        dedicacion = libro["DEDICACION"]
        dedicacion["A2"] = "0123456789"
        libro.save(self.source)

        jornadas = [
            Jornada("0123456789", "DOCENTE CEROS", date(2026, 3, 2), time(8), time(12), time(8), time(12)),
            Jornada("0123456789", "DOCENTE CEROS", date(2026, 3, 9), time(8), time(12), time(8), time(12)),
            Jornada("0123456789", "DOCENTE CEROS", date(2026, 3, 16), time(8), time(12), time(8), time(12)),
            Jornada("0123456789", "DOCENTE CEROS", date(2026, 3, 23), time(8), time(12), time(8), time(12)),
            Jornada("0123456789", "DOCENTE CEROS", date(2026, 3, 30), time(8), time(12), time(8), time(12)),
        ]
        fila = calcular(self.source, "03/2026", jornadas)[0]
        self.assertEqual(fila["identificacion"], "0123456789")
        self.assertNotIn("Identificación en conflicto", fila["observaciones"])
        self.assertFalse(fila["revisar"])

    def test_nueve_digitos_sin_respaldo_no_agrega_cero(self):
        self._crear_docentes([("123456789", "SIN RESPALDO", [("LUNES", time(8), time(12))], 4)])
        fila = calcular(self.source, "03/2026", [])[0]
        self.assertEqual(fila["identificacion"], "123456789")

    def test_equivalencias_por_ceros_requieren_nombre_normalizado(self):
        self._crear_docentes([
            ("123", "PERSONA UNO", [("LUNES", time(8), time(12))], 4),
        ])
        libro = load_workbook(self.source)
        dedicacion = libro["DEDICACION"]
        dedicacion["A2"] = "0123"
        dedicacion["B2"] = "PERSONA DOS"
        libro.save(self.source)

        fila = calcular(self.source, "03/2026", [])[0]
        self.assertEqual(fila["identificacion"], "123")
        self.assertIn("Identificación en conflicto", fila["observaciones"])

    def test_identificaciones_ambiguas_o_duplicadas_generan_conflicto(self):
        self._crear_docentes([("", "PERSONA AMBIGUA", [("LUNES", time(8), time(12))], 4)])
        libro = load_workbook(self.source)
        dedicacion = libro["DEDICACION"]
        dedicacion["A2"] = "123"
        dedicacion.append(["456", "PERSONA AMBIGUA", "JORNADA", 4])
        libro.save(self.source)

        fila = calcular(self.source, "03/2026", [])[0]
        self.assertIn("Identificación en conflicto", fila["observaciones"])

    def test_excel_conserva_ceros_iniciales_en_identificacion(self):
        self._crear_docentes([("0123456789", "CEROS EXCEL", [("LUNES", time(8), time(16))], 8)])
        fila = calcular(self.source, "03/2026", [])[0]
        salida = Path(self.tmp.name) / "ceros.xlsx"
        exportar(salida, "03/2026", {
            "Marcaciones": [], "Atrasos": [], "Salidas anticipadas": [], "Horas extra": [],
        }, [fila])

        libro = load_workbook(salida)
        celda = libro["Cumplimiento de horas"]["A6"]
        self.assertEqual(celda.value, "0123456789")
        self.assertEqual(celda.number_format, "@")
        libro.close()

    def test_resumen_coherente_despues_del_filtro_v62(self):
        self._crear_docentes([
            ("00123", "LIMPIO", [("LUNES", time(8), time(12))], 4),
            ("00124", "NO EVALUABLE", [("MARTES", None, None)], 4),
        ])
        jornadas = [
            Jornada("00123", "LIMPIO", date(2026, 3, 2), time(8), time(12), time(8), time(12)),
            Jornada("00123", "LIMPIO", date(2026, 3, 9), time(8), time(12), time(8), time(12)),
            Jornada("00123", "LIMPIO", date(2026, 3, 16), time(8), time(12), time(8), time(12)),
            Jornada("00123", "LIMPIO", date(2026, 3, 23), time(8), time(12), time(8), time(12)),
            Jornada("00123", "LIMPIO", date(2026, 3, 30), time(8), time(12), time(8), time(12)),
        ]
        filas = calcular(self.source, "03/2026", jornadas)
        salida = Path(self.tmp.name) / "resumen_v62.xlsx"
        exportar(salida, "03/2026", {
            "Marcaciones": [], "Atrasos": [], "Salidas anticipadas": [], "Horas extra": [],
        }, filas)

        libro = load_workbook(salida)
        hoja = libro["Cumplimiento de horas"]
        self.assertEqual(hoja["A2"].value,
                         "Docentes analizados: 2 | Sin novedades: 1 | Con novedades: 1.")
        mostrados = sum(
            1 for numero in range(6, hoja.max_row + 1)
            if hoja.cell(numero, 2).value
        )
        self.assertEqual(mostrados, 1)
        libro.close()

    def test_dia_libre_con_horario_vacio_no_genera_inconsistencia(self):
        libro = Workbook()
        horarios = libro.active
        horarios.title = "HORARIOS AE"
        horarios.append(["Docente", "Dia", "Hora de entrada", "Hora de salida", "Feriados", "Cedula"])
        horarios.append(["DOCENTE UNO", "LUNES", None, None, None, "00123"])
        dedicacion = libro.create_sheet("DEDICACION")
        dedicacion.append(["Identificacion", "Apellidos y nombres", "Descripcion", "Horas devengar"])
        dedicacion.append(["00123", "DOCENTE UNO", "JORNADA", 40])
        biometrico = libro.create_sheet("BIOMETRICO")
        biometrico.append(["Cedula", "Apellidos y nombres", "Fecha", "Observaciones", "CCV", "SCV", "Justificacion"])
        libro.save(self.source)

        fila = calcular(self.source, "03/2026", [])[0]
        lunes = next(d for d in fila["diario"] if d["fecha"] == date(2026, 3, 2))
        self.assertEqual((lunes["planificadas"], lunes["faltantes"]), (0, 0))
        self.assertIn("No tiene horario asignado", fila["observaciones"])
        self.assertTrue(fila["revisar"])

    def test_una_hora_vacia_o_invalida_genera_novedad_y_no_es_dia_libre(self):
        libro = Workbook()
        horarios = libro.active
        horarios.title = "HORARIOS AE"
        horarios.append(["Docente", "Dia", "Hora de entrada", "Hora de salida", "Feriados", "Cedula"])
        horarios.append(["DOCENTE UNO", "LUNES", time(8), None, None, "00123"])
        horarios.append(["DOCENTE UNO", "MARTES", "INVALIDA", time(12), None, "00123"])
        dedicacion = libro.create_sheet("DEDICACION")
        dedicacion.append(["Identificacion", "Apellidos y nombres", "Descripcion", "Horas devengar"])
        dedicacion.append(["00123", "DOCENTE UNO", "JORNADA", 8])
        biometrico = libro.create_sheet("BIOMETRICO")
        biometrico.append(["Cedula", "Apellidos y nombres", "Fecha", "Observaciones", "CCV", "SCV", "Justificacion"])
        libro.save(self.source)

        fila = calcular(self.source, "03/2026", [])[0]
        self.assertTrue(fila["revisar"])
        self.assertIn("Horario incompleto o inválido", fila["observaciones"])
        self.assertTrue(fila["faltantes"] is None or fila["faltantes"] >= 0)

    def test_diferencia_sin_marcaciones_falta_entrada_y_falta_salida(self):
        self._crear_horario([("LUNES", time(8), time(12))], 4)
        fechas = (date(2026, 3, 2), date(2026, 3, 9), date(2026, 3, 16))
        jornadas = [
            Jornada("00123", "DOCENTE UNO", fechas[1], time(8), time(12), time(8), None),
            Jornada("00123", "DOCENTE UNO", fechas[2], time(8), time(12), None, time(12)),
        ]

        fila = calcular(self.source, "03/2026", jornadas)[0]
        observaciones = fila["observaciones"].lower()
        self.assertIn("sin marcaciones", observaciones)
        self.assertIn("falta entrada", observaciones)
        self.assertIn("falta salida", observaciones)

    def test_ceros_iniciales_desde_dedicacion_solo_con_coincidencia_inequivoca(self):
        libro = Workbook()
        horarios = libro.active
        horarios.title = "HORARIOS AE"
        horarios.append(["Docente", "Dia", "Hora de entrada", "Hora de salida", "Feriados", "Cedula"])
        horarios.append(["DOCENTE UNO", "LUNES", time(8), time(12), None, None])
        dedicacion = libro.create_sheet("DEDICACION")
        dedicacion.append(["Identificacion", "Apellidos y nombres", "Descripcion", "Horas devengar"])
        dedicacion.append(["00123456789", "DOCENTE UNO", "JORNADA", 4])
        dedicacion.append(["00987654321", "OTRO DOCENTE", "JORNADA", 40])
        biometrico = libro.create_sheet("BIOMETRICO")
        biometrico.append(["Cedula", "Apellidos y nombres", "Fecha", "Observaciones", "CCV", "SCV", "Justificacion"])
        libro.save(self.source)

        fila = calcular(self.source, "03/2026", [])[0]
        self.assertEqual(fila["identificacion"], "00123456789")

    def test_no_duplica_permisos_pendientes_en_observaciones(self):
        self._crear_horario([("LUNES", time(8), time(16))], 8)
        libro = load_workbook(self.source)
        libro["BIOMETRICO"].append([
            "00123", "DOCENTE UNO", date(2026, 3, 2),
            "Permiso solicitado", "Pendiente", None, "Permiso pendiente",
        ])
        libro.save(self.source)

        fila = calcular(self.source, "03/2026", [])[0]
        self.assertNotIn("permiso permiso", fila["observaciones"].lower())
        self.assertNotIn("permiso individual pendiente", fila["observaciones"].lower())
        self.assertIn("permiso ccv pendiente de validación", fila["observaciones"].lower())

    def test_encabezado_cumplimiento_incluye_periodo_seleccionado(self):
        self._crear_horario([("LUNES", time(8), time(12))], 4)
        filas = calcular(self.source, "09/2026", [])
        salida = Path(self.tmp.name) / "periodo_v61.xlsx"
        exportar(salida, "09/2026", {
            "Marcaciones": [], "Atrasos": [], "Salidas anticipadas": [], "Horas extra": [],
        }, filas)

        libro = load_workbook(salida)
        hoja = libro["Cumplimiento de horas"]
        self.assertIn("09/2026", hoja["A1"].value)
        self.assertIn("NOVEDADES DE CUMPLIMIENTO DE HORAS DOCENTES", hoja["A1"].value)
        libro.close()

    def test_permiso_ambiguo_queda_pendiente_y_no_reduce_el_faltante_v6(self):
        self._crear_horario([("LUNES", time(8), time(16))], 8)
        libro = load_workbook(self.source)
        libro["BIOMETRICO"].append(["00123", "DOCENTE UNO", date(2026, 3, 2), "Permiso solicitado", "X", None, None])
        libro.save(self.source)
        fila = calcular(self.source, "03/2026", [])[0]
        lunes = next(x for x in fila["diario"] if x["fecha"] == date(2026, 3, 2))
        self.assertEqual((lunes["pendientes"], lunes["faltantes"]), (480, 480))

    def test_cambio_de_horario_informativo_no_crea_permiso_pendiente(self):
        self._crear_horario([("LUNES", time(8), time(16))], 8)
        libro = load_workbook(self.source)
        libro["BIOMETRICO"].append(["00123", "DOCENTE UNO", date(2026, 3, 2),
                                     "CAMBIO DE HORARIO DE LUNES A JUEVES", None, None, None])
        libro.save(self.source)
        fila = calcular(self.source, "03/2026", [])[0]
        lunes = next(x for x in fila["diario"] if x["fecha"] == date(2026, 3, 2))
        self.assertEqual((lunes["pendientes"], lunes["faltantes"]), (0, 480))
        self.assertNotIn("permiso individual", fila["observaciones"].lower())

    def test_permisos_scv_consecutivos_se_agrupan_sin_duplicar_duracion(self):
        dias = ("LUNES", "MARTES", "MIERCOLES")
        self._crear_horario([(dia, time(8), time(16)) for dia in dias], 24)
        libro = load_workbook(self.source)
        b = libro["BIOMETRICO"]
        for numero in range(2, 5):
            b.append(["00123", "DOCENTE UNO", date(2026, 3, numero), "Permiso aprobado", None,
                      "Aprobado jornada completa", "Permiso de jornada completa"])
        libro.save(self.source)
        fila = calcular(self.source, "03/2026", [])[0]
        self.assertEqual(fila["justificadas"], 24 / 24)
        self.assertIn("02–04/03: permiso SCV — 24:00 h justificadas", fila["observaciones"])
        self.assertTrue(all(d["faltantes"] == 0 for d in fila["diario"] if d["fecha"].day in (2, 3, 4)))

    def test_encabezado_duplicado_no_adivina_columna_de_permiso(self):
        self._crear_horario([("LUNES", time(8), time(16))], 8)
        libro = load_workbook(self.source)
        libro["BIOMETRICO"].append(["Cedula", "Nombre completo", "Fecha", "CCV", "CCV"])
        libro.save(self.source)
        with self.assertRaisesRegex(ValueError, "duplicados o ambiguos"):
            calcular(self.source, "03/2026", [])

    def test_ejecuciones_consecutivas_no_reutilizan_dedicacion_anterior(self):
        self._crear_horario([("LUNES", time(10), time(15))], 5)
        primero = calcular(self.source, "03/2026", [])[0]
        self._crear_horario([("LUNES", time(10), time(14))], 4)
        segundo = calcular(self.source, "03/2026", [])[0]
        self.assertEqual(primero["horas_semanales"], 5 / 24)
        self.assertEqual(segundo["horas_semanales"], 4 / 24)

    def test_cedula_unifica_variantes_de_nombre_en_horarios(self):
        libro = Workbook()
        h = libro.active
        h.title = "HORARIOS AE"
        h.append(["Docente", "Dia", "Hora de entrada", "Hora de salida", "Feriados", "Cedula"])
        h.append(["DOCENTE UNO", "LUNES", time(10), time(15), None, "00123"])
        h.append(["DOCENTE VARIANTE", "MARTES", time(10), time(15), None, "00123"])
        d = libro.create_sheet("DEDICACION")
        d.append(["Identificación", "Apellidos y nombres", "Descripción", "Horas devengar"])
        d.append(["00123", "DOCENTE UNO", "JORNADA", 10])
        b = libro.create_sheet("BIOMETRICO")
        b.append(["Cedula", "Apellidos y nombres", "Fecha", "Observaciones", "CCV", "SCV", "Justificacion"])
        libro.save(self.source)
        filas = calcular(self.source, "03/2026", [])
        self.assertEqual(len(filas), 1)
        self.assertEqual(filas[0]["identificacion"], "00123")
        self.assertEqual(filas[0]["planificadas"], 50 / 24)

    def test_inspeccion_detecta_automaticamente_las_tres_pestanas(self):
        libro = Workbook()
        bio = libro.active
        bio.title = "TIMBRADAS"
        bio.append(["Cedula", "Apellidos y nombres", "Fecha", "Marc/Ent", "Marc/Sal"])
        horarios = libro.create_sheet("CRONOGRAMA")
        horarios.append(["Docente", "Dia", "Hora de entrada", "Hora de salida"])
        dedicacion = libro.create_sheet("CARGA DOCENTE")
        dedicacion.append(["Identificacion", "Apellidos y nombres", "Descripcion", "Horas devengar"])
        libro.save(self.source)

        inspeccion = inspeccionar_libro(self.source)
        compatibles = inspeccion["compatibles"]
        self.assertEqual(compatibles["dedicacion"]["CARGA DOCENTE"]["faltantes"], ())
        self.assertEqual(compatibles["horarios"]["CRONOGRAMA"]["faltantes"], ())
        self.assertEqual(compatibles["biometrico"]["TIMBRADAS"]["faltantes"], ())

    def test_seleccion_manual_dedicacion_con_nombre_diferente(self):
        libro = Workbook()
        h = libro.active
        h.title = "HORARIOS PERSONALIZADOS"
        h.append(["Docente", "Dia", "Hora de entrada", "Hora de salida", "Cedula"])
        h.append(["DOCENTE UNO", "LUNES", time(8), time(12), "00123"])
        d = libro.create_sheet("CARGA DOCENTE")
        d.append(["Identificacion", "Apellidos y nombres", "Descripcion", "Horas devengar"])
        d.append(["00123", "DOCENTE UNO", "JORNADA", 4])
        b = libro.create_sheet("TIMBRADAS"
)
        b.append(["Cedula", "Apellidos y nombres", "Fecha", "Marc/Ent", "Marc/Sal", "Observaciones", "CCV", "SCV", "Justificacion"])
        b.append(["00123", "DOCENTE UNO", date(2026, 3, 2), time(8), time(12), None, None, None, None])
        libro.save(self.source)

        jornadas = cargar(
            self.source, "03/2026",
            hoja_biometrico="TIMBRADAS",
            hoja_horarios="HORARIOS PERSONALIZADOS",
        )
        fila = calcular(
            self.source, "03/2026", jornadas,
            hoja_horarios="HORARIOS PERSONALIZADOS",
            hoja_biometrico="TIMBRADAS",
            hoja_dedicacion="CARGA DOCENTE",
        )[0]
        self.assertEqual(fila["identificacion"], "00123")
        self.assertIn("JORNADA", fila["dedicacion"])

    def test_archivo_sin_dedicacion_no_inventa_cumplimiento(self):
        libro = Workbook()
        h = libro.active
        h.title = "HORARIOS AE"
        h.append(["Docente", "Dia", "Hora de entrada", "Hora de salida", "Cedula"])
        h.append(["DOCENTE UNO", "LUNES", time(8), time(12), "00123"])
        b = libro.create_sheet("BIOMETRICO")
        b.append(["Cedula", "Apellidos y nombres", "Fecha"])
        libro.save(self.source)

        inspeccion = inspeccionar_libro(self.source)
        self.assertFalse(any(
            not info["faltantes"]
            for info in inspeccion["compatibles"]["dedicacion"].values()
        ))
        with self.assertRaisesRegex(ValueError, "No existe la pestaña DEDICACION"):
            calcular(
                self.source, "03/2026", [],
                hoja_horarios="HORARIOS AE",
                hoja_biometrico="BIOMETRICO",
                hoja_dedicacion="CARGA DOCENTE",
            )

    def test_lector_acepta_aliases_columnas_reordenadas_y_opcionales_ausentes(self):
        libro = Workbook()
        bio = libro.active
        bio.title = "Biométrico"
        bio.append(["Reporte de marcaciones"])
        bio.append(["Fecha", "Nombre completo", "Identificación", "Salida", "Entrada"])
        bio.append([date(2026, 3, 2), "DOCENTE UNO", "00123", time(15), time(10)])
        bio["C3"] = 123
        bio["C3"].number_format = "00000"
        horarios = libro.create_sheet("Horarios AE")
        horarios.append(["Hora de salida", "Docente", "Día", "Hora de entrada", "Cédula"])
        horarios.append([time(15), "DOCENTE UNO", "LUNES", time(10), "00123"])
        horarios["E2"] = 123
        horarios["E2"].number_format = "00000"
        libro.save(self.source)
        jornadas = cargar(self.source, "03/2026")
        self.assertEqual(len(jornadas), 5)
        self.assertEqual((jornadas[0].cedula, jornadas[0].entrada_real, jornadas[0].salida_real), ("00123", time(10), time(15)))
        filas = generar(jornadas)
        self.assertEqual(set(filas), {"Marcaciones", "Atrasos", "Salidas anticipadas", "Horas extra"})

    def test_plantilla_ayuda_genera_fuentes_compatibles(self):
        ruta = Path(self.tmp.name) / "plantilla_ayuda.xlsx"
        generar_plantilla_ayuda(ruta)
        inspeccion = inspeccionar_libro(ruta)
        libro = load_workbook(ruta)
        self.assertEqual(set(libro.sheetnames), {"BIOMETRICO", "HORARIOS AE", "DEDICACION"})
        libro.close()
        for rol in ("biometrico", "horarios", "dedicacion"):
            self.assertTrue(any(
                not datos["faltantes"]
                for datos in inspeccion["compatibles"][rol].values()
            ))
        jornadas = cargar(ruta, "03/2026")
        filas = calcular(
            ruta, "03/2026", jornadas,
            hoja_horarios="HORARIOS AE",
            hoja_biometrico="BIOMETRICO",
            hoja_dedicacion="DEDICACION",
        )
        self.assertTrue(filas)

    def test_plantilla_horas_semanales_contiene_las_tres_hojas_requeridas(self):
        ruta = Path(self.tmp.name) / "plantilla_horas_semanales.xlsx"
        generar_plantilla_semanal(ruta)
        inspeccion = horas_semanales.inspeccionar_hojas(ruta)
        self.assertEqual(
            inspeccion["sugerencias"],
            {
                "biometrico": "BIOMETRICO",
                "docentes": "DOCENTES",
                "devengar": "DEVENGAR",
            },
        )

    def test_plantilla_ayuda_conserva_marcaciones_incompletas(self):
        ruta = Path(self.tmp.name) / "plantilla_ayuda_incompleta.xlsx"
        generar_plantilla_ayuda(ruta)
        libro = load_workbook(ruta)
        hoja = libro["BIOMETRICO"]
        filas = list(hoja.iter_rows(min_row=2, values_only=True))
        self.assertEqual(len(filas), 4)
        self.assertEqual((filas[1][3], filas[1][4]), (time(8), None))
        self.assertEqual((filas[2][3], filas[2][4]), (None, time(16)))
        self.assertEqual((filas[3][3], filas[3][4]), (None, None))
        libro.close()

    def test_suspension_anterior_a_entrada_suprime_incidencias(self):
        fecha = date(2026, 3, 18)
        jornadas = [Jornada("00123", "DOCENTE UNO", fecha, time(13), time(21), time(12, 38), time(13, 35))]
        filas = generar(jornadas, salidas_excepcionales={fecha: time(12)})
        self.assertEqual(filas["Marcaciones"], [])
        self.assertEqual(filas["Atrasos"], [])
        self.assertEqual(filas["Salidas anticipadas"], [])

    def test_suspension_igual_a_entrada_suprime_incidencias(self):
        fecha = date(2026, 3, 18)
        jornadas = [Jornada("00123", "DOCENTE UNO", fecha, time(12), time(20), time(12), time(13, 30))]
        filas = generar(jornadas, salidas_excepcionales={fecha: time(12)})
        self.assertEqual(filas["Marcaciones"], [])
        self.assertEqual(filas["Atrasos"], [])
        self.assertEqual(filas["Salidas anticipadas"], [])

    def test_suspension_sin_marcaciones_no_reporta_faltantes(self):
        fecha = date(2026, 3, 18)
        jornadas = [Jornada("00123", "DOCENTE UNO", fecha, time(15), time(21), None, None)]
        filas = generar(jornadas, salidas_excepcionales={fecha: time(12)})
        self.assertEqual(filas["Marcaciones"], [])
        self.assertEqual(filas["Atrasos"], [])
        self.assertEqual(filas["Salidas anticipadas"], [])

    def test_suspension_parcial_sin_marcaciones_conserva_faltantes(self):
        fecha = date(2026, 3, 18)
        jornadas = [Jornada("00123", "DOCENTE UNO", fecha, time(7), time(15), None, None)]
        filas = generar(jornadas, salidas_excepcionales={fecha: time(12)})
        self.assertEqual(len(filas["Marcaciones"]), 1)
        self.assertIn("Sin entrada ni salida", filas["Marcaciones"][0]["detalle_timbres_faltantes"][0])

    def test_suspension_parcial_calcula_atraso_y_salida_anticipada_reales(self):
        fecha = date(2026, 3, 18)
        jornadas = [Jornada("00123", "DOCENTE UNO", fecha, time(8), time(16), time(8, 10), time(11, 30))]
        filas = generar(jornadas, salidas_excepcionales={fecha: time(12)})
        self.assertEqual(filas["Atrasos"][0]["total_minutos"], 10)
        self.assertEqual(filas["Salidas anticipadas"][0]["total_minutos"], 30)

    def test_salida_habitual_igual_al_cierre_no_genera_incidencia(self):
        fecha = date(2026, 3, 18)
        jornadas = [Jornada("00123", "DOCENTE UNO", fecha, time(8), time(12), time(8), time(12))]
        filas = generar(jornadas, salidas_excepcionales={fecha: time(12)})
        self.assertEqual(filas["Marcaciones"], [])
        self.assertEqual(filas["Atrasos"], [])
        self.assertEqual(filas["Salidas anticipadas"], [])

    def test_salida_real_igual_al_cierre_no_genera_salida_anticipada(self):
        fecha = date(2026, 3, 18)
        jornadas = [Jornada("00123", "DOCENTE UNO", fecha, time(8), time(16), time(8), time(13, 30))]
        filas = generar(jornadas, salidas_excepcionales={fecha: time(13, 30)})
        self.assertEqual(filas["Salidas anticipadas"], [])

    def test_salida_habitual_anterior_al_cierre_conserva_horario_original(self):
        fecha = date(2026, 3, 18)
        jornadas = [Jornada("00123", "DOCENTE UNO", fecha, time(8), time(12), time(8), time(12))]
        filas = generar(jornadas, salidas_excepcionales={fecha: time(13, 30)})
        self.assertEqual(filas["Marcaciones"], [])
        self.assertEqual(filas["Atrasos"], [])
        self.assertEqual(filas["Salidas anticipadas"], [])

    def test_fecha_excluida_prioriza_salida_excepcional(self):
        fecha = date(2026, 3, 18)
        jornadas = [Jornada("00123", "DOCENTE UNO", fecha, time(8), time(16), None, None)]
        filas = generar(jornadas, {fecha}, {fecha: time(12)})
        self.assertEqual(filas["Marcaciones"], [])
        self.assertEqual(filas["Atrasos"], [])
        self.assertEqual(filas["Salidas anticipadas"], [])

    def test_suspension_completa_con_entrada_tardia_suprime_atraso(self):
        fecha = date(2026, 3, 18)
        jornadas = [Jornada("00123", "DOCENTE UNO", fecha, time(12), time(20), time(12, 23), time(13))]
        filas = generar(jornadas, salidas_excepcionales={fecha: time(12)})
        self.assertEqual(filas["Atrasos"], [])

    def test_suspension_parcial_con_salida_vacia_conserva_falta_salida(self):
        fecha = date(2026, 3, 18)
        jornadas = [Jornada("00123", "DOCENTE UNO", fecha, time(8), time(16), time(8), None)]
        filas = generar(jornadas, salidas_excepcionales={fecha: time(12)})
        self.assertEqual(len(filas["Marcaciones"]), 1)
        self.assertIn("Sin salida", filas["Marcaciones"][0]["detalle_timbres_faltantes"][0])

    def test_dia_sin_excepciones_conserva_resultados_habituales(self):
        fecha = date(2026, 3, 18)
        normal = Jornada("00123", "DOCENTE UNO", fecha, time(8), time(16), time(8, 10), time(15, 30))
        filas = generar([normal])
        self.assertEqual(filas["Atrasos"][0]["total_minutos"], 10)
        self.assertEqual(filas["Salidas anticipadas"][0]["total_minutos"], 30)

    def test_multiple_excepciones_fechas_distintas_y_horarios_invalidos(self):
        fecha_uno = date(2026, 3, 17)
        fecha_dos = date(2026, 3, 18)
        jornadas = [
            Jornada("00123", "DOCENTE UNO", fecha_uno, time(13), time(21), None, None),
            Jornada("00123", "DOCENTE UNO", fecha_dos, time(8), time(16), time(8, 5), time(11, 30)),
            Jornada("00123", "DOCENTE UNO", date(2026, 3, 19), None, None, None, None),
        ]
        cierres = {fecha_uno: time(12), fecha_dos: time(12), date(2026, 3, 19): time(12)}
        filas = generar(jornadas, salidas_excepcionales=cierres)
        self.assertEqual(filas["Marcaciones"], [])
        self.assertEqual(filas["Atrasos"][0]["total_minutos"], 5)
        self.assertEqual(filas["Salidas anticipadas"][0]["total_minutos"], 30)

    def test_las_cuatro_hojas_existentes_no_cambian(self):
        filas = {
            "Marcaciones": [{"cedula": "00123", "nombre": "DOCENTE UNO",
                             "dias_con_timbres_faltantes": 1,
                             "detalle_timbres_faltantes": ["02/03/2026: falta entrada"],
                             "casos_revision": []}],
            "Atrasos": [{"cedula": "00123", "nombre": "DOCENTE UNO", "total_minutos": 15, "observaciones": ["02/03/2026: 15 min de atraso"]}],
            "Salidas anticipadas": [],
            "Horas extra": [],
        }
        base, nueva = Path(self.tmp.name) / "base.xlsx", Path(self.tmp.name) / "nueva.xlsx"
        exportar(base, "03/2026", filas)
        exportar(nueva, "03/2026", filas, [{"identificacion": "00123", "nombre": "DOCENTE UNO",
                 "descripcion": "MEDIO TIEMPO", "horas_semanales": 20 / 24,
                 "planificadas": 90 / 24, "justificadas": 0, "exigibles": 90 / 24,
                 "trabajadas": 0, "faltantes": 90 / 24, "observaciones": "Prueba",
                 "revisar": True}])

        def snapshot(path):
            libro = load_workbook(path)
            resultado = {}
            for nombre in ("Marcaciones", "Atrasos", "Salidas anticipadas", "Horas extra"):
                hoja = libro[nombre]
                resultado[nombre] = (
                    tuple(tuple(c.value for c in fila) for fila in hoja.iter_rows()),
                    tuple((c.coordinate, c.style_id, c.number_format) for fila in hoja.iter_rows() for c in fila),
                    tuple((k, v.width) for k, v in hoja.column_dimensions.items()),
                    tuple((k, v.height) for k, v in hoja.row_dimensions.items()),
                    tuple(str(r) for r in hoja.merged_cells.ranges),
                    hoja.freeze_panes,
                    tuple(hoja.tables),
                )
            libro.close()
            return resultado

        self.assertEqual(snapshot(base), snapshot(nueva))
        libro = load_workbook(nueva)
        self.assertEqual(libro.sheetnames[-1], "Cumplimiento de horas")
        cumplimiento = libro["Cumplimiento de horas"]
        self.assertEqual(cumplimiento["E5"].value, "Horas por cumplir")
        self.assertEqual(cumplimiento["H5"].value, "Novedades semanales")
        self.assertEqual(cumplimiento.max_column, 9)
        self.assertEqual(cumplimiento.freeze_panes, "C6")
        libro.close()


if __name__ == "__main__":
    unittest.main()
