import tempfile
import unittest
from datetime import date, time
from pathlib import Path

from openpyxl import Workbook, load_workbook

from control_biometrico.analisis.cumplimiento_horas import calcular
from control_biometrico.aplicacion import horas_semanales
from control_biometrico.aplicacion.servicio import generar
from control_biometrico.infraestructura.lector_excel import cargar, inspeccionar_libro
from control_biometrico.infraestructura.reporte import exportar as exportar_completo


_DOCENTES = (
    ("00123", "Ana Pérez"),
    ("00456", "Luis Mora"),
    ("00789", "Eva Díaz"),
)
_ENCABEZADOS_BIOMETRICO = (
    "Notas",
    "9. Observaciones",
    "7. Fecha",
    "8. Marc/Ent",
    "4. Cedula",
    "3. Apellidos y nombres",
    "9. Marc/Sal",
    "CCV",
    "SCV",
    "10. Justificacion",
)


def _libro_equivalente(ruta, agrupado):
    libro = Workbook()
    biometrico = libro.active
    biometrico.title = "BIOMETRICO"
    biometrico.append(["Registros de asistencia"])
    biometrico.append([])
    biometrico.append(_ENCABEZADOS_BIOMETRICO)

    registros = (
        (123, "Ana Pérez", date(2030, 3, 2), time(8), time(16), "Registro Ana", None, None, ""),
        (123, "Ana Pérez", date(2030, 3, 3), time(8), None, "Falta salida", None,
         "AUTORIZADO JORNADA COMPLETA", "SCV autorizado para jornada completa"),
        (None, None, date(2030, 4, 30), time(0), time(23), "TOTAL HORAS MES", None, None, ""),
        (None, None, date(2030, 3, 4), time(8), time(17), "Registro sin identidad", None, None, ""),
        (456, "Luis Mora", date(2030, 3, 4), time(9), time(17), "Cambio docente", None, None, ""),
        (456, "Luis Mora", date(2030, 3, 5), None, time(16), "Falta entrada", "PENDIENTE", None,
         "Permiso pendiente"),
        (None, None, date(2030, 4, 30), time(0), time(23), "TOTAL HORAS MES", None, None, ""),
        (None, None, date(2030, 3, 6), time(8), time(17), "Registro fuera de bloque", None, None, ""),
        (789, "Eva Díaz", date(2030, 3, 6), time(8), time(17), "Bloque final", None, None, ""),
        (None, None, date(2030, 4, 30), time(0), time(23), "TOTAL HORAS MES", None, None, ""),
        (None, None, date(2030, 3, 7), time(8), time(17), "Registro posterior al total", None, None, ""),
    )
    indice = {nombre: columna for columna, nombre in enumerate(_ENCABEZADOS_BIOMETRICO)}
    rangos_bloques = []
    bloque_actual = None
    inicio_bloque = None
    fin_bloque = None
    for registro in registros:
        ident, nombre, fecha, entrada, salida, nota, ccv, scv, justificacion = registro
        if ident:
            if bloque_actual != ident:
                if inicio_bloque is not None:
                    rangos_bloques.append((inicio_bloque, fin_bloque))
                bloque_actual = ident
                inicio_bloque = biometrico.max_row + 1
            fin_bloque = biometrico.max_row + 1
        else:
            if inicio_bloque is not None:
                rangos_bloques.append((inicio_bloque, fin_bloque))
                inicio_bloque = fin_bloque = None
            bloque_actual = None

        valores = {
            "Notas": nota,
            "9. Observaciones": nota if nota not in {
                "TOTAL HORAS MES", "Registro sin identidad",
                "Registro fuera de bloque", "Registro posterior al total",
            } else None,
            "7. Fecha": fecha,
            "8. Marc/Ent": entrada,
            "4. Cedula": ident,
            "3. Apellidos y nombres": nombre,
            "9. Marc/Sal": salida,
            "CCV": ccv,
            "SCV": scv,
            "10. Justificacion": justificacion,
        }
        fila = [None] * len(_ENCABEZADOS_BIOMETRICO)
        for encabezado, valor in valores.items():
            fila[indice[encabezado]] = valor
        if agrupado and ident and bloque_actual == ident and biometrico.max_row + 1 != inicio_bloque:
            fila[indice["4. Cedula"]] = None
            fila[indice["3. Apellidos y nombres"]] = None
        biometrico.append(fila)
        if ident is not None:
            biometrico.cell(
                row=biometrico.max_row, column=indice["4. Cedula"] + 1
            ).number_format = "00000"
    if inicio_bloque is not None:
        rangos_bloques.append((inicio_bloque, fin_bloque))
    if agrupado:
        for inicio, fin in rangos_bloques:
            if fin > inicio:
                biometrico.merge_cells(
                    start_row=inicio, start_column=indice["4. Cedula"] + 1,
                    end_row=fin, end_column=indice["4. Cedula"] + 1,
                )
                biometrico.merge_cells(
                    start_row=inicio, start_column=indice["3. Apellidos y nombres"] + 1,
                    end_row=fin, end_column=indice["3. Apellidos y nombres"] + 1,
                )

    horarios = libro.create_sheet("HORARIOS AE")
    horarios.append(["Docente", "Dia", "Hora de entrada", "Hora de salida", "Feriados", "Cedula"])
    for ident, nombre in _DOCENTES:
        for dia in ("LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES"):
            horarios.append([nombre, dia, time(8), time(16), None, ident])

    docentes = libro.create_sheet("DOCENTES")
    docentes.append(["Cédula", "Apellidos y nombres"])
    for ident, nombre in _DOCENTES:
        docentes.append([ident, nombre])

    devengar = libro.create_sheet("DEVENGAR")
    devengar.append(["Apellidos y nombres", "Horas devengar", "Descripción"])
    for _, nombre in _DOCENTES:
        devengar.append([nombre, 40, "JORNADA"])

    dedicacion = libro.create_sheet("DEDICACION")
    dedicacion.append(["Identificacion", "Apellidos y nombres", "Descripcion", "Horas devengar"])
    for ident, nombre in _DOCENTES:
        dedicacion.append([ident, nombre, "JORNADA", 40])

    libro.save(ruta)


def _valores_reporte(ruta):
    libro = load_workbook(ruta, read_only=True, data_only=True)
    try:
        return {
            hoja.title: tuple(tuple(fila) for fila in hoja.iter_rows(values_only=True))
            for hoja in libro.worksheets
        }
    finally:
        libro.close()


class BiometricoBloquesTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.repetido = Path(self.tmp.name) / "identidad_repetida.xlsx"
        self.agrupado = Path(self.tmp.name) / "identidad_agrupada.xlsx"
        _libro_equivalente(self.repetido, agrupado=False)
        _libro_equivalente(self.agrupado, agrupado=True)

    def test_analisis_completo_equivale_y_omite_totales(self):
        repetido = cargar(self.repetido, "03/2026")
        agrupado = cargar(self.agrupado, "03/2026")
        self.assertEqual(agrupado, repetido)
        self.assertTrue(all(j.fecha.year == 2026 for j in agrupado))

        ana = next(j for j in agrupado if j.cedula == "00123" and j.fecha == date(2026, 3, 2))
        ana_incompleta = next(
            j for j in agrupado if j.cedula == "00123" and j.fecha == date(2026, 3, 3)
        )
        self.assertEqual(ana.entrada_real, time(8))
        self.assertEqual(ana.salida_real, time(16))
        self.assertEqual(ana.observacion_biometrica, "Registro Ana")
        self.assertEqual(ana_incompleta.entrada_real, time(8))
        self.assertIsNone(ana_incompleta.salida_real)
        self.assertEqual(ana_incompleta.justificacion_biometrica, "SCV autorizado para jornada completa")
        luis_incompleto = next(
            j for j in agrupado if j.cedula == "00456" and j.fecha == date(2026, 3, 5)
        )
        self.assertIsNone(luis_incompleto.entrada_real)
        self.assertEqual(luis_incompleto.salida_real, time(16))
        sin_herencia = next(
            j for j in agrupado if j.cedula == "00123" and j.fecha == date(2026, 3, 4)
        )
        self.assertFalse(sin_herencia.registro_biometrico)

        periodos = inspeccionar_libro(self.agrupado)["periodos_por_hoja"]["BIOMETRICO"]
        self.assertEqual(periodos, ("03/2030",))

        resultado_repetido = calcular(self.repetido, "03/2026", repetido)
        resultado_agrupado = calcular(self.agrupado, "03/2026", agrupado)
        self.assertEqual(resultado_agrupado, resultado_repetido)
        detalle_permiso = next(
            d for d in resultado_agrupado[0]["diario"]
            if d["fecha"] == date(2026, 3, 3)
        )
        self.assertEqual(detalle_permiso["justificadas_permiso"], 480)

        filas_repetidas = generar(repetido)
        filas_agrupadas = generar(agrupado)
        self.assertEqual(filas_agrupadas, filas_repetidas)
        reporte_repetido = Path(self.tmp.name) / "reporte_repetido.xlsx"
        reporte_agrupado = Path(self.tmp.name) / "reporte_agrupado.xlsx"
        exportar_completo(reporte_repetido, "03/2026", filas_repetidas)
        exportar_completo(reporte_agrupado, "03/2026", filas_agrupadas)
        self.assertEqual(_valores_reporte(reporte_agrupado), _valores_reporte(reporte_repetido))

    def test_modalidad_semanal_equivale_sin_heredar_identidad_tras_totales(self):
        hojas = {
            "hoja_biometrico": "BIOMETRICO",
            "hoja_docentes": "DOCENTES",
            "hoja_devengar": "DEVENGAR",
        }
        repetido = horas_semanales.analizar(self.repetido, "03/2030", **hojas)
        agrupado = horas_semanales.analizar(self.agrupado, "03/2030", **hojas)
        self.assertEqual(agrupado, repetido)
        self.assertEqual([d["total"] for d in agrupado["docentes"]], [480, 480, 540])
        self.assertEqual(horas_semanales.metricas(agrupado)["total"], 1500)
        self.assertEqual(horas_semanales.metricas(agrupado)["incompletos"], 2)

        reporte_repetido = Path(self.tmp.name) / "semanal_repetido.xlsx"
        reporte_agrupado = Path(self.tmp.name) / "semanal_agrupado.xlsx"
        horas_semanales.exportar(reporte_repetido, repetido)
        horas_semanales.exportar(reporte_agrupado, agrupado)
        self.assertEqual(_valores_reporte(reporte_agrupado), _valores_reporte(reporte_repetido))


if __name__ == "__main__":
    unittest.main()
