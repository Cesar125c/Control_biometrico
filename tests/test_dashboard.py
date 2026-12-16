import unittest
from datetime import date, time

from control_biometrico.aplicacion.dashboard import (
    calcular_metricas_dashboard,
    formato_duracion,
    porcentaje,
)
from control_biometrico.dominio.modelos import Jornada


class DashboardTests(unittest.TestCase):
    def test_porcentaje_evita_division_por_cero(self):
        self.assertEqual(porcentaje(0, 0), 0.0)
        self.assertEqual(porcentaje(1, 4), 25.0)

    def test_duracion_supera_24_horas(self):
        self.assertEqual(formato_duracion(25 * 60 + 7), "25:07")

    def test_resultados_sin_incidencias_no_duplican_docentes(self):
        jornadas = [
            Jornada("001", "UNO", date(2026, 3, 2), time(8), time(16), time(8), time(16)),
            Jornada("002", "DOS", date(2026, 3, 2), time(8), time(16), time(8), time(16)),
        ]
        resultado = {
            "Marcaciones": [],
            "Atrasos": [],
            "Salidas anticipadas": [],
            "Horas extra": [],
        }
        cumplimiento = [
            {"nombre": "UNO", "identificacion": "001", "horas_semanales": 40 / 24,
             "faltantes": 0, "exigibles": 480 / 1440, "trabajadas": 480 / 1440,
             "justificadas": 0, "revisar": False, "semanas": []},
            {"nombre": "DOS", "identificacion": "002", "horas_semanales": 20 / 24,
             "faltantes": 0, "exigibles": 240 / 1440, "trabajadas": 240 / 1440,
             "justificadas": 0, "revisar": False, "semanas": []},
        ]
        datos = calcular_metricas_dashboard(
            jornadas, resultado, cumplimiento, periodo="03/2026"
        )
        self.assertEqual(datos["total_docentes"], 2)
        self.assertEqual(
            sum(datos["cumplimiento"]["estados"].values()),
            datos["total_docentes"],
        )
        self.assertEqual(datos["cumplimiento"]["estados"]["Sin novedades"], 2)

    def test_categorias_carga_horaria_son_dinamicas(self):
        cumplimiento = [
            {"nombre": "UNO", "horas_semanales": 37.5 / 24,
             "faltantes": 0, "exigibles": 0, "trabajadas": 0,
             "justificadas": 0, "revisar": False, "semanas": []},
            {"nombre": "DOS", "horas_semanales": 37.5 / 24,
             "faltantes": 0, "exigibles": 0, "trabajadas": 0,
             "justificadas": 0, "revisar": False, "semanas": []},
            {"nombre": "TRES", "horas_semanales": 12 / 24,
             "faltantes": 60 / 1440, "exigibles": 60 / 1440,
             "trabajadas": 0, "justificadas": 0, "revisar": True,
             "semanas": [{"numero": 1, "inicio": date(2026, 3, 2),
                          "fin": date(2026, 3, 8), "faltantes": 60}]},
        ]
        resultado = {
            "Marcaciones": [], "Atrasos": [],
            "Salidas anticipadas": [], "Horas extra": [],
        }
        datos = calcular_metricas_dashboard(
            [], resultado, cumplimiento, periodo="03/2026"
        )
        self.assertEqual(set(datos["cumplimiento"]["cargas"].keys()),
                         {37.5, 12.0})
        self.assertEqual(datos["cumplimiento"]["faltantes"], 60)
        self.assertEqual(datos["cumplimiento"]["top"][0][1], 60)

    def test_no_evaluables_no_se_mezclan_con_cumplimiento(self):
        cumplimiento = [
            {"nombre": "UNO", "horas_semanales": None,
             "faltantes": None, "exigibles": None, "trabajadas": None,
             "justificadas": None, "revisar": False, "semanas": []},
            {"nombre": "DOS", "horas_semanales": 20 / 24,
             "faltantes": 30 / 1440, "exigibles": 480 / 1440,
             "trabajadas": 450 / 1440, "justificadas": 0,
             "revisar": True, "semanas": []},
        ]
        resultado = {
            "Marcaciones": [], "Atrasos": [],
            "Salidas anticipadas": [], "Horas extra": [],
        }
        datos = calcular_metricas_dashboard([], resultado, cumplimiento)
        estados = datos["cumplimiento"]["estados"]
        self.assertEqual(estados["No evaluables"], 1)
        self.assertEqual(estados["Con horas faltantes"], 1)
        self.assertEqual(sum(estados.values()), 2)

    def test_docentes_incidencias_y_acumulados_no_se_confunden(self):
        resultado = {
            "Marcaciones": [{
                "nombre": "UNO", "dias_con_timbres_faltantes": 3,
                "detalle_timbres_faltantes": [
                    "02/03/2026: Sin entrada",
                    "03/03/2026: Sin salida",
                    "04/03/2026: Sin entrada ni salida",
                ],
                "casos_revision": ["02/03/2026: revisar"],
            }],
            "Atrasos": [{
                "nombre": "UNO", "total_minutos": 70,
                "observaciones": ["02/03/2026: 20 min de atraso",
                                  "03/03/2026: 50 min de atraso"],
            }],
            "Salidas anticipadas": [{
                "nombre": "UNO", "total_minutos": 45,
                "observaciones": ["02/03/2026: 45 min de salida anticipada"],
            }],
            "Horas extra": [{
                "nombre": "UNO", "total_minutos": 90,
                "observaciones": ["02/03/2026: 90 min de horas extra"],
            }],
        }
        datos = calcular_metricas_dashboard([], resultado)
        self.assertEqual(datos["marcaciones"]["dias_faltantes"], 3)
        self.assertEqual(datos["marcaciones"]["con_incidencias"], 1)
        self.assertEqual(datos["atrasos"]["incidencias"], 2)
        self.assertEqual(datos["salidas"]["incidencias"], 1)
        self.assertEqual(datos["extra"]["registros"], 1)
        self.assertEqual(datos["atrasos"]["total"], 70)

    def test_analisis_consecutivos_no_conservan_valores(self):
        vacio = {
            "Marcaciones": [], "Atrasos": [],
            "Salidas anticipadas": [], "Horas extra": [],
        }
        primero = calcular_metricas_dashboard([], vacio)
        segundo = calcular_metricas_dashboard([], {
            **vacio,
            "Atrasos": [{"nombre": "DOS", "total_minutos": 15,
                         "observaciones": ["03/03/2026: 15 min de atraso"]}],
        })
        self.assertEqual(primero["minutos_atraso"], 0)
        self.assertEqual(segundo["minutos_atraso"], 15)

    def test_total_docentes_cero(self):
        resultado = {
            "Marcaciones": [], "Atrasos": [],
            "Salidas anticipadas": [], "Horas extra": [],
        }
        datos = calcular_metricas_dashboard([], resultado)
        self.assertEqual(datos["total_docentes"], 0)
        self.assertEqual(sum(datos["cumplimiento"]["estados"].values()), 0)

    def test_fechas_excluidas_y_cierres_se_presentan_en_metricas(self):
        fechas = {date(2026, 3, 2)}
        cierres = {date(2026, 3, 18): time(12)}
        datos = calcular_metricas_dashboard(
            [], {
                "Marcaciones": [], "Atrasos": [],
                "Salidas anticipadas": [], "Horas extra": [],
            },
            fechas_excluidas=fechas,
            cierres=cierres,
            periodo="03/2026",
        )
        self.assertEqual(datos["periodo"], "03/2026")
        self.assertEqual(datos["fechas_excluidas"], (date(2026, 3, 2),))
        self.assertEqual(datos["salidas_excepcionales"], ((date(2026, 3, 18), time(12)),))
