import tempfile
import unittest
from datetime import date, time, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook

from control_biometrico.aplicacion.horas_semanales import (
    analizar, exportar, inspeccionar_hojas, metricas, resumen_cumplimiento,
)


class HorasSemanalesTests(unittest.TestCase):
    def libro(self, directorio, dedicacion_horas=20):
        ruta = Path(directorio) / "entrada.xlsx"
        wb = Workbook()
        bio = wb.active; bio.title = "Biometrico"
        bio.append(["Institución", "Reporte"])
        bio.append(["4. Cedula", "3. Apellidos y nombres", "7. Fecha", "8. Marc/Ent", "9. Marc/Sal", "HORAS"])
        bio.append([123456789, "Ana Pérez", date(2026, 11, 2), time(7), time(18), 10/24])
        bio.append([None, None, date(2026, 11, 2), time(17), time(19), 2/24])
        bio.append([None, None, date(2026, 11, 7), time(9), None, None])
        bio.append([None, None, date(2026, 11, 8), None, None, None])
        bio.append([None, None, date(2026, 11, 11), time(9), 5.4666666667, None])
        bio.cell(8, 5).number_format = "h:mm"
        bio.append([None, None, date(2026, 11, 12), time(8), time(9), timedelta(days=5, hours=2, minutes=22)])
        bio.append(["999", "Solo biometrico", date(2026, 11, 3), time(8), time(9), 1/24])
        docs = wb.create_sheet("DOCENTES"); docs.append(["Identificación", "Apellidos y nombres"])
        docs.append(["0123456789", "Ana Pérez"]); docs.append(["0000000001", "Sin registro"])
        dev = wb.create_sheet("devengar"); dev.append(["Apellidos y nombres", "Descripción", "Horas devengar", "Total"])
        dev.append(["ANA PEREZ", "MEDIO TIEMPO", dedicacion_horas, dedicacion_horas * 2]); wb.save(ruta)
        return ruta

    def libro_con_hojas_personalizadas(self, directorio, nombre="personalizado.xlsx"):
        origen = self.libro(directorio)
        destino = Path(directorio) / nombre
        wb = load_workbook(origen)
        wb["Biometrico"].title = "Marcaciones Biométricas"
        wb["DOCENTES"].title = "Personal Docente"
        wb["devengar"].title = "Horas por Devengar"
        wb._sheets = [wb["Personal Docente"], wb["Horas por Devengar"], wb["Marcaciones Biométricas"]]
        wb.save(destino)
        wb.close()
        return destino

    def test_cruce_ceros_iniciales_bloques_solapes_y_seleccion_docentes(self):
        with tempfile.TemporaryDirectory() as tmp:
            resultado = analizar(self.libro(tmp), "11/2026")
            ana, sin = resultado["docentes"]
            self.assertEqual(len(resultado["docentes"]), 2)
            self.assertTrue(ana["encontrado"])
            self.assertEqual(ana["semanas"][1], 12 * 60)
            self.assertIn("incompletas", ana["observaciones"])
            self.assertNotIn("08/11", ana["observaciones"])
            self.assertIn("inválidas", ana["observaciones"])
            self.assertIn("11/11", ana["observaciones"])
            self.assertIn("12/11", ana["observaciones"].split("Diferencia con HORAS: ")[-1])
            self.assertEqual(ana["devengar"], 20 * 60)
            self.assertEqual(sin["total"], 0)
            self.assertIn("no encontrado", sin["observaciones"])

    def test_semanas_de_noviembre_2026_parciales(self):
        with tempfile.TemporaryDirectory() as tmp:
            res = analizar(self.libro(tmp), "11/2026")
            self.assertEqual([(a.day,b.day) for a,b in res["rangos"]], [(1,1),(2,8),(9,15),(16,22),(23,29),(30,30)])

    def test_columnas_semanales_y_resumen_se_ajustan_a_meses_de_cinco_semanas(self):
        with tempfile.TemporaryDirectory() as tmp:
            res=analizar(self.libro(tmp),"10/2026")
            self.assertEqual(len(res["rangos"]),5)
            ruta=Path(tmp)/"octubre.xlsx"
            exportar(ruta,res)
            ws=load_workbook(ruta,data_only=True).active
            self.assertEqual(ws.max_column,12)
            self.assertEqual(ws.cell(1,10).value,"Total horas trabajadas")
            self.assertEqual(ws.cell(1,11).value,"Resumen de cumplimiento semanal")
            self.assertEqual(ws.cell(1,12).value,"Observaciones de marcaciones")

    def test_reporte_y_metricas_concuerdan_y_formato_supera_24(self):
        with tempfile.TemporaryDirectory() as tmp:
            res = analizar(self.libro(tmp), "11/2026")
            ruta = Path(tmp) / "salida.xlsx"; exportar(ruta, res)
            wb=load_workbook(ruta, data_only=False); ws=wb.active
            self.assertEqual(ws.title, "Horas trabajadas semanales")
            self.assertEqual(ws.max_row, 4)
            self.assertEqual(ws[3][5].number_format, "[h]:mm")
            self.assertEqual(ws.cell(1, 11).value, "Total horas trabajadas")
            self.assertEqual(ws.cell(1, 12).value, "Resumen de cumplimiento semanal")
            self.assertEqual(ws.cell(1, 13).value, "Observaciones de marcaciones")
            self.assertTrue(ws.cell(3, 12).value)
            self.assertIsNone(ws.cell(ws.max_row, 12).value)
            self.assertEqual(metricas(res)["total"], sum(res["totales"]))

    def test_requiere_solo_tres_pestanas(self):
        with tempfile.TemporaryDirectory() as tmp:
            ruta=self.libro(tmp); res=analizar(ruta,"11/2026")
            self.assertEqual(len(res["docentes"]),2)

    def test_detecta_nombres_originales_normalizados(self):
        with tempfile.TemporaryDirectory() as tmp:
            ruta = self.libro(tmp)
            inspeccion = inspeccionar_hojas(ruta)
            self.assertEqual(
                inspeccion["sugerencias"],
                {"biometrico": "Biometrico", "docentes": "DOCENTES", "devengar": "devengar"},
            )
            resultado = analizar(ruta, "11/2026")
            self.assertEqual(len(resultado["docentes"]), 2)

    def test_detecta_hojas_personalizadas_reordenadas_y_equivale_resultados(self):
        with tempfile.TemporaryDirectory() as tmp:
            original = self.libro(tmp)
            personalizado = self.libro_con_hojas_personalizadas(tmp)
            inspeccion = inspeccionar_hojas(personalizado)
            self.assertEqual(
                inspeccion["sugerencias"],
                {
                    "biometrico": "Marcaciones Biométricas",
                    "docentes": "Personal Docente",
                    "devengar": "Horas por Devengar",
                },
            )
            self.assertEqual(
                analizar(original, "11/2026"),
                analizar(personalizado, "11/2026"),
            )

    def test_encabezados_invalidos_indican_hoja_y_campos_ausentes(self):
        with tempfile.TemporaryDirectory() as tmp:
            ruta = self.libro(tmp)
            wb = load_workbook(ruta)
            wb["Biometrico"]["C2"] = "Día"
            wb.save(ruta)
            wb.close()
            inspeccion = inspeccionar_hojas(ruta)
            error = inspeccion["errores"]["biometrico"]["Biometrico"]
            self.assertIn("Biometrico", error)
            self.assertIn("Fecha", error)
            with self.assertRaisesRegex(ValueError, "Biometrico.*Fecha"):
                analizar(
                    ruta, "11/2026", hoja_biometrico="Biometrico",
                    hoja_docentes="DOCENTES", hoja_devengar="devengar",
                )

    def test_identificacion_ambigua_pide_seleccion_manual_y_acepta_cambio(self):
        with tempfile.TemporaryDirectory() as tmp:
            ruta = self.libro(tmp)
            wb = load_workbook(ruta)
            copia = wb.copy_worksheet(wb["Biometrico"])
            wb["Biometrico"].title = "Entrada uno"
            copia.title = "Entrada dos"
            wb.save(ruta)
            wb.close()
            inspeccion = inspeccionar_hojas(ruta)
            self.assertEqual(inspeccion["sugerencias"]["biometrico"], "")
            with self.assertRaisesRegex(ValueError, "selecciónala manualmente"):
                analizar(ruta, "11/2026")
            resultado = analizar(
                ruta, "11/2026", hoja_biometrico="Entrada dos",
                hoja_docentes="DOCENTES", hoja_devengar="devengar",
            )
            self.assertEqual(len(resultado["docentes"]), 2)

    def test_impide_asignar_una_hoja_a_funciones_distintas(self):
        with tempfile.TemporaryDirectory() as tmp:
            ruta = self.libro(tmp)
            with self.assertRaisesRegex(ValueError, "no puede usarse"):
                analizar(
                    ruta, "11/2026", hoja_biometrico="DOCENTES",
                    hoja_docentes="DOCENTES", hoja_devengar="devengar",
                )

    def test_cambiar_archivo_no_conserva_sugerencias_del_anterior(self):
        with tempfile.TemporaryDirectory() as tmp:
            original = inspeccionar_hojas(self.libro(tmp))
            personalizado = inspeccionar_hojas(
                self.libro_con_hojas_personalizadas(tmp, "segundo.xlsx")
            )
            self.assertEqual(original["sugerencias"]["biometrico"], "Biometrico")
            self.assertEqual(
                personalizado["sugerencias"]["biometrico"], "Marcaciones Biométricas"
            )
            self.assertNotIn("Biometrico", personalizado["hojas"])

    def test_dias_vacios_no_son_incompletos_y_dashboard_cuenta_dias_con_una_marca(self):
        with tempfile.TemporaryDirectory() as tmp:
            res=analizar(self.libro(tmp), "11/2026")
            ana=res["docentes"][0]
            self.assertEqual(ana["dias_incompletos"], 1)
            self.assertEqual(ana["dias_invalidos"], 1)
            indicadores=metricas(res)
            self.assertEqual(indicadores["dias_incompletos"], 1)
            self.assertEqual(indicadores["incompletos"], 1)
            self.assertEqual(indicadores["invalidos"], 1)

    def test_dedicaciones_dinamicas_distribuidas_de_lunes_a_viernes(self):
        for carga in (40, 20, 12, 30, 37.5):
            with self.subTest(carga=carga), tempfile.TemporaryDirectory() as tmp:
                res=analizar(self.libro(tmp,carga), "11/2026")
                ana=res["docentes"][0]
                esperado_semana_completa=round(carga*60)
                self.assertEqual(ana["esperadas"][1], esperado_semana_completa)
                self.assertEqual(ana["esperadas"][0], 0)  # La semana inicial solo contiene domingo.
                self.assertEqual(ana["esperadas"][5], (round(carga*60)+2)//5)

    def test_fechas_no_laborables_reducen_solo_horas_esperadas(self):
        with tempfile.TemporaryDirectory() as tmp:
            ruta=self.libro(tmp,40)
            sin_descuentos=analizar(ruta,"11/2026")
            un_dia=analizar(ruta,"11/2026",[date(2026,11,3)])
            con_descuentos=analizar(ruta,"11/2026",[
                date(2026,11,2),date(2026,11,3),date(2026,11,4),
                date(2026,11,7),date(2026,11,3),
            ])
            ana_a=sin_descuentos["docentes"][0]
            ana_b=con_descuentos["docentes"][0]
            self.assertEqual(ana_a["semanas"],ana_b["semanas"])
            self.assertEqual(ana_a["observaciones"],ana_b["observaciones"])
            self.assertEqual(un_dia["docentes"][0]["esperadas"][1],32*60)
            self.assertEqual(ana_a["esperadas"][1],40*60)
            self.assertEqual(ana_b["esperadas"][1],16*60)
            self.assertEqual(ana_b["esperadas"][0],0)
            with self.assertRaises(ValueError):
                analizar(ruta,"11/2026",[date(2026,12,1)])

    def test_resumen_solo_muestra_deficits_y_no_compensa_semanas(self):
        with tempfile.TemporaryDirectory() as tmp:
            rangos=analizar(self.libro(tmp),"11/2026")["rangos"]
        resumen=resumen_cumplimiento(rangos,[1200,1200,2400],[1200,1000,2400])
        self.assertEqual(resumen, "")
        resumen=resumen_cumplimiento(rangos,[0,0,0],[0,2400,0])
        self.assertIn("Semana 2 (02/11–08/11): Trabajó 0:00 de 40:00 horas.",resumen)
        self.assertEqual(resumen_cumplimiento(rangos,[100],[200]),
                         "Semana 1 (01/11–01/11): Trabajó 1:40 de 3:20 horas.")
        self.assertIn("No evaluable",resumen_cumplimiento(rangos,[],[],False,False))
        self.assertIn("No evaluable",resumen_cumplimiento(rangos,[],[],True,False))


if __name__ == "__main__":
    unittest.main()
