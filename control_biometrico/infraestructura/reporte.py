from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableStyleInfo


_COLUMNAS = {
    "Marcaciones": [
        ("Cédula", "cedula"),
        ("Nombre", "nombre"),
        ("Días con timbres faltantes", "dias_con_timbres_faltantes"),
        ("Detalle de timbres faltantes", "detalle_timbres_faltantes"),
        ("Casos para revisión", "casos_revision"),
    ],
    "Atrasos": [
        ("Cédula", "cedula"),
        ("Nombre", "nombre"),
        ("Atraso acumulado", "total_minutos"),
        ("Observaciones", "observaciones"),
    ],
    "Salidas anticipadas": [
        ("Cédula", "cedula"),
        ("Nombre", "nombre"),
        ("Tiempo acumulado", "total_minutos"),
        ("Observaciones", "observaciones"),
    ],
    "Horas extra": [
        ("Cédula", "cedula"),
        ("Nombre", "nombre"),
        ("Tiempo acumulado", "total_minutos"),
        ("Observaciones", "observaciones"),
    ],
}

_ANCHOS = {
    "Marcaciones": (18, 36, 26, 72, 90),
    "Atrasos": (18, 36, 24, 90),
    "Salidas anticipadas": (18, 36, 24, 90),
    "Horas extra": (18, 36, 48, 90),
}


def exportar(path, periodo, filas_por_hoja, cumplimiento=None):
    libro = Workbook()
    libro.remove(libro.active)
    for numero, nombre_hoja in enumerate(_COLUMNAS):
        hoja = libro.create_sheet(nombre_hoja)
        columnas = _COLUMNAS[nombre_hoja]
        ultima_columna = len(columnas)

        hoja.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ultima_columna)
        titulo = hoja.cell(row=1, column=1, value=f"Período: {periodo}")
        titulo.font = Font(bold=True, size=13, color="26445C")
        titulo.alignment = Alignment(vertical="center")
        hoja.row_dimensions[1].height = 24

        for indice, (encabezado, _) in enumerate(columnas, 1):
            celda = hoja.cell(row=2, column=indice, value=encabezado)
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = PatternFill("solid", fgColor="26445C")
            celda.alignment = Alignment(wrap_text=True, vertical="center")
            hoja.column_dimensions[celda.column_letter].width = _ANCHOS[nombre_hoja][indice - 1]
        hoja.row_dimensions[2].height = 34

        for fila in filas_por_hoja.get(nombre_hoja, []):
            valores = []
            for encabezado, clave in columnas:
                valor = fila[clave]
                if clave in ("observaciones", "detalle_timbres_faltantes", "casos_revision"):
                    valor = "\n".join(valor)
                elif clave == "total_minutos":
                    valor = valor / 1440
                valores.append(valor)
            hoja.append(valores)

        for fila in hoja.iter_rows(min_row=3):
            for celda in fila:
                celda.alignment = Alignment(wrap_text=True, vertical="top")
            if nombre_hoja != "Marcaciones":
                fila[2].number_format = '[h] "h" mm "min"'

        fin = hoja.max_row
        ref = f"A2:{hoja.cell(row=2, column=ultima_columna).column_letter}{fin}"
        tabla = Table(displayName=f"Tabla{numero + 1}", ref=ref)
        tabla.autoFilter = AutoFilter(ref=ref)
        tabla.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        hoja.add_table(tabla)
        hoja.freeze_panes = "A3"
        hoja.sheet_view.showGridLines = False

    # La ruta original conserva las cuatro hojas exactamente; esta hoja solo se
    # agrega cuando el cálculo independiente fue producido correctamente.
    if cumplimiento is not None:
        hoja = libro.create_sheet("Cumplimiento de horas")
        docentes_analizados = list(cumplimiento)
        docentes_con_novedades = [
            fila for fila in docentes_analizados
            if fila.get("revisar") or fila.get("faltantes")
        ]
        docentes_con_novedades.sort(
            key=lambda fila: (
                str(fila.get("nombre") or "").casefold(),
                str(fila.get("identificacion") or ""),
            )
        )
        total_analizados = len(docentes_analizados)
        total_con_novedades = len(docentes_con_novedades)
        total_sin_novedades = total_analizados - total_con_novedades
        hoja.merge_cells("A1:I1")
        hoja["A1"] = f"NOVEDADES DE CUMPLIMIENTO DE HORAS DOCENTES · {periodo}"
        hoja.merge_cells("A2:I2")
        hoja["A2"] = (
            f"Docentes analizados: {total_analizados} | "
            f"Sin novedades: {total_sin_novedades} | Con novedades: {total_con_novedades}."
        )
        hoja.merge_cells("A3:I3")
        hoja["A3"] = (
            "Las horas faltantes corresponden al tiempo no acreditado mediante marcaciones válidas; "
            "las horas adicionales no se trasladan entre semanas."
        )
        grupos = (("A4:B4", "DOCENTE"), ("C4:C4", "DEDICACIÓN"),
                  ("D4:G4", "RESUMEN MENSUAL"), ("H4:I4", "DETALLE Y NOVEDADES"))
        for rango, texto in grupos:
            if ":" in rango and rango.split(":")[0] != rango.split(":")[1]:
                hoja.merge_cells(rango)
            hoja[rango.split(":")[0]] = texto
        for celda in hoja[1] + hoja[2] + hoja[3] + hoja[4]:
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = PatternFill("solid", fgColor="26445C")
            celda.alignment = Alignment(horizontal="center", vertical="center")
        encabezados = ("Identificación", "Apellidos y nombres", "Dedicación semanal",
                       "Horas justificadas", "Horas por cumplir", "Horas trabajadas",
                       "Horas faltantes", "Novedades semanales", "Observaciones")
        for indice, encabezado in enumerate(encabezados, 1):
            celda = hoja.cell(5, indice, encabezado)
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = PatternFill("solid", fgColor="3478D4")
            celda.alignment = Alignment(wrap_text=True, vertical="center")
        anchos = (18, 36, 28, 20, 20, 20, 18, 54, 54)
        for indice, ancho in enumerate(anchos, 1):
            hoja.column_dimensions[hoja.cell(5, indice).column_letter].width = ancho
        for fila in docentes_con_novedades:
            valores = [fila.get(clave) for clave in (
                "identificacion", "nombre", "dedicacion", "justificadas",
                "exigibles", "trabajadas", "faltantes", "cumplimiento_semanal",
                "observaciones")]
            hoja.append(valores)
            numero = hoja.max_row
            for celda in hoja[numero]:
                celda.alignment = Alignment(wrap_text=True, vertical="top")
                celda.border = Border(bottom=Side(style="hair", color="D0D7DE"))
            hoja.cell(numero, 1).number_format = "@"
            for indice in range(4, 8):
                hoja.cell(numero, indice).number_format = "[h]:mm"
            color = "FFF2CC" if fila.get("revisar") else "FCE4D6" if fila.get("faltantes", 0) else "E2F0D9"
            for celda in hoja[numero]:
                celda.fill = PatternFill("solid", fgColor=color)
            if fila.get("justificadas", 0):
                hoja.cell(numero, 4).fill = PatternFill("solid", fgColor="DDEBF7")
            import math
            lineas = []
            for columna, ancho in ((8, 60), (9, 60)):
                texto = str(hoja.cell(numero, columna).value or "")
                lineas.append(sum(max(1, math.ceil(len(linea) / ancho)) for linea in texto.splitlines()) or 1)
            hoja.row_dimensions[numero].height = max(30, 15 * max(lineas))
        if not docentes_con_novedades:
            hoja.merge_cells("A6:I6")
            hoja["A6"] = "No se encontraron novedades en el período seleccionado"
            hoja["A6"].alignment = Alignment(horizontal="center", vertical="center")
            hoja["A6"].font = Font(italic=True, color="26445C")
            hoja.row_dimensions[6].height = 30
        hoja.row_dimensions[1].height = 28
        hoja.row_dimensions[2].height = 24
        hoja.row_dimensions[3].height = 34
        hoja.row_dimensions[4].height = 24
        hoja.row_dimensions[5].height = 38
        for celda in hoja[5]:
            celda.border = Border(bottom=Side(style="thin", color="9AA7B2"))
        hoja["A3"].alignment = Alignment(wrap_text=True, vertical="center")
        ref = f"A5:I{5 + len(docentes_con_novedades)}"
        tabla = Table(displayName="Tabla5", ref=ref)
        tabla.autoFilter = AutoFilter(ref=ref)
        tabla.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        hoja.add_table(tabla)
        hoja.freeze_panes = "C6"
        hoja.sheet_view.showGridLines = False

    libro.properties.title = f"Control biométrico {periodo}"
    libro.properties.subject = "Marcaciones y novedades del período"
    libro.save(path)
