import tkinter as tk
from tkinter import ttk

from control_biometrico.aplicacion.dashboard import formato_duracion, porcentaje


FONDO = "#F2F4F7"
BLANCO = "#FFFFFF"
TEXTO = "#1F2937"
SECUNDARIO = "#667085"
VERDE = "#16803C"
ROJO = "#B42318"
AMBAR = "#D69200"
NARANJA = "#E26A2C"
TURQUESA = "#168A8A"
GRIS = "#98A2B3"
AZUL = "#2563EB"


def _crear_pagina_dashboard(notebook, nombre):
    contenedor = ttk.Frame(notebook, style="Panel.TFrame")
    notebook.add(contenedor, text=nombre)
    contenedor.columnconfigure(0, weight=1)
    pagina = ttk.Frame(contenedor, style="Panel.TFrame", padding=16)
    pagina.grid(row=0, column=0, sticky="ew")
    pagina.columnconfigure(0, weight=1)
    return pagina


def crear_tarjetas(pagina, tarjetas):
    fila = ttk.Frame(pagina, style="Panel.TFrame")
    fila.grid(row=0, column=0, sticky="ew", pady=(0, 14))
    for indice in range(min(4, len(tarjetas))):
        fila.columnconfigure(indice, weight=1)
    for indice, (titulo, valor, color) in enumerate(tarjetas):
        celda = indice % 4
        renglon = indice // 4
        tarjeta = ttk.Frame(
            fila, style="Panel.TFrame", padding=(12, 10),
            relief="solid", borderwidth=1,
        )
        tarjeta.grid(row=renglon, column=celda, sticky="nsew", padx=(0 if celda == 0 else 8, 8 if celda < 3 else 0), pady=(0, 8))
        ttk.Label(tarjeta, text=titulo, foreground=SECUNDARIO, wraplength=220).grid(row=0, column=0, sticky="w")
        ttk.Label(
            tarjeta, text=str(valor),
            foreground=color or TEXTO,
            font=("Segoe UI Semibold", 17),
        ).grid(row=1, column=0, sticky="w", pady=(3, 0))


def crear_dona(pagina, fila, titulo, categorias, colors, centro):
    bloque = ttk.LabelFrame(pagina, text=titulo)
    bloque.grid(row=fila, column=0, sticky="ew", pady=(0, 12))
    bloque.columnconfigure(0, weight=1)
    contenido = ttk.Frame(bloque, style="Panel.TFrame", padding=10)
    contenido.grid(row=0, column=0, sticky="ew")
    contenido.columnconfigure(0, weight=1)
    contenido.columnconfigure(1, weight=1)
    canvas = tk.Canvas(contenido, width=260, height=220, background=BLANCO, highlightthickness=0)
    canvas.grid(row=0, column=0, sticky="n")
    leyenda = ttk.Frame(contenido, style="Panel.TFrame")
    leyenda.grid(row=0, column=1, sticky="nsew", padx=(12, 0))
    total = sum(max(0, int(cantidad)) for _, cantidad in categorias)

    canvas.delete("all")
    if total <= 0:
        canvas.create_text(130, 110, text="Sin datos", fill=SECUNDARIO, font=("Segoe UI", 10))
    else:
        inicio = 90
        for indice, (_nombre, cantidad) in enumerate(categorias):
            cantidad = max(0, int(cantidad))
            if not cantidad:
                continue
            extension = -360 * cantidad / total
            canvas.create_arc(
                30, 20, 230, 220,
                start=inicio, extent=extension,
                fill=colors[indice % len(colors)],
                outline=BLANCO, width=2,
            )
            inicio += extension
        canvas.create_oval(78, 68, 182, 172, fill=BLANCO, outline=BLANCO)
        canvas.create_text(130, 102, text=str(centro), fill=TEXTO, font=("Segoe UI Semibold", 19))
        canvas.create_text(130, 126, text="total", fill=SECUNDARIO, font=("Segoe UI", 9))

    for indice, (nombre, cantidad) in enumerate(categorias):
        cantidad = max(0, int(cantidad))
        linea = ttk.Frame(leyenda, style="Panel.TFrame")
        linea.grid(row=indice, column=0, sticky="ew", pady=3)
        linea.columnconfigure(1, weight=1)
        tk.Canvas(linea, width=12, height=12, background=BLANCO,
                  highlightthickness=0).grid(row=0, column=0, padx=(0, 8))
        swatch = linea.grid_slaves(row=0, column=0)[0]
        swatch.create_rectangle(1, 1, 11, 11, fill=colors[indice % len(colors)], outline="")
        ttk.Label(
            linea,
            text=f"{nombre}: {cantidad}  ({porcentaje(cantidad, total):.1f}%)",
            wraplength=360,
        ).grid(row=0, column=1, sticky="w")


def crear_barras(pagina, fila, titulo, datos, unidad="min", color=AZUL):
    bloque = ttk.LabelFrame(pagina, text=titulo)
    bloque.grid(row=fila, column=0, sticky="ew", pady=(0, 12))
    bloque.columnconfigure(0, weight=1)
    canvas = tk.Canvas(
        bloque, height=max(180, 44 * len(datos) + 24),
        background=BLANCO, highlightthickness=0,
    )
    canvas.grid(row=0, column=0, sticky="ew", padx=10, pady=10)
    canvas.bind("<Configure>", lambda evento: dibujar_barras(canvas, datos, unidad, color))
    dibujar_barras(canvas, datos, unidad, color)


def dibujar_barras(canvas, datos, unidad, color):
    canvas.delete("all")
    ancho = max(canvas.winfo_width(), 320)
    if not datos:
        canvas.create_text(ancho // 2, 90, text="Sin datos", fill=SECUNDARIO)
        return
    etiqueta_maxima = max(len(str(nombre)) for nombre, _valor in datos)
    etiqueta_px = min(220, max(110, etiqueta_maxima * 6))
    barra_inicio = etiqueta_px
    barra_ancho = max(100, ancho - barra_inicio - 110)
    maximo = max(1, max(valor for _nombre, valor in datos))
    for indice, (nombre, valor) in enumerate(datos):
        y = 28 + indice * 44
        canvas.create_text(
            8, y + 12, text=str(nombre), anchor="w",
            fill=TEXTO, font=("Segoe UI", 9), width=etiqueta_px - 16,
        )
        ancho_barra = barra_ancho * valor / maximo
        canvas.create_rectangle(
            barra_inicio, y, barra_inicio + ancho_barra, y + 24,
            fill=color, outline="",
        )
        texto = (
            formato_duracion(valor)
            if unidad in ("min", "rawmin")
            else str(valor)
        )
        canvas.create_text(
            barra_inicio + ancho_barra + 8, y + 12,
            text=texto, anchor="w", fill=TEXTO,
            font=("Segoe UI Semibold", 9),
        )


def crear_tabla(pagina, fila, titulo, columnas, filas):
    bloque = ttk.LabelFrame(pagina, text=titulo)
    bloque.grid(row=fila, column=0, sticky="ew", pady=(0, 12))
    bloque.columnconfigure(0, weight=1)
    tabla = ttk.Treeview(
        bloque, columns=tuple(columnas), show="headings", height=max(1, len(filas)),
    )
    for columna in columnas:
        tabla.heading(columna, text=columna)
        tabla.column(columna, width=220, anchor="w")
    tabla.grid(row=0, column=0, sticky="ew", padx=10, pady=10)
    for valores in filas:
        tabla.insert("", "end", values=valores)


class VentanaDashboard:
    def __init__(self, master, metricas, embedded=False):
        if embedded:
            self.ventana = master
            contenedor = master
        else:
            self.ventana = tk.Toplevel(master)
            self.ventana.title("Dashboard estadístico")
            self.ventana.geometry("1120x760")
            self.ventana.minsize(820, 560)
            self.ventana.configure(background=FONDO)
            contenedor = self.ventana
        notebook = ttk.Notebook(contenedor)
        notebook.grid(row=0, column=0, sticky="nsew")
        contenedor.columnconfigure(0, weight=1)
        contenedor.rowconfigure(0, weight=1)
        self._construir(metricas, notebook)

    def _construir(self, datos, notebook):
        resumen = _crear_pagina_dashboard(notebook, "Resumen general")
        crear_tarjetas(resumen, (
            ("Docentes analizados", datos["total_docentes"], AZUL),
            ("Días con timbres faltantes", datos["dias_timbres_faltantes"], ROJO),
            ("Atrasos acumulados", formato_duracion(datos["minutos_atraso"]), AMBAR),
            ("Salidas anticipadas", formato_duracion(datos["minutos_salidas"]), NARANJA),
            ("Tiempo adicional", formato_duracion(datos["minutos_extra"]), TURQUESA),
            (
                "Horas faltantes",
                formato_duracion(datos["horas_faltantes"])
                if datos["cumplimiento"]["disponible"]
                else "No disponible",
                ROJO,
            ),
        ))
        estado = datos["cumplimiento"]["estados"]
        crear_dona(
            resumen, 1, "Distribución del cumplimiento docente",
            tuple(estado.items()),
            (VERDE, ROJO, AMBAR, GRIS),
            datos["total_docentes"],
        )
        crear_tabla(resumen, 2, "Información del período", ("Dato", "Valor"), (
            ("Período analizado", datos["periodo"]),
            ("Fechas excluidas", ", ".join(f"{fecha:%d/%m/%Y}" for fecha in datos["fechas_excluidas"]) or "Ninguna"),
            ("Salidas excepcionales", ", ".join(f"{fecha:%d/%m/%Y} {hora:%H:%M}" for fecha, hora in datos["salidas_excepcionales"]) or "Ninguna"),
            ("Cumplimiento de horas", "Disponible" if datos["cumplimiento"]["disponible"] else "No disponible para esta ejecución"),
        ))

        cargas = datos["cumplimiento"]["cargas"]
        carga_filas = []
        for carga, cantidad in cargas.items():
            if carga == "No evaluable":
                etiqueta = "No evaluable"
            else:
                horas = int(carga) if float(carga).is_integer() else round(carga, 2)
                etiqueta = f"{horas} h/sem."
            carga_filas.append((etiqueta, cantidad))
        if carga_filas:
            crear_tabla(resumen, 3, "Distribución por carga horaria semanal", ("Carga", "Docentes"), carga_filas)

        marcaciones = _crear_pagina_dashboard(notebook, "Marcaciones")
        crear_tarjetas(marcaciones, (
            ("Docentes con incidencias", datos["marcaciones"]["con_incidencias"], ROJO),
            ("Docentes sin incidencias reportadas", datos["marcaciones"]["sin_incidencias"], VERDE),
            ("Días con timbres faltantes", datos["marcaciones"]["dias_faltantes"], ROJO),
        ))
        crear_dona(
            marcaciones, 1, "Distribución de docentes",
            (
                ("Con incidencias", datos["marcaciones"]["con_incidencias"]),
                ("Sin incidencias reportadas", datos["marcaciones"]["sin_incidencias"]),
            ),
            (ROJO, VERDE),
            datos["total_docentes"],
        )
        crear_dona(
            marcaciones, 2, "Distribución de incidencias",
            tuple(datos["marcaciones"]["incidencias"].items()),
            (ROJO, AMBAR, NARANJA, GRIS),
            sum(datos["marcaciones"]["incidencias"].values()),
        )

        atrasos = _crear_pagina_dashboard(notebook, "Atrasos")
        crear_tarjetas(atrasos, (
            ("Docentes con atrasos", datos["atrasos"]["con"], AMBAR),
            ("Sin atrasos reportados", datos["atrasos"]["sin"], VERDE),
            ("Tiempo acumulado", formato_duracion(datos["atrasos"]["total"]), AMBAR),
            ("Cantidad de incidencias", datos["atrasos"]["incidencias"], TEXTO),
        ))
        crear_dona(atrasos, 1, "Distribución de docentes", (
            ("Con atrasos", datos["atrasos"]["con"]),
            ("Sin atrasos", datos["atrasos"]["sin"]),
        ), (AMBAR, VERDE), datos["total_docentes"])
        crear_barras(atrasos, 2, "Cinco docentes con mayores atrasos", datos["atrasos"]["top"], "min", AMBAR)
        crear_tabla(atrasos, 3, "Resumen de atrasos", ("Indicador", "Valor"), (
            ("Docentes con atrasos", datos["atrasos"]["con"]),
            ("Docentes sin atrasos", datos["atrasos"]["sin"]),
            ("Tiempo acumulado", formato_duracion(datos["atrasos"]["total"])),
            ("Incidencias", datos["atrasos"]["incidencias"]),
        ))

        salidas = _crear_pagina_dashboard(notebook, "Salidas anticipadas")
        crear_tarjetas(salidas, (
            ("Con salidas anticipadas", datos["salidas"]["con"], NARANJA),
            ("Sin salidas anticipadas", datos["salidas"]["sin"], VERDE),
            ("Tiempo acumulado", formato_duracion(datos["salidas"]["total"]), NARANJA),
            ("Cantidad de incidencias", datos["salidas"]["incidencias"], TEXTO),
        ))
        crear_dona(salidas, 1, "Distribución de docentes", (
            ("Con salidas anticipadas", datos["salidas"]["con"]),
            ("Sin salidas anticipadas", datos["salidas"]["sin"]),
        ), (NARANJA, VERDE), datos["total_docentes"])
        crear_barras(salidas, 2, "Cinco docentes con mayores salidas anticipadas", datos["salidas"]["top"], "min", NARANJA)

        extra = _crear_pagina_dashboard(notebook, "Horas extra")
        crear_tarjetas(extra, (
            ("Con tiempo adicional", datos["extra"]["con"], TURQUESA),
            ("Sin tiempo adicional", datos["extra"]["sin"], VERDE),
            ("Tiempo adicional acumulado", formato_duracion(datos["extra"]["total"]), TURQUESA),
            ("Cantidad de registros", datos["extra"]["registros"], TEXTO),
        ))
        crear_dona(extra, 1, "Distribución de docentes", (
            ("Con tiempo adicional", datos["extra"]["con"]),
            ("Sin tiempo adicional", datos["extra"]["sin"]),
        ), (TURQUESA, VERDE), datos["total_docentes"])
        crear_barras(extra, 2, "Cinco docentes con mayor tiempo adicional", datos["extra"]["top"], "min", TURQUESA)
        ttk.Label(
            extra,
            text="Nota: el tiempo adicional registrado no representa necesariamente horas extraordinarias autorizadas o remunerables.",
            foreground=SECUNDARIO,
            wraplength=900,
        ).grid(row=3, column=0, sticky="w", pady=(0, 12))

        cumplimiento = _crear_pagina_dashboard(notebook, "Cumplimiento de horas")
        disponible = datos["cumplimiento"]["disponible"]
        valor_justificadas = formato_duracion(datos["cumplimiento"]["justificadas"]) if disponible else "No disponible"
        valor_por_cumplir = formato_duracion(datos["cumplimiento"]["por_cumplir"]) if disponible else "No disponible"
        valor_trabajadas = formato_duracion(datos["cumplimiento"]["trabajadas"]) if disponible else "No disponible"
        valor_faltantes = formato_duracion(datos["cumplimiento"]["faltantes"]) if disponible else "No disponible"
        crear_tarjetas(cumplimiento, (
            ("Docentes analizados", datos["total_docentes"], AZUL),
            ("Sin novedades", estado["Sin novedades"], VERDE),
            ("Con horas faltantes", estado["Con horas faltantes"], ROJO),
            ("Otras novedades", estado["Otras novedades sin déficit"], AMBAR),
            ("No evaluables", estado["No evaluables"], GRIS),
            ("Horas justificadas", valor_justificadas, VERDE),
            ("Horas por cumplir", valor_por_cumplir, AZUL),
            ("Horas trabajadas acreditadas", valor_trabajadas, TURQUESA),
            ("Horas faltantes", valor_faltantes, ROJO),
        ))
        crear_dona(cumplimiento, 1, "Estado del cumplimiento docente",
                   tuple(estado.items()), (VERDE, ROJO, AMBAR, GRIS),
                   datos["total_docentes"])

        carga_categorias = []
        carga_colores = [AZUL, TURQUESA, AMBAR, NARANJA, GRIS, VERDE]
        for carga, cantidad in carga_filas:
            carga_categorias.append((carga, cantidad))
        crear_dona(cumplimiento, 2, "Carga horaria semanal",
                   carga_categorias, carga_colores,
                   sum(cantidad for _nombre, cantidad in carga_categorias))

        semanales = datos["cumplimiento"]["semanales"]
        etiquetas_semanales = []
        for numero, inicio, fin, faltantes in semanales:
            etiqueta = f"S{numero}" if numero else f"{inicio[:5]}–{fin[:5]}"
            etiquetas_semanales.append((etiqueta, faltantes))
        crear_barras(cumplimiento, 3, "Horas faltantes por semana",
                     etiquetas_semanales, "rawmin", ROJO)

        top_faltantes = [(nombre, valor) for nombre, valor in datos["cumplimiento"]["top"]]
        crear_barras(cumplimiento, 4, "Cinco docentes con mayores déficits",
                     top_faltantes, "rawmin", ROJO)


def actualizar_dashboard_embebido(contenedor, metricas):
    for hijo in contenedor.winfo_children():
        hijo.destroy()
    contenedor.columnconfigure(0, weight=1)
    contenedor.rowconfigure(0, weight=1)
    VentanaDashboard(contenedor, metricas, embedded=True)
