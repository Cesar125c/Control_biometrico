from datetime import date, datetime, time
import calendar
import os
from pathlib import Path
import queue
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from control_biometrico.aplicacion.servicio import generar
from control_biometrico.dominio.nombres import clave
from control_biometrico.infraestructura.equivalencias import (
    guardar_equivalencias,
    leer_equivalencias,
    ruta_equivalencias,
)
from control_biometrico.infraestructura.lector_excel import (
    EQUIVALENCIAS_ANIO_BIOMETRICO,
    PeriodoOrigenRequeridoError,
    PeriodoSinRegistrosError,
    cargar,
    inspeccionar_libro,
)
from control_biometrico.infraestructura.reporte import exportar
from control_biometrico.analisis.cumplimiento_horas import calcular as calcular_cumplimiento
from control_biometrico.aplicacion.dashboard import calcular_metricas_dashboard
from control_biometrico.presentacion.dashboard import actualizar_dashboard_embebido
from control_biometrico.presentacion.desplazamiento import (
    ControladorDesplazamiento,
    crear_contenedor_scrollable,
)
from control_biometrico.aplicacion import horas_semanales


_FONDO = "#F2F4F7"
_BLANCO = "#FFFFFF"
_TEXTO = "#1F2937"
_SECUNDARIO = "#667085"
_AZUL = "#2563EB"
_AZUL_OSCURO = "#1D4ED8"
_AMBAR = "#9A5B00"
_ROJO = "#B42318"
_VERDE = "#16803C"
_AZUL_BARRA = "#3478D4"
_GRIS_GRAFICO = "#D0D5DD"


def generar_plantilla_ayuda(ruta):
    libro = Workbook()
    biometrico = libro.active
    biometrico.title = "BIOMETRICO"
    biometrico.append([
        "3. Apellidos y nombres", "4. Cedula", "7. Fecha",
        "8. Marc/Ent", "9. Marc/Sal", "9. Observaciones",
        "CCV", "SCV", "10. Justificacion",
    ])
    biometrico.append([
        "DOCENTE EJEMPLO", "0123456789", date(2026, 3, 2),
        time(8), time(16), "", "", "", "",
    ])
    biometrico.append([
        "DOCENTE EJEMPLO", "0123456789", date(2026, 3, 3),
        time(8), "", "", "", "", "",
    ])
    biometrico.append([
        "DOCENTE EJEMPLO", "0123456789", date(2026, 3, 4),
        "", time(16), "", "", "", "",
    ])
    biometrico.append([
        "DOCENTE EJEMPLO", "0123456789", date(2026, 3, 5),
        "", "", "Sin marcación", "", "", "",
    ])

    horarios = libro.create_sheet("HORARIOS AE")
    horarios.append([
        "Docente", "Dia", "Hora de entrada", "Hora de salida",
        "Feriados", "Cedula",
    ])
    for dia in ("LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES"):
        horarios.append([
            "DOCENTE EJEMPLO", dia, time(8), time(16), "", "0123456789",
        ])
    horarios.append(["DOCENTE EJEMPLO", "SABADO", None, None, "", "0123456789"])

    dedicacion = libro.create_sheet("DEDICACION")
    dedicacion.append([
        "Identificacion", "Apellidos y nombres",
        "Descripcion", "Horas devengar",
    ])
    dedicacion.append(["0123456789", "DOCENTE EJEMPLO", "JORNADA COMPLETA", 40])

    for hoja in libro.worksheets:
        for celda in hoja[1]:
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = PatternFill("solid", fgColor="176B6B")
            celda.alignment = Alignment(wrap_text=True, vertical="center")
        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = hoja.dimensions
        for fila in hoja.iter_rows(min_row=1):
            for celda in fila:
                celda.alignment = Alignment(wrap_text=True, vertical="top")
        for columna in hoja.iter_cols():
            hoja.column_dimensions[columna[0].column_letter].width = 24

    libro.save(ruta)
    return Path(ruta)


def generar_plantilla_semanal(ruta):
    libro = Workbook()
    biometrico = libro.active
    biometrico.title = "BIOMETRICO"
    biometrico.append(["Identificación", "Apellidos y nombres", "Fecha", "Entrada", "Salida", "Horas"])
    biometrico.append(["0123456789", "DOCENTE EJEMPLO", date(2026, 3, 2), time(8), time(16), 8 / 24])

    docentes = libro.create_sheet("DOCENTES")
    docentes.append(["Identificación", "Apellidos y nombres"])
    docentes.append(["0123456789", "DOCENTE EJEMPLO"])

    devengar = libro.create_sheet("DEVENGAR")
    devengar.append(["Apellidos y nombres", "Descripción", "Horas devengar"])
    devengar.append(["DOCENTE EJEMPLO", "JORNADA COMPLETA", 40])

    for hoja in libro.worksheets:
        for celda in hoja[1]:
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = PatternFill("solid", fgColor="176B6B")
            celda.alignment = Alignment(wrap_text=True, vertical="center")
        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = hoja.dimensions
        for columna in hoja.iter_cols():
            hoja.column_dimensions[columna[0].column_letter].width = 24

    libro.save(ruta)
    return Path(ruta)


def _identidades_por_nombre(jornadas):
    cedulas = {}
    for jornada in jornadas:
        nombre = clave(jornada.nombre)
        if nombre and jornada.cedula:
            cedulas.setdefault(nombre, set()).add(jornada.cedula)
    return cedulas


def _misma_ruta_archivo(ruta_a, ruta_b):
    try:
        return os.path.samefile(ruta_a, ruta_b)
    except OSError:
        return os.path.normcase(os.path.abspath(ruta_a)) == os.path.normcase(
            os.path.abspath(ruta_b)
        )


def _identidad_docente(jornada, cedulas_por_nombre=None):
    return (
        ("cedula", jornada.cedula)
        if jornada.cedula
        else ("cedula", next(iter(cedulas_por_nombre[clave(jornada.nombre)])))
        if cedulas_por_nombre and len(cedulas_por_nombre.get(clave(jornada.nombre), ())) == 1
        else ("nombre", clave(jornada.nombre))
    )


def _fecha_larga(fecha):
    dias = ("lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo")
    return f"{dias[fecha.weekday()]} {fecha:%d/%m/%Y}"


def _origen_biometrico(jornada):
    if jornada.hoja_biometrico and jornada.filas_biometricas:
        filas = ", ".join(str(fila) for fila in jornada.filas_biometricas)
        return f"Hoja {jornada.hoja_biometrico}, fila(s) {filas}"
    return jornada.hoja_biometrico or "Fila de BIOMETRICO no localizada"


def _origen_horarios(jornada, celda=""):
    if not jornada.hoja_horarios:
        return "Origen de horario no localizado"
    if celda:
        return f"Hoja {jornada.hoja_horarios}, celda {celda}"
    if jornada.filas_horario:
        filas = ", ".join(str(fila) for fila in jornada.filas_horario)
        return f"Hoja {jornada.hoja_horarios}, fila(s) {filas}"
    if jornada.fila_horario:
        return f"Hoja {jornada.hoja_horarios}, fila {jornada.fila_horario}"
    return f"Hoja {jornada.hoja_horarios}"


def _preparar_alertas(jornadas, fechas_excluidas):
    alertas = []
    notas = []
    incompletos = {}
    cedulas_por_nombre = _identidades_por_nombre(jornadas)

    def nueva(jornada, problema, verificar, origen, calculo="", fechas=None):
        fechas = fechas or ([jornada.fecha] if not jornada.revision_sin_fecha else [])
        alertas.append({
            "identidad": _identidad_docente(jornada, cedulas_por_nombre),
            "docente": jornada.nombre,
            "cedula": jornada.cedula or "—",
            "fechas": tuple(sorted(set(fechas))),
            "problema": problema,
            "verificar": verificar,
            "origen": origen,
            "calculo": calculo or "—",
        })

    for jornada in jornadas:
        if jornada.revision_sin_fecha:
            continue
        if jornada.fecha in fechas_excluidas:
            continue

        if jornada.entrada_programada is None or jornada.salida_programada is None:
            if jornada.entrada_programada is None and jornada.salida_programada is None:
                problema = "Horario ambiguo: más de una configuración para el día"
                verificar = "Revisa las filas de horario de ese día y deja una sola configuración válida."
                origen = _origen_horarios(jornada, jornada.celda_entrada_horario)
                nueva(
                    jornada, problema, verificar, origen,
                    "No se evaluaron atraso, salida anticipada ni horas extra.",
                )
            else:
                falta = "entrada" if jornada.entrada_programada is None else "salida"
                celda = jornada.celda_entrada_horario if falta == "entrada" else jornada.celda_salida_horario
                clave_incompleto = (
                    jornada.cedula or clave(jornada.nombre), falta,
                    jornada.hoja_horarios, celda or jornada.fila_horario,
                )
                info = incompletos.setdefault(clave_incompleto, {
                    "jornada": jornada, "fechas": set(), "falta": falta, "celda": celda,
                })
                info["fechas"].add(jornada.fecha)
                # Las fechas se agrupan más abajo por docente y celda de horario.

        if jornada.revision_sin_fecha:
            continue
    for info in incompletos.values():
        jornada = info["jornada"]
        falta = info["falta"]
        celda = info["celda"]
        dias = ", ".join(_fecha_larga(fecha) for fecha in sorted(info["fechas"]))
        nueva(
            jornada,
            f"Horario incompleto: falta la hora de {falta} programada.",
            "Completa esta hora en el horario y confirma que sea el turno esperado.",
            _origen_horarios(jornada, celda),
            "No se evaluaron atraso, salida anticipada ni horas extra." if falta == "entrada"
            else "No se evaluaron salida anticipada ni horas extra.",
            fechas=info["fechas"],
        )
        alertas[-1]["problema"] += f" Día(s): {dias}."

    alertas.sort(key=lambda alerta: (
        clave(alerta["docente"]), alerta["fechas"], alerta["problema"]
    ))
    notas.sort(key=lambda nota: (clave(nota["docente"]), nota["fecha"], nota["problema"]))
    return alertas, notas


def _casos_para_revisar(jornadas, fechas_excluidas):
    casos = []
    for jornada in jornadas:
        if jornada.revision_sin_fecha or jornada.fecha in fechas_excluidas:
            continue
        origen = _origen_biometrico(jornada)
        marcas = []
        if jornada.entrada_real is not None:
            marcas.append(f"Entrada {jornada.entrada_real:%H:%M}")
        elif jornada.entrada_original:
            marcas.append(f"Entrada {jornada.entrada_original}")
        if jornada.salida_real is not None:
            marcas.append(f"Salida {jornada.salida_real:%H:%M}")
        elif jornada.salida_original:
            marcas.append(f"Salida {jornada.salida_original}")
        if jornada.duplicada:
            marcas = list(jornada.marcas_fuente) or marcas
            casos.append({
                "docente": jornada.nombre, "cedula": jornada.cedula or "—",
                "fecha": jornada.fecha, "marcas": ", ".join(marcas) or "Varias filas biométricas",
                "origen": origen, "efecto": "Los cálculos de esta jornada se omiten por duplicidad.",
                "recomendacion": "Compara las filas y confirma cuál registro corresponde a la jornada.",
            })
        elif (jornada.entrada_real is not None and jornada.salida_real is not None
              and jornada.salida_real < jornada.entrada_real):
            casos.append({
                "docente": jornada.nombre, "cedula": jornada.cedula or "—",
                "fecha": jornada.fecha, "marcas": ", ".join(marcas), "origen": origen,
                "efecto": "No se calculan salida anticipada ni horas extra para esta jornada.",
                "recomendacion": "Confirma si la salida de madrugada pertenece al día siguiente.",
            })
    return casos


class _Cancelado(Exception):
    pass


class VentanaControlBiometrico:
    def __init__(self, root):
        self.root = root
        self.root.title("Control Biométrico")
        self.root.geometry("1000x800")
        self.root.minsize(760, 560)
        self.root.configure(background=_FONDO)
        self.root.protocol("WM_DELETE_WINDOW", self._cerrar)

        self.archivo = None
        self.periodos_archivo = ()
        self._ocupado = False
        self._preguntas = queue.Queue()
        self._controles = []
        self._editar_excluida = None
        self._editar_cierre = None
        self._salida_generada = None
        self._alertas_actuales = []
        self._alertas_previas = []
        self._identidades_pendientes = []
        self._casos_revision_actuales = []
        self._campos_fecha_mostrados = set()
        self._campos_fecha_activos = set()
        self._notas_actuales = []
        self._inspeccion = None
        self._inspeccion_semanal = None
        self._datos_dashboard = None
        self._cargando_archivo_inicial = False
        self._error_acceso = False
        self._controlador_desplazamiento = ControladorDesplazamiento()
        self._modalidad = tk.StringVar(value="completo")
        self._fechas_no_laborables_semanales = set()

        self._archivo_var = tk.StringVar(value="Ningún Excel seleccionado")
        self._estado_archivo_var = tk.StringVar(value="Selecciona un libro Excel para empezar.")
        self._pestana_bio_var = tk.StringVar()
        self._pestana_horarios_var = tk.StringVar()
        self._pestana_dedicacion_var = tk.StringVar()
        self._pestana_bio_error_var = tk.StringVar()
        self._pestana_horarios_error_var = tk.StringVar()
        self._pestana_dedicacion_error_var = tk.StringVar()
        self._hojas_semanales = {
            rol: tk.StringVar() for rol in ("biometrico", "docentes", "devengar")
        }
        self._errores_hojas_semanales = {
            rol: tk.StringVar() for rol in ("biometrico", "docentes", "devengar")
        }
        self._periodo_var = tk.StringVar()
        self._periodo_info_var = tk.StringVar(value="Período del archivo: —    Período del reporte: —")
        self._periodo_error_var = tk.StringVar()
        self._fecha_no_laborable_var = tk.StringVar()
        self._fecha_no_laborable_error_var = tk.StringVar()
        self._excluida_fecha_var = tk.StringVar()
        self._excluida_error_var = tk.StringVar()
        self._cierre_fecha_var = tk.StringVar()
        self._cierre_hora_var = tk.StringVar()
        self._cierre_error_var = tk.StringVar()
        self._excepciones_aviso_var = tk.StringVar(
            value="Si una fecha está excluida y también tiene un cierre, prevalece la exclusión."
        )
        self._reporte_estado_var = tk.StringVar(value="El resumen aparecerá aquí al generar un reporte.")

        self._configurar_estilos()
        self._construir_interfaz()
        self._validar_periodo()
        self.root.after(100, self._revisar_mensajes)

    def _configurar_estilos(self):
        estilo = ttk.Style(self.root)
        try:
            estilo.theme_use("vista")
        except tk.TclError:
            try:
                estilo.theme_use("clam")
            except tk.TclError:
                pass
        estilo.configure("App.TFrame", background=_FONDO)
        estilo.configure("Panel.TFrame", background=_BLANCO)
        estilo.configure(
            "Section.TLabelframe",
            background=_BLANCO,
            bordercolor="#D9DEE7",
            relief="solid",
            padding=16,
        )
        estilo.configure(
            "Section.TLabelframe.Label",
            background=_BLANCO,
            foreground=_TEXTO,
            font=("Segoe UI Semibold", 11),
        )
        estilo.configure("TLabel", background=_BLANCO, foreground=_TEXTO, font=("Segoe UI", 10))
        estilo.configure("Muted.TLabel", foreground=_SECUNDARIO)
        estilo.configure("Title.TLabel", background=_FONDO, foreground=_TEXTO, font=("Segoe UI Semibold", 23))
        estilo.configure("Subtitle.TLabel", background=_FONDO, foreground=_SECUNDARIO, font=("Segoe UI", 10))
        estilo.configure("Error.TLabel", foreground=_ROJO, font=("Segoe UI", 9))
        estilo.configure("Warning.TLabel", foreground=_AMBAR, font=("Segoe UI", 9))
        estilo.configure("Success.TLabel", foreground=_VERDE, font=("Segoe UI", 9))
        estilo.configure("TEntry", padding=(8, 6), font=("Segoe UI", 10))
        estilo.configure("TButton", padding=(11, 7), font=("Segoe UI", 9))
        estilo.configure(
            "Primary.TButton",
            background=_AZUL,
            foreground=_BLANCO,
            padding=(18, 10),
            font=("Segoe UI Semibold", 10),
        )
        estilo.map(
            "Primary.TButton",
            background=[("disabled", "#D0D5DD"), ("active", _AZUL_OSCURO), ("!disabled", _AZUL)],
            foreground=[("disabled", "#344054"), ("!disabled", _BLANCO)],
        )
        estilo.configure(
            "Treeview",
            background=_BLANCO,
            fieldbackground=_BLANCO,
            foreground=_TEXTO,
            rowheight=27,
            font=("Segoe UI", 9),
        )
        estilo.configure("Treeview.Heading", font=("Segoe UI Semibold", 9), foreground=_TEXTO)
        estilo.configure(
            "CompactMetric.TLabel", background=_BLANCO, foreground=_TEXTO,
            font=("Segoe UI Semibold", 17),
        )

    def _construir_interfaz(self):
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        desplazable = ttk.Frame(self.root, style="App.TFrame")
        desplazable.grid(row=0, column=0, sticky="nsew")
        desplazable.columnconfigure(0, weight=1)
        desplazable.rowconfigure(0, weight=1)
        self._canvas = tk.Canvas(
            desplazable, background=_FONDO, highlightthickness=0, borderwidth=0
        )
        self._canvas.grid(row=0, column=0, sticky="nsew")
        self._scrollbar = ttk.Scrollbar(
            desplazable, orient="vertical", command=self._canvas.yview
        )
        self._scrollbar.grid(row=0, column=1, sticky="ns")
        self._canvas.configure(yscrollcommand=self._scrollbar.set)
        self._canvas.configure(yscrollincrement=12)

        contenedor = ttk.Frame(
            self._canvas, style="App.TFrame", padding=(26, 18, 26, 18)
        )
        self._contenido_id = self._canvas.create_window(
            (0, 0), window=contenedor, anchor="nw"
        )
        contenedor.bind("<Configure>", self._ajustar_region_desplazamiento)
        self._canvas.bind("<Configure>", self._ajustar_ancho_contenido)
        self._controlador_desplazamiento.enlazar_toplevel(self.root)
        self._controlador_desplazamiento.registrar_canvas(
            self._canvas,
            scrollbar=self._scrollbar,
            contenido=contenedor,
        )
        self._canvas.bind("<Button-1>", lambda _evento: self._canvas.focus_set())
        self._canvas.bind("<KeyPress-Up>", lambda _evento: self._desplazar_canvas(-1))
        self._canvas.bind("<KeyPress-Down>", lambda _evento: self._desplazar_canvas(1))
        self._canvas.bind("<KeyPress-Prior>", lambda _evento: self._desplazar_canvas(-8))
        self._canvas.bind("<KeyPress-Next>", lambda _evento: self._desplazar_canvas(8))
        contenedor.columnconfigure(0, weight=1)

        cabecera = ttk.Frame(contenedor, style="App.TFrame")
        cabecera.grid(row=0, column=0, sticky="ew", pady=(0, 16))
        ttk.Label(cabecera, text="Control Biométrico", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            cabecera,
            text="Prepara el período, revisa excepciones y genera tu reporte Excel.",
            style="Subtitle.TLabel",
        ).pack(anchor="w", pady=(3, 0))
        selector_modalidad = ttk.Frame(cabecera, style="App.TFrame")
        selector_modalidad.pack(anchor="w", pady=(10, 0))
        ttk.Label(selector_modalidad, text="Modalidad:").pack(side="left", padx=(0, 8))
        ttk.Radiobutton(selector_modalidad, text="Análisis completo de asistencia",
                        variable=self._modalidad, value="completo",
                        command=self._cambiar_modalidad).pack(side="left", padx=(0, 12))
        ttk.Radiobutton(selector_modalidad, text="Horas trabajadas semanales",
                        variable=self._modalidad, value="semanal",
                        command=self._cambiar_modalidad).pack(side="left")

        inicio = ttk.LabelFrame(
            contenedor, text="Antes de comenzar", style="Section.TLabelframe"
        )
        inicio.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        self._seccion_inicio = inicio
        inicio.columnconfigure(0, weight=1)
        texto_inicio = (
            "Control Biométrico analiza la asistencia docente de un mes. Compara los "
            "timbres de entrada y salida con los horarios programados y genera un "
            "reporte de marcaciones faltantes, atrasos, salidas anticipadas y horas "
            "extra. Si encuentra datos que necesitan confirmación, los muestra en "
            "Alertas del análisis."
        )
        self._guia_inicio_label = ttk.Label(
            inicio, text=texto_inicio, wraplength=760, justify="left"
        )
        self._guia_inicio_label.grid(row=0, column=0, sticky="ew", padx=(0, 14))
        ttk.Button(
            inicio, text="Ver formato del Excel", command=self._mostrar_guia_excel
        ).grid(row=0, column=1, sticky="e")
        ttk.Button(
            inicio, text="Funcionamiento e indicaciones",
            command=self._mostrar_guia_funcionamiento,
        ).grid(row=0, column=2, sticky="e", padx=(8, 0))
        inicio.bind(
            "<Configure>",
            lambda evento: self._guia_inicio_label.configure(
                wraplength=max(320, evento.width - 220)
            ),
        )

        archivo = ttk.LabelFrame(
            contenedor, text="Archivo y período", style="Section.TLabelframe"
        )
        self.archivo_frame = archivo
        archivo.grid(row=2, column=0, sticky="ew", pady=(0, 12))
        archivo.columnconfigure(1, weight=1)
        self.boton_archivo = ttk.Button(
            archivo, text="Seleccionar Excel", command=self._seleccionar_excel
        )
        self.boton_archivo.grid(row=0, column=0, sticky="w", padx=(0, 12), pady=(0, 8))
        self._registrar_control(self.boton_archivo)
        ttk.Label(
            archivo,
            textvariable=self._archivo_var,
            style="Muted.TLabel",
            anchor="w",
        ).grid(row=0, column=1, sticky="ew", pady=(0, 8))
        self.boton_reintentar = ttk.Button(
            archivo, text="Reintentar", command=self._reintentar_archivo
        )
        self.boton_reintentar.grid(row=0, column=2, sticky="e", padx=(10, 0), pady=(0, 8))
        self.boton_reintentar.grid_remove()
        ttk.Label(archivo, text="Período del reporte", width=22).grid(
            row=1, column=0, sticky="w", padx=(0, 12)
        )
        self.periodo_entry = ttk.Entry(
            archivo, textvariable=self._periodo_var, width=14
        )
        self.periodo_entry.grid(row=1, column=1, sticky="w")
        self._registrar_control(self.periodo_entry)
        self.periodo_entry.bind("<KeyRelease>", lambda _event: self._validar_periodo())
        ttk.Label(
            archivo,
            text="Formato MM/AAAA",
            style="Muted.TLabel",
        ).grid(row=1, column=2, sticky="w", padx=(10, 0))
        self._periodo_error_label = ttk.Label(
            archivo, textvariable=self._periodo_error_var, style="Error.TLabel"
        )
        self._periodo_error_label.grid(row=2, column=1, columnspan=2, sticky="w", pady=(3, 0))
        self._estado_archivo_label = ttk.Label(
            archivo,
            textvariable=self._estado_archivo_var,
            style="Muted.TLabel",
        )
        self._estado_archivo_label.grid(row=3, column=0, columnspan=3, sticky="w", pady=(8, 0))
        self._periodo_info_label = ttk.Label(
            archivo,
            textvariable=self._periodo_info_var,
            style="Muted.TLabel",
        )
        self._periodo_info_label.grid(row=4, column=0, columnspan=2, sticky="w", pady=(3, 0))
        self.boton_formato_semanal = ttk.Button(
            archivo, text="Formato semanal", command=self._mostrar_guia_semanal_excel
        )
        self.boton_formato_semanal.grid(row=4, column=2, sticky="e", pady=(3, 0))
        self.boton_formato_semanal.grid_remove()
        self._etiqueta_pestana_bio = ttk.Label(archivo, text="Pestaña de timbradas", width=22)
        self._etiqueta_pestana_bio.grid(
            row=5, column=0, sticky="w", padx=(0, 12), pady=(10, 0)
        )
        self.pestana_bio_combo = ttk.Combobox(
            archivo, textvariable=self._pestana_bio_var, state="normal"
        )
        self.pestana_bio_combo.grid(row=5, column=1, columnspan=2, sticky="ew", pady=(10, 0))
        self.pestana_bio_combo.bind("<<ComboboxSelected>>", self._al_cambiar_pestana_bio)
        self.pestana_bio_combo.bind("<FocusOut>", self._al_cambiar_pestana_bio)
        self._etiqueta_error_pestana_bio = ttk.Label(
            archivo, textvariable=self._pestana_bio_error_var, style="Error.TLabel"
        )
        self._etiqueta_error_pestana_bio.grid(
            row=6, column=1, columnspan=2, sticky="w", pady=(2, 0)
        )
        self._etiqueta_pestana_horarios = ttk.Label(archivo, text="Pestaña de horarios", width=22)
        self._etiqueta_pestana_horarios.grid(
            row=7, column=0, sticky="w", padx=(0, 12), pady=(7, 0)
        )
        self.pestana_horarios_combo = ttk.Combobox(
            archivo, textvariable=self._pestana_horarios_var, state="normal"
        )
        self.pestana_horarios_combo.grid(row=7, column=1, columnspan=2, sticky="ew", pady=(7, 0))
        self.pestana_horarios_combo.bind("<<ComboboxSelected>>", self._al_cambiar_pestana_horarios)
        self.pestana_horarios_combo.bind("<FocusOut>", self._al_cambiar_pestana_horarios)
        self._etiqueta_error_pestana_horarios = ttk.Label(
            archivo, textvariable=self._pestana_horarios_error_var, style="Error.TLabel"
        )
        self._etiqueta_error_pestana_horarios.grid(
            row=8, column=1, columnspan=2, sticky="w", pady=(2, 0)
        )
        self._etiqueta_pestana_dedicacion = ttk.Label(archivo, text="Pestaña de dedicación", width=22)
        self._etiqueta_pestana_dedicacion.grid(
            row=9, column=0, sticky="w", padx=(0, 12), pady=(7, 0)
        )
        self.pestana_dedicacion_combo = ttk.Combobox(
            archivo, textvariable=self._pestana_dedicacion_var, state="normal"
        )
        self.pestana_dedicacion_combo.grid(row=9, column=1, columnspan=2, sticky="ew", pady=(7, 0))
        self.pestana_dedicacion_combo.bind("<<ComboboxSelected>>", self._al_cambiar_pestana_dedicacion)
        self.pestana_dedicacion_combo.bind("<FocusOut>", self._al_cambiar_pestana_dedicacion)
        self._etiqueta_error_pestana_dedicacion = ttk.Label(
            archivo, textvariable=self._pestana_dedicacion_error_var, style="Error.TLabel"
        )
        self._etiqueta_error_pestana_dedicacion.grid(
            row=10, column=1, columnspan=2, sticky="w", pady=(2, 0)
        )

        self._panel_no_laborables = ttk.LabelFrame(
            archivo, text="Días no laborables", style="Section.TLabelframe"
        )
        self._panel_no_laborables.grid(row=11, column=0, columnspan=3, sticky="ew", pady=(12, 0))
        self._panel_no_laborables.columnconfigure(0, weight=1)
        formulario_no_laborables = ttk.Frame(self._panel_no_laborables, style="Panel.TFrame")
        formulario_no_laborables.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        self.semanal_fecha_entry = ttk.Entry(
            formulario_no_laborables, textvariable=self._fecha_no_laborable_var, width=16
        )
        self.semanal_fecha_entry.grid(row=0, column=0, sticky="w", padx=(0, 6))
        self._registrar_control(self.semanal_fecha_entry)
        self.semanal_fecha_entry.bind(
            "<FocusIn>", lambda evento: self._enfocar_fecha(evento, self._fecha_no_laborable_var)
        )
        self.semanal_fecha_entry.bind(
            "<FocusOut>", lambda evento: self._salir_campo_fecha(evento, self.semanal_fecha_entry)
        )
        self.semanal_fecha_calendario = ttk.Button(
            formulario_no_laborables, text="Calendario…",
            command=lambda: self._elegir_fecha(self._fecha_no_laborable_var, self.semanal_fecha_entry),
        )
        self.semanal_fecha_calendario.grid(row=0, column=1, padx=(0, 6))
        self._registrar_control(self.semanal_fecha_calendario)
        ttk.Label(formulario_no_laborables, text="DD/MM/AAAA", style="Muted.TLabel").grid(
            row=0, column=2, padx=(0, 8)
        )
        self.semanal_fecha_agregar = ttk.Button(
            formulario_no_laborables, text="Agregar", command=self._agregar_fecha_no_laborable
        )
        self.semanal_fecha_agregar.grid(row=0, column=3, padx=(0, 6))
        self._registrar_control(self.semanal_fecha_agregar)
        self.semanal_fecha_quitar = ttk.Button(
            formulario_no_laborables, text="Eliminar seleccionada",
            command=self._quitar_fecha_no_laborable,
        )
        self.semanal_fecha_quitar.grid(row=0, column=4)
        self._registrar_control(self.semanal_fecha_quitar)
        ttk.Label(
            self._panel_no_laborables, textvariable=self._fecha_no_laborable_error_var,
            style="Error.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(0, 4))
        self.semanal_fechas_tree = ttk.Treeview(
            self._panel_no_laborables, columns=("fecha",), show="headings", height=3,
            selectmode="browse",
        )
        self.semanal_fechas_tree.heading("fecha", text="Fecha no laborable")
        self.semanal_fechas_tree.column("fecha", anchor="w", width=150)
        self.semanal_fechas_tree.grid(row=2, column=0, sticky="ew")
        self._panel_no_laborables.grid_remove()

        excepciones = ttk.LabelFrame(
            contenedor, text="Excepciones", style="Section.TLabelframe"
        )
        excepciones.grid(row=4, column=0, sticky="nsew", pady=(0, 12))
        self._seccion_excepciones = excepciones
        excepciones.columnconfigure(0, weight=1, uniform="excepciones")
        excepciones.columnconfigure(1, weight=1, uniform="excepciones")
        excepciones.rowconfigure(0, weight=1)
        self._construir_lista_excluidas(excepciones)
        self._construir_lista_cierres(excepciones)
        ttk.Label(
            excepciones,
            textvariable=self._excepciones_aviso_var,
            style="Warning.TLabel",
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(10, 0))

        reporte = ttk.LabelFrame(
            contenedor, text="Reporte", style="Section.TLabelframe"
        )
        advertencias = ttk.LabelFrame(
            contenedor, text="Advertencias y recomendaciones", style="Section.TLabelframe"
        )
        advertencias.grid(row=3, column=0, sticky="ew", pady=(0, 12))
        self._seccion_advertencias = advertencias
        advertencias.columnconfigure(0, weight=1)
        advertencias.rowconfigure(0, weight=1)
        texto_advertencias = ttk.Frame(advertencias, style="Panel.TFrame")
        texto_advertencias.grid(row=0, column=0, sticky="ew")
        texto_advertencias.columnconfigure(0, weight=1)
        self._advertencias_text = tk.Text(
            texto_advertencias, height=8, wrap="word", relief="solid", borderwidth=1,
            background=_BLANCO, foreground=_TEXTO, font=("Segoe UI", 9),
            padx=10, pady=8,
        )
        barra_advertencias = ttk.Scrollbar(
            texto_advertencias, orient="vertical", command=self._advertencias_text.yview
        )
        self._advertencias_text.configure(yscrollcommand=barra_advertencias.set)
        self._advertencias_text.grid(row=0, column=0, sticky="ew")
        barra_advertencias.grid(row=0, column=1, sticky="ns")
        self._actualizar_advertencias()

        reporte.grid(row=5, column=0, sticky="nsew")
        reporte.columnconfigure(0, weight=1)
        reporte.rowconfigure(2, weight=1)
        self._reporte_estado_label = ttk.Label(
            reporte,
            textvariable=self._reporte_estado_var,
            style="Muted.TLabel",
            anchor="w",
        )
        self._reporte_estado_label.grid(row=0, column=0, sticky="ew", pady=(0, 8))

        grafico = ttk.LabelFrame(
            reporte, text="Resumen visual del período", style="Section.TLabelframe"
        )
        grafico.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        grafico.columnconfigure(0, weight=1)
        grafico.rowconfigure(0, weight=1)
        self._dashboard_embebido = grafico
        ttk.Label(
            grafico,
            text="Genera un reporte para completar el dashboard estadístico.",
            style="Muted.TLabel",
            anchor="center",
        ).grid(row=0, column=0, sticky="ew", pady=30)

        self._detalle_visible = False
        self.detalle_excel_boton = ttk.Button(
            reporte, text="Detalle del Excel  ▸", command=self._alternar_detalle_excel
        )
        self.detalle_excel_boton.grid(row=3, column=0, sticky="w", pady=(0, 5))
        self.detalle_excel = ttk.Frame(reporte, style="Panel.TFrame")
        self.detalle_excel.grid(row=4, column=0, sticky="ew")
        self.detalle_excel.columnconfigure(0, weight=1)
        self.resumen = ttk.Treeview(
            self.detalle_excel,
            columns=("pestana", "personas"),
            show="headings",
            height=4,
            selectmode="browse",
        )
        self.resumen.heading("pestana", text="Pestaña")
        self.resumen.heading("personas", text="Personas")
        self.resumen.column("pestana", width=260, anchor="w")
        self.resumen.column("personas", width=100, anchor="center", stretch=False)
        self.resumen.grid(row=0, column=0, sticky="ew")
        self.resumen_empty = ttk.Label(
            self.detalle_excel, text="Aún no se ha generado un reporte.", style="Muted.TLabel"
        )
        self.resumen_empty.grid(row=1, column=0, sticky="w", pady=(5, 0))

        self.reporte_nombre_var = tk.StringVar(value="")
        self.reporte_path_var = tk.StringVar(value="")
        ttk.Label(
            self.detalle_excel,
            textvariable=self.reporte_nombre_var,
            style="Muted.TLabel",
            anchor="w",
        ).grid(row=2, column=0, sticky="ew", pady=(10, 2))
        self._reporte_path_label = ttk.Label(
            self.detalle_excel,
            textvariable=self.reporte_path_var,
            style="Muted.TLabel",
            anchor="w",
            wraplength=900,
        )
        self._reporte_path_label.grid(row=3, column=0, sticky="ew")
        self.detalle_excel.grid_remove()

        barra_acciones = ttk.Frame(self.root, style="Panel.TFrame", padding=(26, 12))
        barra_acciones.grid(row=1, column=0, sticky="ew")
        barra_acciones.columnconfigure(0, weight=1)
        self._estado_proceso_footer = ttk.Label(
            barra_acciones,
            textvariable=self._reporte_estado_var,
            style="Muted.TLabel",
            anchor="w",
        )
        self._estado_proceso_footer.grid(
            row=0, column=0, columnspan=4, sticky="ew", pady=(0, 6)
        )
        self._estado_proceso_footer.grid_remove()
        self.boton_generar = tk.Button(
            barra_acciones,
            text="Generar reporte",
            command=self._generar_reporte,
            state=tk.DISABLED,
            background="#D0D5DD",
            foreground="#344054",
            activebackground=_AZUL_OSCURO,
            activeforeground=_BLANCO,
            disabledforeground="#344054",
            relief="flat",
            borderwidth=0,
            padx=18,
            pady=9,
            width=18,
            font=("Segoe UI Semibold", 10),
            cursor="hand2",
        )
        self.boton_generar.grid(row=1, column=1, padx=(0, 8))
        self.boton_abrir = ttk.Button(
            barra_acciones,
            text="Abrir Excel",
            command=self._abrir_excel,
            state="disabled",
        )
        self.boton_abrir.grid(row=1, column=2)
        self.progreso = ttk.Progressbar(barra_acciones, mode="indeterminate", length=120)
        self.progreso.grid(row=1, column=3, padx=(12, 0))
        self.progreso.grid_remove()

    def _actualizar_advertencias(self, datos=None):
        if datos is not None:
            self._alertas_previas, self._identidades_pendientes, self._casos_revision_actuales = datos
        self._advertencias_text.configure(state="normal")
        self._advertencias_text.delete("1.0", "end")
        self._advertencias_text.insert("end", "Revisar archivo\n")
        filas_invalidas = ()
        hoja_bio = self._pestana_bio_var.get()
        if self._inspeccion and hoja_bio:
            filas_invalidas = self._inspeccion.get("fechas_invalidas", {}).get(hoja_bio, ())
        if filas_invalidas:
            self._advertencias_text.insert(
                "end", f"Fechas inválidas: {len(filas_invalidas)} en {hoja_bio}, "
                f"fila(s) {', '.join(map(str, filas_invalidas))}. No se usarán esas filas.\n"
            )
        for alerta in self._alertas_previas:
            fechas = ", ".join(_fecha_larga(fecha) for fecha in alerta["fechas"])
            self._advertencias_text.insert(
                "end", f"{alerta['docente']} · {alerta['problema']}\n"
                f"Origen: {alerta['origen']} · {fechas}. Afectación: {alerta['calculo']}\n"
            )
        for identidad in self._identidades_pendientes:
            self._advertencias_text.insert(
                "end", f"{identidad['problema']} · Docente: {identidad['docente']} "
                f"(cédula {identidad['cedula']}). Origen: {identidad['origen']}. "
                f"Afectación: no se vincularon automáticamente sus marcaciones.\n"
            )
        if not filas_invalidas and not self._alertas_previas and not self._identidades_pendientes:
            if self._inspeccion is None:
                self._advertencias_text.insert("end", "Selecciona un Excel para revisar el archivo.\n")
            elif datos is None:
                self._advertencias_text.insert("end", "No se detectaron fechas inválidas.\n")
            else:
                self._advertencias_text.insert("end", "No se detectaron problemas adicionales del archivo.\n")
        self._advertencias_text.insert("end", "\nCasos para revisar\n")
        if not self._casos_revision_actuales:
            self._advertencias_text.insert("end", "No se encontraron casos que requieran revisión.\n")
        else:
            for caso in self._casos_revision_actuales:
                self._advertencias_text.insert(
                    "end", f"{caso['docente']} · Cédula {caso['cedula']} · "
                    f"{caso['fecha']:%d/%m/%Y}: {caso['marcas']}\n"
                    f"Origen: {caso['origen']}. Afectación: {caso['efecto']} "
                    f"Recomendación: {caso['recomendacion']}\n"
                )
        self._advertencias_text.configure(state="disabled")

    def _ajustar_region_desplazamiento(self, _evento=None):
        self._canvas.configure(scrollregion=self._canvas.bbox("all"))

    def _ajustar_ancho_contenido(self, evento):
        self._canvas.itemconfigure(self._contenido_id, width=evento.width)
        self._reporte_path_label.configure(wraplength=max(320, evento.width - 70))

    def _desplazar_canvas(self, unidades):
        if self._canvas.winfo_exists():
            self._canvas.yview_scroll(unidades, "units")
        return "break"

    def _alternar_detalle_excel(self):
        self._detalle_visible = not self._detalle_visible
        if self._detalle_visible:
            self.detalle_excel.grid()
            self.detalle_excel_boton.configure(text="Detalle del Excel  ▾")
        else:
            self.detalle_excel.grid_remove()
            self.detalle_excel_boton.configure(text="Detalle del Excel  ▸")

    def _restablecer_panel_ejecucion(self):
        self._alertas_actuales = []
        self._notas_actuales = []
        contenedor = getattr(self, "_dashboard_embebido", None)
        if contenedor is not None:
            actualizar_dashboard_embebido(
                contenedor,
                {
                    "periodo": "—",
                    "fechas_excluidas": (),
                    "salidas_excepcionales": (),
                    "total_docentes": 0,
                    "dias_timbres_faltantes": 0,
                    "minutos_atraso": 0,
                    "minutos_salidas": 0,
                    "minutos_extra": 0,
                    "horas_faltantes": 0,
                    "marcaciones": {"con_incidencias": 0, "sin_incidencias": 0, "dias_faltantes": 0,
                                    "incidencias": {}},
                    "atrasos": {"con": 0, "sin": 0, "total": 0, "incidencias": 0, "top": []},
                    "salidas": {"con": 0, "sin": 0, "total": 0, "incidencias": 0, "top": []},
                    "extra": {"con": 0, "sin": 0, "total": 0, "registros": 0, "top": []},
                    "cumplimiento": {
                        "estados": {"Sin novedades": 0, "Con horas faltantes": 0,
                                    "Otras novedades sin déficit": 0, "No evaluables": 0},
                        "cargas": {}, "justificadas": 0, "por_cumplir": 0,
                        "trabajadas": 0, "faltantes": 0, "semanales": [],
                        "top": [], "disponible": False,
                    },
                },
            )

    def _construir_lista_excluidas(self, parent):
        panel = ttk.Frame(parent, style="Panel.TFrame", padding=(0, 0, 10, 0))
        panel.grid(row=0, column=0, sticky="nsew")
        panel.columnconfigure(0, weight=1)
        panel.rowconfigure(3, weight=1)
        ttk.Label(panel, text="Fechas excluidas", font=("Segoe UI Semibold", 10)).grid(
            row=0, column=0, sticky="w"
        )
        formulario = ttk.Frame(panel, style="Panel.TFrame")
        formulario.grid(row=1, column=0, sticky="ew", pady=(7, 4))
        formulario.columnconfigure(0, weight=1)
        self.excluida_entry = ttk.Entry(formulario, textvariable=self._excluida_fecha_var)
        self.excluida_entry.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        self._registrar_control(self.excluida_entry)
        self.excluida_entry.bind("<KeyRelease>", lambda _event: self._actualizar_estado_generar())
        self.excluida_entry.bind(
            "<FocusIn>", lambda evento: self._enfocar_fecha(evento, self._excluida_fecha_var)
        )
        self.excluida_entry.bind(
            "<FocusOut>", lambda evento: self._salir_campo_fecha(evento, self.excluida_entry)
        )
        ttk.Button(formulario, text="Calendario…", command=lambda: self._elegir_fecha(self._excluida_fecha_var, self.excluida_entry)).grid(row=0, column=2, padx=(6, 0))
        ttk.Label(formulario, text="DD/MM/AAAA", style="Muted.TLabel").grid(
            row=0, column=1, sticky="w"
        )
        self._error_excluida = ttk.Label(
            panel, textvariable=self._excluida_error_var, style="Error.TLabel"
        )
        self._error_excluida.grid(row=2, column=0, sticky="ew", pady=(0, 4))
        self.excluidas_tree = ttk.Treeview(
            panel, columns=("fecha",), show="headings", height=4, selectmode="browse"
        )
        self.excluidas_tree.heading("fecha", text="Fecha excluida")
        self.excluidas_tree.column("fecha", anchor="w")
        self.excluidas_tree.grid(row=3, column=0, sticky="nsew")
        self.excluidas_tree.bind("<Double-1>", lambda _event: self._editar_excluida())
        self._registrar_control(self.excluidas_tree)
        self._excluidas_vacio = ttk.Label(
            panel, text="Sin fechas excluidas.", style="Muted.TLabel"
        )
        self._excluidas_vacio.grid(row=4, column=0, sticky="w", pady=(3, 0))
        acciones = ttk.Frame(panel, style="Panel.TFrame")
        acciones.grid(row=5, column=0, sticky="w", pady=(8, 0))
        self.excluida_accion = ttk.Button(
            acciones, text="Agregar", command=self._guardar_excluida
        )
        self.excluida_accion.grid(row=0, column=0, padx=(0, 6), sticky="w")
        self._registrar_control(self.excluida_accion)
        self.excluida_editar = ttk.Button(
            acciones, text="Editar", command=self._editar_excluida
        )
        self.excluida_editar.grid(row=0, column=1, padx=(0, 6), sticky="w")
        self._registrar_control(self.excluida_editar)
        self.excluida_quitar = ttk.Button(
            acciones, text="Quitar", command=self._quitar_excluida
        )
        self.excluida_quitar.grid(row=0, column=2, sticky="w")
        self._registrar_control(self.excluida_quitar)
        self.excluida_cancelar = ttk.Button(
            acciones,
            text="Cancelar edición",
            command=self._cancelar_edicion_excluida,
        )
        self.excluida_cancelar.grid(
            row=1, column=0, columnspan=3, sticky="w", pady=(6, 0)
        )
        self.excluida_cancelar.grid_remove()
        self._registrar_control(self.excluida_cancelar)

    def _construir_lista_cierres(self, parent):
        panel = ttk.Frame(parent, style="Panel.TFrame", padding=(10, 0, 0, 0))
        panel.grid(row=0, column=1, sticky="nsew")
        panel.columnconfigure(0, weight=1)
        panel.rowconfigure(3, weight=1)
        ttk.Label(panel, text="Cierres anticipados", font=("Segoe UI Semibold", 10)).grid(
            row=0, column=0, sticky="w"
        )
        formulario = ttk.Frame(panel, style="Panel.TFrame")
        formulario.grid(row=1, column=0, sticky="ew", pady=(7, 4))
        self.cierre_fecha_entry = ttk.Entry(formulario, textvariable=self._cierre_fecha_var, width=12)
        self.cierre_fecha_entry.grid(row=0, column=0, padx=(0, 5), sticky="w")
        self._registrar_control(self.cierre_fecha_entry)
        self.cierre_fecha_entry.bind("<KeyRelease>", lambda _event: self._actualizar_estado_generar())
        self.cierre_fecha_entry.bind(
            "<FocusIn>", lambda evento: self._enfocar_fecha(evento, self._cierre_fecha_var)
        )
        self.cierre_fecha_entry.bind(
            "<FocusOut>", lambda evento: self._salir_campo_fecha(evento, self.cierre_fecha_entry)
        )
        ttk.Button(formulario, text="…", width=3, command=lambda: self._elegir_fecha(self._cierre_fecha_var, self.cierre_fecha_entry)).grid(row=0, column=4, padx=(2, 0))
        ttk.Label(formulario, text="DD/MM/AAAA", style="Muted.TLabel").grid(
            row=0, column=1, padx=(0, 8)
        )
        self.cierre_hora_entry = ttk.Combobox(formulario, textvariable=self._cierre_hora_var, width=6, values=tuple(f"{h:02d}:{m:02d}" for h in range(24) for m in range(60)))
        self.cierre_hora_entry.grid(row=0, column=2, padx=(10, 5))
        self._registrar_control(self.cierre_hora_entry)
        self.cierre_hora_entry.bind("<KeyRelease>", lambda _event: self._actualizar_estado_generar())
        ttk.Label(formulario, text="HH:MM", style="Muted.TLabel").grid(
            row=0, column=3, padx=(0, 8)
        )
        self._error_cierre = ttk.Label(
            panel, textvariable=self._cierre_error_var, style="Error.TLabel"
        )
        self._error_cierre.grid(row=2, column=0, sticky="ew", pady=(0, 4))
        self.cierres_tree = ttk.Treeview(
            panel,
            columns=("fecha", "hora"),
            show="headings",
            height=4,
            selectmode="browse",
        )
        self.cierres_tree.heading("fecha", text="Fecha")
        self.cierres_tree.heading("hora", text="Hora de cierre")
        self.cierres_tree.column("fecha", width=145, anchor="w")
        self.cierres_tree.column("hora", width=120, anchor="w")
        self.cierres_tree.grid(row=3, column=0, sticky="nsew")
        self.cierres_tree.bind("<Double-1>", lambda _event: self._editar_cierre())
        self._registrar_control(self.cierres_tree)
        self._cierres_vacio = ttk.Label(
            panel, text="Sin cierres anticipados.", style="Muted.TLabel"
        )
        self._cierres_vacio.grid(row=4, column=0, sticky="w", pady=(3, 0))
        acciones = ttk.Frame(panel, style="Panel.TFrame")
        acciones.grid(row=5, column=0, sticky="w", pady=(8, 0))
        self.cierre_accion = ttk.Button(
            acciones, text="Agregar", command=self._guardar_cierre
        )
        self.cierre_accion.grid(row=0, column=0, padx=(0, 6), sticky="w")
        self._registrar_control(self.cierre_accion)
        self.cierre_editar = ttk.Button(
            acciones, text="Editar", command=self._editar_cierre
        )
        self.cierre_editar.grid(row=0, column=1, padx=(0, 6), sticky="w")
        self._registrar_control(self.cierre_editar)
        self.cierre_quitar = ttk.Button(
            acciones, text="Quitar", command=self._quitar_cierre
        )
        self.cierre_quitar.grid(row=0, column=2, sticky="w")
        self._registrar_control(self.cierre_quitar)
        self.cierre_cancelar = ttk.Button(
            acciones,
            text="Cancelar edición",
            command=self._cancelar_edicion_cierre,
        )
        self.cierre_cancelar.grid(
            row=1, column=0, columnspan=3, sticky="w", pady=(6, 0)
        )
        self.cierre_cancelar.grid_remove()
        self._registrar_control(self.cierre_cancelar)

    def _registrar_control(self, widget):
        self._controles.append(widget)

    def _enfocar_fecha(self, evento, variable):
        campo = evento.widget
        if campo in self._campos_fecha_mostrados or campo in self._campos_fecha_activos:
            return
        self._campos_fecha_mostrados.add(campo)
        self.root.after_idle(lambda: self._elegir_fecha(variable, campo))

    def _salir_campo_fecha(self, evento, campo):
        if campo not in self._campos_fecha_activos:
            self._campos_fecha_mostrados.discard(campo)

    def _elegir_fecha(self, variable, campo=None):
        if self._campos_fecha_activos:
            return
        if campo is None:
            campo = self.excluida_entry if variable is self._excluida_fecha_var else self.cierre_fecha_entry
        self._campos_fecha_mostrados.add(campo)
        self._campos_fecha_activos.add(campo)
        ventana = tk.Toplevel(self.root)
        ventana.title("Elegir fecha")
        ventana.transient(self.root)
        try:
            actual = datetime.strptime(variable.get(), "%d/%m/%Y").date()
        except ValueError:
            periodo = self._periodo_var.get().strip()
            try:
                mes, anio = map(int, periodo.split("/"))
                actual = date(anio, mes, 1)
            except (ValueError, TypeError):
                actual = date.today()
        estado = {"anio": actual.year, "mes": actual.month}
        encabezado = ttk.Frame(ventana, padding=8)
        encabezado.pack(fill="x")
        calendario = ttk.Frame(ventana, padding=8)
        calendario.pack()
        titulo = ttk.Label(encabezado, anchor="center")
        titulo.pack(side="left", expand=True, fill="x")
        def dibujar():
            for widget in calendario.winfo_children():
                widget.destroy()
            meses = ("enero", "febrero", "marzo", "abril", "mayo", "junio",
                     "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre")
            titulo.configure(text=f"{meses[estado['mes'] - 1]} {estado['anio']}")
            for col, dia in enumerate(("Lu", "Ma", "Mi", "Ju", "Vi", "Sá", "Do")):
                ttk.Label(calendario, text=dia, width=4, anchor="center").grid(row=0, column=col)
            for fila, semana in enumerate(calendar.monthcalendar(estado["anio"], estado["mes"]), 1):
                for col, numero in enumerate(semana):
                    if numero:
                        ttk.Button(calendario, text=str(numero), width=3,
                                   command=lambda n=numero: seleccionar(n)).grid(row=fila, column=col, padx=1, pady=1)
        def mover(delta):
            indice = estado["anio"] * 12 + estado["mes"] - 1 + delta
            estado["anio"], cero = divmod(indice, 12)
            estado["mes"] = cero + 1
            dibujar()
        def seleccionar(numero):
            variable.set(date(estado["anio"], estado["mes"], numero).strftime("%d/%m/%Y"))
            cerrar()
            self._actualizar_estado_generar()
        def cerrar():
            self._campos_fecha_activos.discard(campo)
            if ventana.winfo_exists():
                ventana.destroy()
        ventana.protocol("WM_DELETE_WINDOW", cerrar)
        ttk.Button(encabezado, text="‹", width=3, command=lambda: mover(-1)).pack(side="left", before=titulo)
        ttk.Button(encabezado, text="›", width=3, command=lambda: mover(1)).pack(side="right")
        dibujar()
        ventana.grab_set()
        ventana.focus_set()

    def _mostrar_guia_excel(self):
        dialogo = tk.Toplevel(self.root)
        dialogo.title("Formato del Excel")
        dialogo.transient(self.root)
        dialogo.geometry("1100x760")
        dialogo.minsize(820, 620)
        contenedor = ttk.Frame(dialogo, padding=16)
        contenedor.pack(fill="both", expand=True)
        contenedor.columnconfigure(0, weight=1)
        contenedor.rowconfigure(1, weight=1)
        ttk.Label(
            contenedor, text="Formato del Excel",
            font=("Segoe UI Semibold", 15),
        ).grid(row=0, column=0, sticky="w", pady=(0, 10))

        canvas_ayuda, barra_ayuda, contenido_ayuda = crear_contenedor_scrollable(
            contenedor, row=1, controlador=self._controlador_desplazamiento
        )
        contenedor.rowconfigure(1, weight=1)
        contenido_ayuda.columnconfigure(0, weight=1)
        pestañas = ttk.Notebook(contenido_ayuda)
        pestañas.grid(row=0, column=0, sticky="nsew")

        general = ttk.Frame(pestañas, padding=12)
        pestañas.add(general, text="Información general")
        general.columnconfigure(0, weight=1)
        ttk.Label(
            general,
            text=("Admite archivos .xlsx y .xlsm. El programa necesita tres fuentes: "
                  "BIOMETRICO para registros reales, HORARIOS AE para docentes y turnos "
                  "y DEDICACION para carga horaria semanal."),
            wraplength=960, justify="left",
        ).grid(row=0, column=0, sticky="ew", pady=(0, 10))
        resumen = ttk.Treeview(
            general, columns=("hoja", "proposito", "estado"),
            show="headings", height=4,
        )
        resumen.heading("hoja", text="Pestaña")
        resumen.heading("proposito", text="Propósito")
        resumen.heading("estado", text="Uso")
        resumen.column("hoja", width=180)
        resumen.column("proposito", width=420)
        resumen.column("estado", width=240)
        for fila in (
            ("BIOMETRICO", "Registros reales de asistencia.", "Obligatoria para los cuatro análisis biométricos"),
            ("HORARIOS AE", "Docentes y turnos programados.", "Obligatoria; determina qué docentes se analizan"),
            ("DEDICACION", "Carga horaria semanal.", "Sin ella no se genera Cumplimiento de horas"),
        ):
            resumen.insert("", "end", values=fila)
        resumen.grid(row=1, column=0, sticky="ew")
        ttk.Label(
            general,
            style="Muted.TLabel",
            text=("Los nombres de pestaña pueden variar si el usuario los selecciona manualmente. "
                  "Los encabezados se reconocen con mayúsculas, tildes y espacios normalizados."),
            wraplength=960, justify="left",
        ).grid(row=2, column=0, sticky="w", pady=(10, 0))

        self._agregar_pagina_formato_biometrico(pestañas)
        self._agregar_pagina_formato_horarios(pestañas)
        self._agregar_pagina_formato_dedicacion(pestañas)

        acciones = ttk.Frame(contenedor)
        acciones.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        estado = tk.StringVar(value="")
        ttk.Label(acciones, textvariable=estado, style="Success.TLabel").pack(side="left")

        def guardar():
            ruta = filedialog.asksaveasfilename(
                parent=dialogo,
                title="Guardar plantilla de ejemplo",
                defaultextension=".xlsx",
                filetypes=[("Libro Excel", "*.xlsx")],
                initialfile="plantilla_control_biometrico.xlsx",
            )
            if not ruta:
                return
            try:
                generar_plantilla_ayuda(ruta)
                inspeccion = inspeccionar_libro(ruta)
                if not all(any(not datos["faltantes"] for datos in inspeccion["compatibles"][rol].values())
                           for rol in ("biometrico", "horarios", "dedicacion")):
                    raise ValueError("La plantilla no contiene todas las estructuras reconocidas.")
                estado.set(f"Plantilla guardada y validada: {Path(ruta).name}")
            except Exception as error:
                estado.set(f"No se pudo guardar la plantilla: {error}")

        ttk.Button(acciones, text="Guardar plantilla de ejemplo", command=guardar).pack(side="left")
        ttk.Button(acciones, text="Cerrar", command=dialogo.destroy).pack(side="right")
        self._configurar_desplazamiento_ayuda(dialogo)
        dialogo.focus_set()

    def _mostrar_guia_semanal_excel(self):
        dialogo = tk.Toplevel(self.root)
        dialogo.title("Formato para horas semanales")
        dialogo.transient(self.root)
        dialogo.geometry("900x600")
        dialogo.minsize(720, 500)
        contenedor = ttk.Frame(dialogo, padding=18)
        contenedor.pack(fill="both", expand=True)
        contenedor.columnconfigure(0, weight=1)
        contenedor.rowconfigure(1, weight=1)
        ttk.Label(
            contenedor, text="Formato para horas trabajadas semanales",
            font=("Segoe UI Semibold", 15),
        ).grid(row=0, column=0, sticky="w", pady=(0, 10))
        canvas, _barra, contenido = crear_contenedor_scrollable(
            contenedor, row=1, controlador=self._controlador_desplazamiento
        )
        contenido.columnconfigure(0, weight=1)
        ttk.Label(
            contenido,
            text=(
                "El libro puede usar cualquier nombre para sus pestañas. Al cargarlo, "
                "la aplicación sugiere hojas por el nombre y los encabezados; puedes "
                "cambiar cualquier sugerencia en los selectores de solo lectura. "
                "Si no hay una coincidencia clara, elige cada hoja manualmente. "
                "Una misma hoja no puede cubrir más de una función."
            ),
            wraplength=800, justify="left",
        ).grid(row=0, column=0, sticky="ew", pady=(0, 12))
        formatos = (
            (
                "Registros biométricos",
                "Requiere Fecha, Entrada y Salida. Identificación, nombre y Horas "
                "se usan cuando están disponibles.",
            ),
            (
                "Docentes a evaluar",
                "Requiere Identificación y un nombre docente. La lista de esta hoja "
                "define las personas incluidas en el reporte.",
            ),
            (
                "Horas semanales por devengar",
                "Requiere nombre docente y Horas devengar. Descripción es opcional.",
            ),
        )
        for fila, (titulo, detalle) in enumerate(formatos, 1):
            seccion = ttk.LabelFrame(contenido, text=titulo, padding=10)
            seccion.grid(row=fila, column=0, sticky="ew", pady=(0, 8))
            ttk.Label(seccion, text=detalle, wraplength=780, justify="left").pack(anchor="w")
        ttk.Label(
            contenido,
            text=(
                "Los encabezados aceptan equivalencias existentes y normalizan "
                "mayúsculas, tildes y espacios. Las columnas pueden estar en "
                "cualquier orden y los encabezados no necesitan estar en la primera fila."
            ),
            style="Muted.TLabel", wraplength=800, justify="left",
        ).grid(row=4, column=0, sticky="w", pady=(2, 8))
        estado = tk.StringVar(value="")
        ttk.Label(contenido, textvariable=estado, style="Success.TLabel").grid(
            row=5, column=0, sticky="w", pady=(0, 8)
        )

        def guardar():
            ruta = filedialog.asksaveasfilename(
                parent=dialogo,
                title="Guardar plantilla de horas semanales",
                defaultextension=".xlsx",
                filetypes=[("Libro Excel", "*.xlsx")],
                initialfile="plantilla_horas_semanales.xlsx",
            )
            if not ruta:
                return
            try:
                generar_plantilla_semanal(ruta)
                inspeccion = horas_semanales.inspeccionar_hojas(ruta)
                if not all(
                    titulo in inspeccion["compatibles"][rol]
                    for rol, titulo in (
                        ("biometrico", "BIOMETRICO"),
                        ("docentes", "DOCENTES"),
                        ("devengar", "DEVENGAR"),
                    )
                ):
                    raise ValueError("La plantilla no contiene las tres estructuras requeridas.")
                estado.set(f"Plantilla guardada y validada: {Path(ruta).name}")
            except Exception as error:
                estado.set(f"No se pudo guardar la plantilla: {error}")

        acciones = ttk.Frame(contenedor)
        acciones.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(acciones, text="Guardar plantilla de ejemplo", command=guardar).pack(side="left")
        ttk.Button(acciones, text="Cerrar", command=dialogo.destroy).pack(side="right")
        self._configurar_desplazamiento_ayuda(dialogo)
        dialogo.focus_set()

    def _agregar_pagina_formato_biometrico(self, pestañas):
        pagina = ttk.Frame(pestañas, padding=12)
        pestañas.add(pagina, text="BIOMETRICO")
        pagina.columnconfigure(0, weight=1)
        ttk.Label(
            pagina,
            text=("Registros reales de asistencia. Se admite el nombre y la identificación "
                  "repetidos en cada fila o solo al inicio del bloque del docente, también "
                  "con celdas combinadas. «TOTAL HORAS MES» se ignora y cierra el bloque. "
                  "Las identificaciones deben conservar ceros iniciales."),
            wraplength=980,
            justify="left",
        ).grid(row=0, column=0, sticky="w", pady=(0, 8))
        tabla = ttk.Treeview(
            pagina,
            columns=("nombre", "fecha", "entrada", "salida", "tipo"),
            show="headings",
            height=4,
        )
        for columna, titulo, ancho in (
            ("nombre", "Identificación y nombre", 220),
            ("fecha", "Fecha", 110),
            ("entrada", "Entrada", 100),
            ("salida", "Salida", 100),
            ("tipo", "Caso", 280),
        ):
            tabla.heading(columna, text=titulo)
            tabla.column(columna, width=ancho, minwidth=80, anchor="w")
        for fila in (
            ("0123456789 · DOCENTE EJEMPLO", "02/03/2026", "08:00", "16:00", "Marcación completa"),
            ("0123456789 · DOCENTE EJEMPLO", "03/03/2026", "08:00", "", "Entrada sin salida"),
            ("0123456789 · DOCENTE EJEMPLO", "04/03/2026", "", "16:00", "Salida sin entrada"),
            ("0123456789 · DOCENTE EJEMPLO", "05/03/2026", "", "", "Ausencia de marcaciones"),
        ):
            tabla.insert("", "end", values=fila)
        tabla.grid(row=1, column=0, sticky="nsew")
        barra_x = ttk.Scrollbar(pagina, orient="horizontal", command=tabla.xview)
        tabla.configure(xscrollcommand=barra_x.set)
        barra_x.grid(row=2, column=0, sticky="ew")

        columnas = ttk.Treeview(
            pagina,
            columns=("campo", "estado", "tipo", "uso"),
            show="headings",
            height=9,
        )
        for columna, titulo, ancho in (
            ("campo", "Campo", 220),
            ("estado", "Estado", 110),
            ("tipo", "Tipo / formato", 180),
            ("uso", "Descripción", 420),
        ):
            columnas.heading(columna, text=titulo)
            columnas.column(columna, width=ancho, minwidth=90, anchor="w")
        for fila in (
            ("3. Apellidos y nombres", "Obligatorio", "Texto", "Nombre completo reconocido por nombre."),
            ("4. Cedula", "Obligatorio", "Texto preferido", "Identificación; conserva ceros iniciales."),
            ("7. Fecha", "Obligatorio", "Fecha Excel / DD/MM/AAAA", "Fecha real de la jornada."),
            ("8. Marc/Ent", "Obligatorio", "HH:MM", "Entrada real; vacío es posible."),
            ("9. Marc/Sal", "Obligatorio", "HH:MM", "Salida real; vacío es posible."),
            ("9. Observaciones", "Opcional", "Texto", "Observación asociada al registro."),
            ("CCV", "Opcional", "Texto", "Permiso con cargo a vacaciones; debe estar autorizado."),
            ("SCV", "Opcional", "Texto", "Permiso sin cargo a vacaciones; autorización independiente."),
            ("10. Justificacion", "Opcional", "Texto", "Motivo o autorización; puede aportar duración o intervalo."),
        ):
            columnas.insert("", "end", values=fila)
        columnas.grid(row=3, column=0, sticky="nsew", pady=(10, 0))

    def _agregar_pagina_formato_horarios(self, pestañas):
        pagina = ttk.Frame(pestañas, padding=12)
        pestañas.add(pagina, text="HORARIOS AE")
        pagina.columnconfigure(0, weight=1)
        tabla = ttk.Treeview(
            pagina,
            columns=("docente", "dia", "entrada", "salida", "caso"),
            show="headings",
            height=7,
        )
        for columna, titulo, ancho in (
            ("docente", "Docente", 220),
            ("dia", "Día", 110),
            ("entrada", "Entrada", 100),
            ("salida", "Salida", 100),
            ("caso", "Tipo", 260),
        ):
            tabla.heading(columna, text=titulo)
            tabla.column(columna, width=ancho, minwidth=80, anchor="w")
        for fila in (
            ("DOCENTE EJEMPLO", "LUNES", "08:00", "16:00", "Jornada completa"),
            ("DOCENTE EJEMPLO", "MARTES", "08:00", "12:00", "Media jornada"),
            ("DOCENTE EJEMPLO", "MIERCOLES", "14:00", "18:00", "Horario distinto"),
            ("DOCENTE EJEMPLO", "JUEVES", "", "", "Día libre"),
            ("DOCENTE EJEMPLO", "VIERNES", "08:00", "", "Horario parcial inválido"),
            ("DOCENTE EJEMPLO", "SABADO", "Texto", "16:00", "Valor inválido"),
            ("OTRO DOCENTE", "LUNES", "", "", "Sin horario asignado"),
        ):
            tabla.insert("", "end", values=fila)
        tabla.grid(row=0, column=0, sticky="nsew")

        columnas = ttk.Treeview(
            pagina, columns=("campo", "estado", "tipo", "uso"),
            show="headings", height=6,
        )
        for columna, titulo, ancho in (
            ("campo", "Campo", 220), ("estado", "Estado", 110),
            ("tipo", "Tipo / formato", 180), ("uso", "Descripción", 420),
        ):
            columnas.heading(columna, text=titulo)
            columnas.column(columna, width=ancho, minwidth=90, anchor="w")
        for fila in (
            ("Docente", "Obligatorio", "Texto", "Nombre que se cruza con BIOMETRICO."),
            ("Dia", "Obligatorio", "Lunes a Domingo", "Determina el día programado."),
            ("Hora de entrada", "Obligatorio", "HH:MM o vacío", "Entrada programada."),
            ("Hora de salida", "Obligatorio", "HH:MM o vacío", "Salida programada."),
            ("Feriados", "Opcional", "Fechas / lista", "Fechas excluidas configuradas."),
            ("Cedula", "Opcional", "Texto", "Identificación alternativa inequívoca."),
        ):
            columnas.insert("", "end", values=fila)
        columnas.grid(row=1, column=0, sticky="nsew", pady=(10, 0))
        ttk.Label(
            pagina,
            style="Muted.TLabel",
            text=("HORARIOS AE determina qué docentes se analizan. Dos horas vacías son día libre; "
                  "una hora vacía o un valor inválido genera novedad. Sin ningún horario válido, "
                  "el docente se muestra como No evaluable."),
            wraplength=980, justify="left",
        ).grid(row=2, column=0, sticky="w", pady=(8, 0))

    def _agregar_pagina_formato_dedicacion(self, pestañas):
        pagina = ttk.Frame(pestañas, padding=12)
        pestañas.add(pagina, text="DEDICACION")
        pagina.columnconfigure(0, weight=1)
        ttk.Label(
            pagina,
            text="Carga horaria semanal · compatible con la pestaña DEDICACION.",
            wraplength=980,
        ).grid(row=0, column=0, sticky="w", pady=(0, 8))
        tabla = ttk.Treeview(
            pagina,
            columns=("identificacion", "nombre", "descripcion", "horas"),
            show="headings",
            height=4,
        )
        for columna, titulo, ancho in (
            ("identificacion", "Identificación", 180),
            ("nombre", "Nombre", 220),
            ("descripcion", "Descripción", 220),
            ("horas", "Carga horaria semanal", 180),
        ):
            tabla.heading(columna, text=titulo)
            tabla.column(columna, width=ancho, minwidth=100, anchor="w")
        for fila in (
            ("0123456789", "DOCENTE EJEMPLO", "TIEMPO COMPLETO", "40"),
            ("9876543210", "DOCENTE MEDIO", "MEDIO TIEMPO", "20"),
            ("1112223334", "DOCENTE PARCIAL", "TIEMPO PARCIAL", "12"),
            ("5556667778", "DOCENTE HORAS", "DEDICACION ESPECIAL", "6"),
        ):
            tabla.insert("", "end", values=fila)
        tabla.grid(row=1, column=0, sticky="nsew")

        columnas = ttk.Treeview(
            pagina, columns=("campo", "estado", "tipo", "uso"),
            show="headings", height=5,
        )
        for columna, titulo, ancho in (
            ("campo", "Campo", 220), ("estado", "Estado", 110),
            ("tipo", "Tipo / formato", 180), ("uso", "Descripción", 420),
        ):
            columnas.heading(columna, text=titulo)
            columnas.column(columna, width=ancho, minwidth=90, anchor="w")
        for fila in (
            ("Identificacion", "Opcional", "Texto", "Se recupera solo con correspondencia confiable."),
            ("Apellidos y nombres", "Obligatorio", "Texto", "Nombre usado para vincular al docente."),
            ("Descripcion", "Opcional", "Texto", "Tipo o descripción visible."),
            ("Horas devengar", "Obligatorio", "Número decimal", "Carga semanal; 20 significa veinte horas."),
        ):
            columnas.insert("", "end", values=fila)
        columnas.grid(row=2, column=0, sticky="nsew", pady=(10, 0))
        ttk.Label(
            pagina,
            style="Muted.TLabel",
            text=("La carga horaria semanal no reemplaza horarios individuales. "
                  "La diferencia puede mostrarse como inconsistencia de planificación, "
                  "pero no genera faltantes contractuales artificiales."),
            wraplength=980, justify="left",
        ).grid(row=3, column=0, sticky="w", pady=(8, 0))

    def _mostrar_guia_funcionamiento(self):
        dialogo = tk.Toplevel(self.root)
        dialogo.title("Funcionamiento e indicaciones del programa")
        dialogo.transient(self.root)
        dialogo.geometry("1120x760")
        dialogo.minsize(820, 620)
        contenedor = ttk.Frame(dialogo, padding=16)
        contenedor.pack(fill="both", expand=True)
        contenedor.columnconfigure(0, weight=1)
        contenedor.rowconfigure(1, weight=1)
        ttk.Label(
            contenedor,
            text="Funcionamiento e indicaciones",
            font=("Segoe UI Semibold", 15),
        ).grid(row=0, column=0, sticky="w", pady=(0, 10))

        canvas_ayuda, barra_ayuda, contenido_ayuda = crear_contenedor_scrollable(
            contenedor, row=1, controlador=self._controlador_desplazamiento
        )
        contenedor.rowconfigure(1, weight=1)
        contenido_ayuda.columnconfigure(0, weight=1)
        pestañas = ttk.Notebook(contenido_ayuda)
        pestañas.grid(row=0, column=0, sticky="nsew")

        proceso = ttk.Frame(pestañas, padding=12)
        pestañas.add(proceso, text="Proceso del sistema")
        proceso.columnconfigure(0, weight=1)
        pasos = (
            "1. Selección del archivo.",
            "2. Validación de BIOMETRICO, HORARIOS AE y DEDICACION.",
            "3. Selección del período.",
            "4. Configuración de fechas excluidas y salidas excepcionales.",
            "5. Cruce de docentes, registros reales y horarios.",
            "6. Ejecución de los cinco análisis.",
            "7. Generación del reporte Excel.",
        )
        for fila in pasos:
            ttk.Label(proceso, text=fila, wraplength=980).grid(
                row=len(pasos) - len(pasos) + pasos.index(fila),
                column=0, sticky="w", pady=3,
            )
        ttk.Label(
            proceso,
            style="Muted.TLabel",
            text=("HORARIOS AE determina qué docentes se analizan. "
                  "Carga horaria semanal es la dedicación contractual; "
                  "horario asignado son los turnos individuales programados."),
            wraplength=980, justify="left",
        ).grid(row=8, column=0, sticky="w", pady=(12, 0))

        reportes = ttk.Frame(pestañas, padding=12)
        pestañas.add(reportes, text="Reportes generados")
        reportes.columnconfigure(0, weight=1)
        tabla = ttk.Treeview(
            reportes,
            columns=("reporte", "proposito", "calculo", "ejemplo", "interpretacion"),
            show="headings",
            height=5,
        )
        for columna, titulo, ancho in (
            ("reporte", "Reporte", 180),
            ("proposito", "Propósito", 220),
            ("calculo", "Criterio real", 280),
            ("ejemplo", "Ejemplo", 170),
            ("interpretacion", "Interpretación", 280),
        ):
            tabla.heading(columna, text=titulo)
            tabla.column(columna, width=ancho, minwidth=100, anchor="w")
        filas_reportes = (
            ("Marcaciones", "Detectar timbres faltantes", "Entrada o salida ausente e intervalos incompletos",
             "Sin entrada: 1 día", "No se acredita la jornada incompleta"),
            ("Atrasos", "Medir llegada posterior", "Entrada real menos entrada programada",
             "08:15–08:00 = 15 min", "Se agrupa por persona y fecha"),
            ("Salidas anticipadas", "Medir salida antes del cierre", "Cierre esperado menos salida real",
             "16:00–15:30 = 30 min", "La salida excepcional reemplaza el cierre"),
            ("Horas extra", "Medir tiempo posterior", "Salida real menos salida esperada",
             "16:30–16:00 = 30 min", "No confirma Cumplimiento de horas"),
            ("Cumplimiento de horas", "Comparar deber y evidencia", "Faltantes = exigibles − trabajadas",
             "40:00 − 33:12 = 06:48", "Tiempo no acreditado; no es ausencia probada"),
        )
        for fila in filas_reportes:
            tabla.insert("", "end", values=fila)
        tabla.grid(row=0, column=0, sticky="nsew")
        barra_x = ttk.Scrollbar(reportes, orient="horizontal", command=tabla.xview)
        tabla.configure(xscrollcommand=barra_x.set)
        barra_x.grid(row=1, column=0, sticky="ew")

        excepciones = ttk.Frame(pestañas, padding=12)
        pestañas.add(excepciones, text="Excepciones")
        excepciones.columnconfigure(0, weight=1)
        texto = tk.Text(
            excepciones, wrap="word", height=20,
            background=_BLANCO, foreground=_TEXTO,
            font=("Segoe UI", 10), padx=12, pady=10,
        )
        barra = ttk.Scrollbar(excepciones, orient="vertical", command=texto.yview)
        texto.configure(yscrollcommand=barra.set)
        texto.grid(row=0, column=0, sticky="nsew")
        barra.grid(row=0, column=1, sticky="ns")
        texto.insert("1.0",
            "FECHAS EXCLUIDAS\n"
            "Una fecha excluida justifica el turno completo y no genera faltantes para ese día.\n\n"
            "SALIDAS EXCEPCIONALES\n"
            "Si existe un cierre autorizado posterior a la entrada y dentro del turno, "
            "el tiempo entre el cierre y la salida programada se justifica.\n\n"
            "JUSTIFICACIONES AUTORIZADAS\n"
            "Solo permisos, suspensiones completas o intervalos verificables autorizados "
            "reducen las horas por cumplir.\n\n"
            "JUSTIFICACIONES PENDIENTES\n"
            "Los permisos pendientes o ambiguos no reducen faltantes ni por cumplir.\n"
        )
        texto.configure(state="disabled")

        indicaciones = ttk.Frame(pestañas, padding=12)
        pestañas.add(indicaciones, text="Indicaciones")
        indicaciones.columnconfigure(0, weight=1)
        contenido = tk.Text(
            indicaciones, wrap="word", height=20,
            background=_BLANCO, foreground=_TEXTO,
            font=("Segoe UI", 10), padx=12, pady=10,
        )
        barra_ind = ttk.Scrollbar(indicaciones, orient="vertical", command=contenido.yview)
        contenido.configure(yscrollcommand=barra_ind.set)
        contenido.grid(row=0, column=0, sticky="nsew")
        barra_ind.grid(row=0, column=1, sticky="ns")
        contenido.insert("1.0",
            "HORAS EXIGIBLES, TRABAJADAS Y FALTANTES\n"
            "Exigibles = planificadas − justificaciones autorizadas.\n"
            "Trabajadas = duraciones biométricas válidas y elegibles.\n"
            "Faltantes semanales = máximo(0, exigibles − trabajadas).\n"
            "El mensual suma únicamente faltantes semanales.\n\n"
            "COMPENSACIÓN\n"
            "Las horas trabajadas pueden compensar déficit de otros días dentro de la misma semana. "
            "Los excedentes no se trasladan a otra semana.\n\n"
            "NO EVALUABLES Y FILTRO\n"
            "Si no existe horario válido se incluye como No evaluable y no se inventan faltantes. "
            "Cumplimiento excluye docentes sin faltantes ni inconsistencias reales.\n\n"
            "INTERPRETACIÓN\n"
            "Las horas faltantes representan tiempo no acreditado mediante evidencias válidas, "
            "no necesariamente ausencia laboral confirmada.\n"
        )
        contenido.configure(state="disabled")

        acciones = ttk.Frame(contenedor)
        acciones.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(acciones, text="Cerrar", command=dialogo.destroy).pack(side="right")
        self._configurar_desplazamiento_ayuda(dialogo)
        dialogo.focus_set()

    def _configurar_desplazamiento_ayuda(self, dialogo):
        self._controlador_desplazamiento.enlazar_toplevel(dialogo)

    def _seleccionar_excel(self):
        ruta = filedialog.askopenfilename(
            parent=self.root,
            title="Selecciona el Excel fuente",
            filetypes=[("Archivos Excel", "*.xlsx *.xlsm"), ("Todos los archivos", "*.*")],
        )
        if not ruta:
            self._estado_archivo_var.set("Selección cancelada. Puedes continuar usando esta ventana.")
            self._estado_archivo_label.configure(style="Muted.TLabel")
            return
        self.archivo = Path(ruta)
        self._archivo_var.set(self.archivo.name)
        self._inspeccion = None
        self._inspeccion_semanal = None
        self._alertas_previas = []
        self._identidades_pendientes = []
        self._casos_revision_actuales = []
        self._pestana_bio_var.set("")
        self._pestana_horarios_var.set("")
        self._pestana_dedicacion_var.set("")
        for variable in self._hojas_semanales.values():
            variable.set("")
        for variable in self._errores_hojas_semanales.values():
            variable.set("")
        self._pestana_bio_error_var.set("")
        self._pestana_horarios_error_var.set("")
        self._pestana_dedicacion_error_var.set("")
        self.periodos_archivo = ()
        self._periodo_var.set("")
        self._periodo_error_var.set("")
        self._periodo_info_var.set("Período del archivo: —    Período del reporte: —")
        self._salida_generada = None
        self.reporte_nombre_var.set("")
        self.reporte_path_var.set("")
        self.boton_abrir.state(["disabled"])
        self._restablecer_panel_ejecucion()
        self._actualizar_advertencias()
        for combo in (
            self.pestana_bio_combo,
            self.pestana_horarios_combo,
            self.pestana_dedicacion_combo,
        ):
            combo.configure(values=())
        self._reporte_estado_var.set("Cargando Excel…")
        self._reporte_estado_label.configure(style="Muted.TLabel")
        self._iniciar_inspeccion(self.archivo, inicial=True)

    def _reintentar_archivo(self):
        if self.archivo is None or self._ocupado:
            return
        self._iniciar_inspeccion(self.archivo, inicial=False)

    def _iniciar_inspeccion(self, ruta, inicial):
        self._cargando_archivo_inicial = inicial
        self._estado_archivo_var.set("Validando el Excel y detectando sus pestañas…")
        self._estado_archivo_label.configure(style="Muted.TLabel")
        self._error_acceso = False
        self.boton_reintentar.grid_remove()
        self._establecer_ocupado(True)
        threading.Thread(
            target=self._trabajador_inspeccionar,
            args=(ruta,),
            daemon=True,
        ).start()

    def _trabajador_inspeccionar(self, ruta):
        inspeccion = inspeccion_semanal = None
        error_completo = error_semanal = None
        try:
            inspeccion = inspeccionar_libro(ruta)
        except Exception as error:
            error_completo = error
        try:
            inspeccion_semanal = horas_semanales.inspeccionar_hojas(ruta)
        except Exception as error:
            error_semanal = error
        self._preguntas.put((
            "archivo_cargado",
            (ruta, inspeccion, inspeccion_semanal, error_completo, error_semanal),
            None,
        ))

    def _mostrar_archivo_cargado(
        self, ruta, inspeccion, inspeccion_semanal, error_completo, error_semanal
    ):
        self.archivo = Path(ruta)
        primera_deteccion = self._inspeccion is None
        primera_inspeccion_semanal = self._inspeccion_semanal is None
        self._inspeccion = inspeccion
        self._inspeccion_semanal = inspeccion_semanal
        error = error_semanal if self._modalidad.get() == "semanal" else error_completo
        if error is not None:
            self._establecer_ocupado(False)
            self._error_acceso = isinstance(error, PermissionError) or getattr(error, "winerror", None) in (32, 33)
            mensaje = self._mensaje_acceso(error) if self._error_acceso else self._mensaje_error_archivo(error)
            self._estado_archivo_var.set(mensaje)
            self._estado_archivo_label.configure(style="Error.TLabel")
            self.boton_reintentar.grid() if self._error_acceso else self.boton_reintentar.grid_remove()
            if not self._error_acceso:
                self._reporte_estado_var.set(mensaje)
                self._reporte_estado_label.configure(style="Error.TLabel")
            self._actualizar_estado_generar()
            return
        if inspeccion_semanal and (
            self._cargando_archivo_inicial or primera_inspeccion_semanal
        ):
            for rol, variable in self._hojas_semanales.items():
                variable.set(inspeccion_semanal["sugerencias"][rol])
                self._errores_hojas_semanales[rol].set("")
        hojas = inspeccion["hojas"] if inspeccion else inspeccion_semanal["hojas"]
        self.pestana_bio_combo.configure(values=hojas)
        self.pestana_horarios_combo.configure(values=hojas)
        self.pestana_dedicacion_combo.configure(values=hojas)
        self._configurar_selectores_modalidad()
        if self._modalidad.get() == "semanal":
            self._error_acceso = False
            self._estado_archivo_var.set(
                "Libro leído. Revisa las hojas detectadas o elige las tres manualmente."
            )
            self._estado_archivo_label.configure(style="Success.TLabel")
            self._reporte_estado_var.set("Archivo listo. Revisa el período y las tres hojas.")
            self._reporte_estado_label.configure(style="Muted.TLabel")
            self._establecer_ocupado(False)
            self._validar_hojas_semanales()
            self._validar_periodo()
            return
        compat = inspeccion["compatibles"]
        # En una primera carga, solo se autoselecciona un candidato único.
        # En un reintento se conservan las elecciones existentes.
        if self._cargando_archivo_inicial or primera_deteccion:
            candidatos_b = [n for n, d in compat["biometrico"].items() if not d["faltantes"]]
            candidatos_h = [n for n, d in compat["horarios"].items() if not d["faltantes"]]
            candidatos_d = [n for n, d in compat["dedicacion"].items() if not d["faltantes"]]
            self._pestana_bio_var.set(candidatos_b[0] if len(candidatos_b) == 1 else "")
            self._pestana_horarios_var.set(candidatos_h[0] if len(candidatos_h) == 1 else "")
            self._pestana_dedicacion_var.set(candidatos_d[0] if len(candidatos_d) == 1 else "")
            # Si ambas funciones tienen la misma única hoja compatible, exige elección para una.
            if self._pestana_bio_var.get() and self._pestana_horarios_var.get() and clave(self._pestana_bio_var.get()) == clave(self._pestana_horarios_var.get()):
                self._pestana_horarios_var.set("")
        self._error_acceso = False
        filas_invalidas = tuple(
            fila for titulo, filas in inspeccion.get("fechas_invalidas", {}).items()
            if clave(titulo) == clave(self._pestana_bio_var.get())
            for fila in filas
        )
        if filas_invalidas:
            detalle = ", ".join(map(str, filas_invalidas))
            self._estado_archivo_var.set(
                f"Revisar archivo: {len(filas_invalidas)} fecha(s) inválida(s) en "
                f"{self._pestana_bio_var.get()}, fila(s) {detalle}. Esas filas no se usarán; puedes continuar."
            )
            self._estado_archivo_label.configure(style="Warning.TLabel")
        else:
            self._estado_archivo_var.set("Libro leído. Selecciona las pestañas compatibles para cada función.")
            self._estado_archivo_label.configure(style="Success.TLabel")
        if (self._cargando_archivo_inicial or primera_deteccion) and not self._periodo_var.get().strip():
            self._periodo_var.set("")
            self._periodo_error_var.set("")
        self._actualizar_periodos_segun_pestana(
            cambiar_sugerencia=(self._cargando_archivo_inicial or primera_deteccion)
        )
        self._reporte_estado_var.set("Archivo validado. Revisa el período y las excepciones.")
        self._reporte_estado_label.configure(style="Muted.TLabel")
        self._establecer_ocupado(False)
        self._validar_periodo()

    def _mensaje_acceso(self, error):
        if getattr(error, "winerror", None) in (32, 33):
            return "El archivo está en uso. Ciérralo en Excel y pulsa Reintentar"
        return ("No se pudo abrir el archivo. Si está abierto en Excel, ciérralo y pulsa Reintentar. "
                "Si el problema continúa, revisa los permisos de la carpeta o selecciona una copia local")

    def _mensaje_error_archivo(self, error):
        if isinstance(error, FileNotFoundError):
            return "No se encontró el archivo seleccionado. Vuelve a seleccionarlo."
        if isinstance(error, (ValueError, KeyError)):
            return str(error)
        return "No se pudo leer el Excel. Comprueba que sea un archivo .xlsx o .xlsm válido."

    def _al_cambiar_pestana_bio(self, _event=None):
        if self._modalidad.get() == "semanal":
            self._validar_hojas_semanales()
            self._actualizar_estado_generar()
            return
        if self._inspeccion:
            self._actualizar_periodos_segun_pestana(cambiar_sugerencia=True)
            self._validar_periodo()

    def _al_cambiar_pestana_horarios(self, _event=None):
        if self._modalidad.get() == "semanal":
            self._validar_hojas_semanales()
            self._actualizar_estado_generar()
            return
        if self._inspeccion:
            self._validar_selecciones_pestanas()
            self._actualizar_estado_generar()

    def _al_cambiar_pestana_dedicacion(self, _event=None):
        if self._modalidad.get() == "semanal":
            self._validar_hojas_semanales()
            self._actualizar_estado_generar()
            return
        if self._inspeccion:
            self._validar_selecciones_pestanas()
            self._actualizar_estado_generar()

    def _configurar_selectores_modalidad(self):
        semanal = self._modalidad.get() == "semanal"
        controles = (
            ("biometrico", self.pestana_bio_combo, self._etiqueta_pestana_bio,
             self._etiqueta_error_pestana_bio, self._pestana_bio_var,
             self._pestana_bio_error_var, "Pestaña de timbradas"),
            ("horarios", self.pestana_horarios_combo, self._etiqueta_pestana_horarios,
             self._etiqueta_error_pestana_horarios, self._pestana_horarios_var,
             self._pestana_horarios_error_var, "Pestaña de horarios"),
            ("dedicacion", self.pestana_dedicacion_combo,
             self._etiqueta_pestana_dedicacion,
             self._etiqueta_error_pestana_dedicacion,
             self._pestana_dedicacion_var, self._pestana_dedicacion_error_var,
             "Pestaña de dedicación"),
        )
        nombres_semanales = {
            "biometrico": "Registros biométricos",
            "horarios": "Docentes a evaluar",
            "dedicacion": "Horas semanales por devengar",
        }
        roles_semanales = {
            "biometrico": "biometrico",
            "horarios": "docentes",
            "dedicacion": "devengar",
        }
        hojas = ()
        if semanal and self._inspeccion_semanal:
            hojas = self._inspeccion_semanal["hojas"]
        elif not semanal and self._inspeccion:
            hojas = self._inspeccion["hojas"]
        for rol, combo, etiqueta, error_label, variable, error_var, titulo in controles:
            if semanal:
                semanal_rol = roles_semanales[rol]
                combo.configure(
                    textvariable=self._hojas_semanales[semanal_rol],
                    state="readonly",
                    values=hojas,
                )
                etiqueta.configure(text=nombres_semanales[rol])
                error_label.configure(
                    textvariable=self._errores_hojas_semanales[semanal_rol]
                )
            else:
                combo.configure(
                    textvariable=variable,
                    state="normal",
                    values=hojas,
                )
                etiqueta.configure(text=titulo)
                error_label.configure(textvariable=error_var)
        if semanal:
            self.boton_formato_semanal.grid()
        else:
            self.boton_formato_semanal.grid_remove()

    def _validar_hojas_semanales(self):
        if not self._inspeccion_semanal:
            return {}, {"archivo": "Carga y detecta primero un Excel."}
        seleccionadas = {}
        elegidas = {}
        errores = {}
        nombres = {
            "biometrico": "Registros biométricos",
            "docentes": "Docentes a evaluar",
            "devengar": "Horas semanales por devengar",
        }
        controles = ("biometrico", "docentes", "devengar")
        hojas = self._inspeccion_semanal["hojas"]
        for rol_semanal in controles:
            titulo = self._hojas_semanales[rol_semanal].get()
            error = ""
            if not titulo:
                error = f"Selecciona una hoja para «{nombres[rol_semanal]}»."
            elif titulo not in hojas:
                error = "Selecciona una hoja disponible en el Excel cargado."
            else:
                elegidas[rol_semanal] = titulo
                error = self._inspeccion_semanal["errores"][rol_semanal].get(titulo, "")
                if not error:
                    seleccionadas[rol_semanal] = titulo
            self._errores_hojas_semanales[rol_semanal].set(error)
            if error:
                errores[rol_semanal] = error

        por_hoja = {}
        for rol, titulo in elegidas.items():
            por_hoja.setdefault(titulo, []).append(rol)
        for titulo, roles in por_hoja.items():
            if len(roles) < 2:
                continue
            for rol in roles:
                otro_rol = next(candidato for candidato in roles if candidato != rol)
                otro = nombres[otro_rol]
                error = f"La hoja seleccionada «{titulo}» ya está asignada a «{otro}»."
                self._errores_hojas_semanales[rol].set(error)
                errores[rol] = error
                seleccionadas.pop(rol, None)
        return seleccionadas, errores

    def _info_pestana_seleccionada(self, rol, texto):
        if not self._inspeccion or not texto.strip():
            return None, None
        hojas = self._inspeccion["compatibles"][rol]
        coincidencias = [(titulo, info) for titulo, info in hojas.items()
                         if titulo.casefold().strip() == texto.casefold().strip()]
        if not coincidencias:
            coincidencias = [(titulo, info) for titulo, info in hojas.items()
                             if clave(titulo) == clave(texto)]
        if len(coincidencias) != 1:
            return None, None
        return coincidencias[0]

    def _validar_selecciones_pestanas(self):
        errores = {}
        seleccionadas = {}
        for rol, var, salida in (
            ("biometrico", self._pestana_bio_var, self._pestana_bio_error_var),
            ("horarios", self._pestana_horarios_var, self._pestana_horarios_error_var),
            ("dedicacion", self._pestana_dedicacion_var, self._pestana_dedicacion_error_var),
        ):
            titulo, info = self._info_pestana_seleccionada(rol, var.get())
            if not var.get().strip():
                errores[rol] = (
                    "No hay una pestaña de dedicación válida; el cumplimiento no se generará."
                    if rol == "dedicacion"
                    else "Elige una pestaña compatible."
                )
                if rol == "dedicacion":
                    salida.set(errores[rol])
                    continue
            elif titulo is None:
                errores[rol] = "Elige el nombre de una hoja de la lista."
            elif info["faltantes"]:
                errores[rol] = "Faltan columnas: " + ", ".join(info["faltantes"])
            else:
                seleccionadas[rol] = titulo
                errores[rol] = ""
            salida.set(errores[rol])
        if ("biometrico" in seleccionadas and "horarios" in seleccionadas and
                clave(seleccionadas["biometrico"]) == clave(seleccionadas["horarios"])):
            errores["horarios"] = "Debe ser distinta de la pestaña de timbradas."
            self._pestana_horarios_error_var.set(errores["horarios"])
        for rol_referido in ("biometrico", "horarios"):
            titulo_ded = seleccionadas.get("dedicacion")
            titulo_otro = seleccionadas.get(rol_referido)
            if titulo_ded and titulo_otro and clave(titulo_ded) == clave(titulo_otro):
                errores["dedicacion"] = "Debe ser distinta de timbradas y horarios."
                self._pestana_dedicacion_error_var.set(errores["dedicacion"])
                seleccionadas.pop("dedicacion", None)
        return seleccionadas, errores

    def _actualizar_periodos_segun_pestana(self, cambiar_sugerencia):
        seleccionadas, _ = self._validar_selecciones_pestanas()
        titulo = seleccionadas.get("biometrico")
        if titulo:
            self.periodos_archivo = self._inspeccion["periodos_por_hoja"].get(titulo, ())
            error = self._inspeccion["errores_periodo"].get(titulo)
            if error:
                self._pestana_bio_error_var.set(error)
                self.periodos_archivo = ()
        else:
            self.periodos_archivo = ()
        if cambiar_sugerencia and self.periodos_archivo:
            self._periodo_var.set(self._sugerir_periodo())
        self._validar_selecciones_pestanas()
        if titulo and self._inspeccion["errores_periodo"].get(titulo):
            self._pestana_bio_error_var.set(self._inspeccion["errores_periodo"][titulo])
        if titulo:
            filas = self._inspeccion.get("fechas_invalidas", {}).get(titulo, ())
            if filas:
                self._estado_archivo_var.set(
                    f"Revisar archivo: {len(filas)} fecha(s) inválida(s) en {titulo}, "
                    f"fila(s) {', '.join(map(str, filas))}. Esas filas no se usarán; puedes continuar."
                )
                self._estado_archivo_label.configure(style="Warning.TLabel")
            else:
                self._estado_archivo_var.set("Libro leído. Selecciona las pestañas compatibles para cada función.")
                self._estado_archivo_label.configure(style="Success.TLabel")
        self._actualizar_advertencias()
        self._actualizar_estado_generar()

    def _sugerir_periodo(self):
        mes, anio = map(int, self.periodos_archivo[0].split("/"))
        destino = EQUIVALENCIAS_ANIO_BIOMETRICO.get(anio, anio)
        return f"{mes:02d}/{destino}"

    def _validar_periodo(self):
        texto = self._periodo_var.get().strip()
        self._periodo_error_var.set("")
        if self._modalidad.get() == "semanal":
            valido = bool(re.fullmatch(r"(?:0[1-9]|1[0-2])/\d{4}", texto))
            if texto and not valido:
                self._periodo_error_var.set("Usa el formato MM/AAAA, por ejemplo 11/2026.")
            elif not self.archivo:
                self._periodo_error_var.set("Selecciona un Excel primero.")
            self._periodo_info_var.set("Período del reporte: " + (texto or "—"))
            periodo = tuple(map(int, texto.split("/"))) if valido else None
            if periodo:
                self._fechas_no_laborables_semanales = {
                    dia for dia in self._fechas_no_laborables_semanales
                    if (dia.month, dia.year) == periodo
                }
                self._fecha_no_laborable_error_var.set("")
                try:
                    fecha_en_campo = datetime.strptime(
                        self._fecha_no_laborable_var.get().strip(), "%d/%m/%Y"
                    ).date()
                    if (fecha_en_campo.month, fecha_en_campo.year) != periodo:
                        self._fecha_no_laborable_var.set("")
                except ValueError:
                    pass
            self._actualizar_lista_no_laborables()
            self._poner_estado_boton_generar(bool(self.archivo and valido and not self._ocupado))
            return valido
        valido = False
        archivo_texto = ", ".join(self.periodos_archivo) or "—"
        reporte_texto = texto or "—"
        if not re.fullmatch(r"(0[1-9]|1[0-2])/\d{4}", texto):
            if texto:
                self._periodo_error_var.set("Usa el formato MM/AAAA, por ejemplo 03/2026.")
        elif not self.periodos_archivo:
            self._periodo_error_var.set("Selecciona y valida un Excel primero.")
        else:
            mes, anio = map(int, texto.split("/"))
            disponibles = {tuple(map(int, periodo.split("/"))) for periodo in self.periodos_archivo}
            if (mes, anio) in disponibles:
                valido = True
            else:
                origenes = sorted(y for m, y in disponibles if m == mes)
                equivalentes = [
                    origen
                    for origen, destino in EQUIVALENCIAS_ANIO_BIOMETRICO.items()
                    if destino == anio and (mes, origen) in disponibles
                ]
                if equivalentes:
                    valido = True
                elif origenes:
                    valido = True
                else:
                    lista = ", ".join(self.periodos_archivo)
                    self._periodo_error_var.set(
                        f"No hay datos para {texto}. Períodos detectados: {lista}."
                    )
        etiqueta_archivo = "Período del archivo" if len(self.periodos_archivo) == 1 else "Períodos del archivo"
        self._periodo_info_var.set(
            f"{etiqueta_archivo}: {archivo_texto}    Período del reporte: {reporte_texto}"
        )
        self._actualizar_excepciones()
        self._actualizar_estado_generar(periodo_valido=valido)
        return valido

    def _validar_fecha_texto(self, texto):
        if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", texto.strip()):
            raise ValueError("Usa el formato DD/MM/AAAA.")
        try:
            dia, mes, anio = map(int, texto.strip().split("/"))
            fecha = date(anio, mes, dia)
        except ValueError as error:
            raise ValueError("Ingresa una fecha válida.") from error
        periodo = self._periodo_var.get().strip()
        if fecha.strftime("%m/%Y") != periodo:
            raise ValueError(f"La fecha debe pertenecer a {periodo}.")
        return fecha

    def _guardar_excluida(self):
        try:
            fecha = self._validar_fecha_texto(self._excluida_fecha_var.get())
            existente = self.excluidas_tree.exists(fecha.isoformat())
            iid = self._editar_excluida
            if existente and existente != iid:
                raise ValueError("Esa fecha ya está agregada.")
            if iid is not None:
                self.excluidas_tree.delete(iid)
            self.excluidas_tree.insert("", "end", iid=fecha.isoformat(), values=(fecha.strftime("%d/%m/%Y"),))
            self._cancelar_edicion_excluida()
            self._excluida_error_var.set("")
            self._actualizar_excepciones()
        except ValueError as error:
            self._excluida_error_var.set(str(error))
        self._actualizar_estado_generar()

    def _editar_excluida(self):
        seleccion = self.excluidas_tree.selection()
        if not seleccion:
            self._excluida_error_var.set("Selecciona una fecha para editar.")
            return
        iid = seleccion[0]
        self._editar_excluida = iid
        self._excluida_fecha_var.set(self.excluidas_tree.item(iid, "values")[0])
        self.excluida_accion.configure(text="Guardar cambios")
        self.excluida_cancelar.state(["!disabled"])
        self.excluida_cancelar.grid()
        self.excluida_entry.focus_set()

    def _cancelar_edicion_excluida(self):
        self._editar_excluida = None
        self._excluida_fecha_var.set("")
        self.excluida_accion.configure(text="Agregar")
        self.excluida_cancelar.state(["disabled"])
        self.excluida_cancelar.grid_remove()

    def _quitar_excluida(self):
        for iid in self.excluidas_tree.selection():
            self.excluidas_tree.delete(iid)
        self._cancelar_edicion_excluida()
        self._excluida_error_var.set("")
        self._actualizar_excepciones()
        self._actualizar_estado_generar()

    def _guardar_cierre(self):
        try:
            fecha = self._validar_fecha_texto(self._cierre_fecha_var.get())
            texto_hora = self._cierre_hora_var.get().strip()
            if not re.fullmatch(r"(?:[01]\d|2[0-3]):[0-5]\d", texto_hora):
                raise ValueError("Usa una hora válida con formato HH:MM.")
            hora = time(*map(int, texto_hora.split(":")))
            iid = self._editar_cierre
            existente = self.cierres_tree.exists(fecha.isoformat())
            if existente and existente != iid:
                raise ValueError("Ya hay un cierre para esta fecha; edítalo.")
            if iid is not None:
                self.cierres_tree.delete(iid)
            self.cierres_tree.insert(
                "", "end", iid=fecha.isoformat(),
                values=(fecha.strftime("%d/%m/%Y"), hora.strftime("%H:%M")),
            )
            self._cancelar_edicion_cierre()
            self._cierre_error_var.set("")
            self._actualizar_excepciones()
        except ValueError as error:
            self._cierre_error_var.set(str(error))
        self._actualizar_estado_generar()

    def _editar_cierre(self):
        seleccion = self.cierres_tree.selection()
        if not seleccion:
            self._cierre_error_var.set("Selecciona un cierre para editar.")
            return
        iid = seleccion[0]
        fecha, hora = self.cierres_tree.item(iid, "values")
        self._editar_cierre = iid
        self._cierre_fecha_var.set(fecha)
        self._cierre_hora_var.set(hora)
        self.cierre_accion.configure(text="Guardar cambios")
        self.cierre_cancelar.state(["!disabled"])
        self.cierre_cancelar.grid()
        self.cierre_fecha_entry.focus_set()

    def _cancelar_edicion_cierre(self):
        self._editar_cierre = None
        self._cierre_fecha_var.set("")
        self._cierre_hora_var.set("")
        self.cierre_accion.configure(text="Agregar")
        self.cierre_cancelar.state(["disabled"])
        self.cierre_cancelar.grid_remove()

    def _quitar_cierre(self):
        for iid in self.cierres_tree.selection():
            self.cierres_tree.delete(iid)
        self._cancelar_edicion_cierre()
        self._cierre_error_var.set("")
        self._actualizar_excepciones()
        self._actualizar_estado_generar()

    def _actualizar_excepciones(self):
        if self.excluidas_tree.get_children():
            self._excluidas_vacio.grid_remove()
        else:
            self._excluidas_vacio.grid()
        if self.cierres_tree.get_children():
            self._cierres_vacio.grid_remove()
        else:
            self._cierres_vacio.grid()
        excluidas = set(self.excluidas_tree.get_children())
        cierres = set(self.cierres_tree.get_children())
        coinciden = sorted(excluidas & cierres)
        if coinciden:
            fechas = ", ".join(date.fromisoformat(x).strftime("%d/%m/%Y") for x in coinciden)
            self._excepciones_aviso_var.set(
                f"{fechas}: prevalece la fecha excluida; no se aplicará su cierre."
            )
        else:
            self._excepciones_aviso_var.set(
                "Si una fecha está excluida y también tiene un cierre, prevalece la exclusión."
            )

    def _obtener_excepciones(self):
        fechas_excluidas = set()
        cierres = {}
        for iid in self.excluidas_tree.get_children():
            fechas_excluidas.add(date.fromisoformat(iid))
        for iid in self.cierres_tree.get_children():
            fecha_texto, hora_texto = self.cierres_tree.item(iid, "values")
            fecha = self._validar_fecha_texto(fecha_texto)
            if not re.fullmatch(r"(?:[01]\d|2[0-3]):[0-5]\d", hora_texto):
                raise ValueError(f"La hora de {fecha_texto} ya no es válida.")
            cierres[fecha] = time(*map(int, hora_texto.split(":")))
        return fechas_excluidas, cierres

    def _actualizar_estado_generar(self, periodo_valido=None):
        if self._modalidad.get() == "semanal":
            valido = bool(re.fullmatch(r"(?:0[1-9]|1[0-2])/\d{4}", self._periodo_var.get().strip()))
            self._poner_estado_boton_generar(bool(self.archivo and valido and not self._ocupado))
            return
        if periodo_valido is None:
            periodo_valido = self._validar_periodo_sin_actualizar()
        excepciones_validas = True
        if self.periodos_archivo and periodo_valido:
            fecha_excluida = self._excluida_fecha_var.get().strip()
            if fecha_excluida:
                try:
                    self._validar_fecha_texto(fecha_excluida)
                    self._excluida_error_var.set(
                        "Agrega esta fecha a la lista o limpia el campo."
                    )
                except ValueError as error:
                    self._excluida_error_var.set(str(error))
                excepciones_validas = False
            else:
                self._excluida_error_var.set("")

            texto_fecha_cierre = self._cierre_fecha_var.get().strip()
            texto_hora_cierre = self._cierre_hora_var.get().strip()
            if texto_fecha_cierre or texto_hora_cierre:
                try:
                    if not texto_fecha_cierre or not texto_hora_cierre:
                        raise ValueError("Completa la fecha y la hora del cierre.")
                    self._validar_fecha_texto(texto_fecha_cierre)
                    if not re.fullmatch(r"(?:[01]\d|2[0-3]):[0-5]\d", texto_hora_cierre):
                        raise ValueError("Usa una hora válida con formato HH:MM.")
                    self._cierre_error_var.set(
                        "Agrega este cierre a la lista o limpia los campos."
                    )
                except ValueError as error:
                    self._cierre_error_var.set(str(error))
                excepciones_validas = False
            else:
                self._cierre_error_var.set("")
            try:
                self._obtener_excepciones()
            except ValueError as error:
                excepciones_validas = False
                self._excepciones_aviso_var.set(str(error))
        hojas_validas = False
        if self._inspeccion:
            seleccionadas, errores = self._validar_selecciones_pestanas()
            hojas_validas = (
                "biometrico" in seleccionadas
                and "horarios" in seleccionadas
                and not errores.get("biometrico")
                and not errores.get("horarios")
            )
        habilitado = bool(
            self.archivo and hojas_validas and periodo_valido
            and excepciones_validas and not self._ocupado
        )
        self._poner_estado_boton_generar(habilitado)

    def _actualizar_lista_no_laborables(self):
        if not hasattr(self, "semanal_fechas_tree"):
            return
        for iid in self.semanal_fechas_tree.get_children():
            self.semanal_fechas_tree.delete(iid)
        for dia in sorted(self._fechas_no_laborables_semanales):
            self.semanal_fechas_tree.insert("", "end", iid=dia.isoformat(),
                                            values=(dia.strftime("%d/%m/%Y"),))

    def _agregar_fecha_no_laborable(self):
        texto = self._fecha_no_laborable_var.get().strip()
        periodo = self._periodo_var.get().strip()
        try:
            if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", texto):
                raise ValueError("Ingresa la fecha con formato DD/MM/AAAA.")
            dia = datetime.strptime(texto, "%d/%m/%Y").date()
            if not re.fullmatch(r"(?:0[1-9]|1[0-2])/\d{4}", periodo):
                raise ValueError("Selecciona primero un período válido.")
            mes, anio = map(int, periodo.split("/"))
            if (dia.month, dia.year) != (mes, anio):
                raise ValueError("La fecha debe pertenecer al período seleccionado.")
            if dia in self._fechas_no_laborables_semanales:
                raise ValueError("Esa fecha ya está en la lista.")
            self._fechas_no_laborables_semanales.add(dia)
            self._fecha_no_laborable_var.set("")
            self._fecha_no_laborable_error_var.set("")
            self._actualizar_lista_no_laborables()
        except ValueError as error:
            self._fecha_no_laborable_error_var.set(str(error))

    def _quitar_fecha_no_laborable(self):
        seleccion = self.semanal_fechas_tree.selection()
        if not seleccion:
            return
        dia = date.fromisoformat(seleccion[0])
        self._fechas_no_laborables_semanales.discard(dia)
        self._fecha_no_laborable_error_var.set("")
        self._actualizar_lista_no_laborables()

    def _poner_estado_boton_generar(self, habilitado):
        color_fondo = _AZUL if habilitado else "#D0D5DD"
        color_texto = _BLANCO if habilitado else "#344054"
        self.boton_generar.configure(
            state=tk.NORMAL if habilitado else tk.DISABLED,
            background=color_fondo,
            foreground=color_texto,
            disabledforeground="#344054",
        )

    def _validar_periodo_sin_actualizar(self):
        texto = self._periodo_var.get().strip()
        if not re.fullmatch(r"(0[1-9]|1[0-2])/\d{4}", texto) or not self.periodos_archivo:
            return False
        mes, anio = map(int, texto.split("/"))
        disponibles = {tuple(map(int, p.split("/"))) for p in self.periodos_archivo}
        return (
            (mes, anio) in disponibles
            or any(destino == anio and (mes, origen) in disponibles for origen, destino in EQUIVALENCIAS_ANIO_BIOMETRICO.items())
            or any(m == mes for m, _ in disponibles)
        )

    def _generar_reporte(self):
        if self._modalidad.get() == "semanal":
            periodo = self._periodo_var.get().strip()
            if not self._validar_periodo() or not self.archivo:
                return
            seleccionadas, errores = self._validar_hojas_semanales()
            if errores:
                self._reporte_estado_var.set(
                    "Revisa las hojas seleccionadas: " + " ".join(errores.values())
                )
                self._reporte_estado_label.configure(style="Error.TLabel")
                return
            self._establecer_ocupado(True)
            self._reporte_estado_var.set("Validando hojas y calculando horas semanales…")
            self._reporte_estado_label.configure(style="Muted.TLabel")
            threading.Thread(target=self._trabajador_semanal,
                             args=(self.archivo, periodo,
                                   tuple(self._fechas_no_laborables_semanales),
                                   seleccionadas["biometrico"], seleccionadas["docentes"],
                                   seleccionadas["devengar"]), daemon=True).start()
            return
        if not self._validar_periodo():
            return
        self._datos_dashboard = None
        try:
            excluidas, cierres = self._obtener_excepciones()
        except ValueError as error:
            self._excepciones_aviso_var.set(str(error))
            return
        if not self.archivo:
            return
        periodo = self._periodo_var.get().strip()
        entrada = {
            "archivo": self.archivo,
            "periodo": periodo,
            "excluidas": excluidas,
            "cierres": cierres,
            "hoja_biometrico": self._info_pestana_seleccionada(
                "biometrico", self._pestana_bio_var.get()
            )[0],
            "hoja_horarios": self._info_pestana_seleccionada(
                "horarios", self._pestana_horarios_var.get()
            )[0],
        }
        dedicacion_info = self._info_pestana_seleccionada(
            "dedicacion", self._pestana_dedicacion_var.get()
        )
        entrada["hoja_dedicacion"] = dedicacion_info[0] if dedicacion_info else None
        self._establecer_ocupado(True)
        self._reporte_estado_var.set("Generando reporte…")
        self._reporte_estado_label.configure(style="Muted.TLabel")
        self._restablecer_panel_ejecucion()
        for item in self.resumen.get_children():
            self.resumen.delete(item)
        self.resumen_empty.grid()
        self.reporte_nombre_var.set("")
        self.reporte_path_var.set("")
        self.boton_abrir.state(["disabled"])
        threading.Thread(target=self._trabajador_generar, args=(entrada,), daemon=True).start()

    def _trabajador_semanal(
        self, archivo, periodo, fechas_no_laborables=(), hoja_biometrico=None,
        hoja_docentes=None, hoja_devengar=None
    ):
        try:
            resultado = horas_semanales.analizar(
                archivo, periodo, fechas_no_laborables,
                hoja_biometrico=hoja_biometrico,
                hoja_docentes=hoja_docentes,
                hoja_devengar=hoja_devengar,
            )
            self._preguntas.put(("resultado_semanal", (archivo, resultado), None))
        except Exception as error:
            self._preguntas.put(("error", error, None))

    def _cambiar_modalidad(self):
        semanal = self._modalidad.get() == "semanal"
        for seccion in (self._seccion_inicio, self._seccion_excepciones,
                        self._seccion_advertencias):
            seccion.grid_remove() if semanal else seccion.grid()
        self._configurar_selectores_modalidad()
        if semanal:
            self._panel_no_laborables.grid()
        else:
            self._panel_no_laborables.grid_remove()
        if semanal:
            self.archivo_frame.configure(text="Excel y período")
            self._reporte_estado_var.set(
                "Selecciona un Excel y confirma las tres hojas de horas semanales."
            )
        else:
            self.archivo_frame.configure(text="Archivo y período")
            self._reporte_estado_var.set("Prepara el período, revisa excepciones y genera el reporte.")
        if self.archivo and not self._ocupado and (
            (semanal and self._inspeccion_semanal is None)
            or (not semanal and self._inspeccion is None)
        ):
            self._iniciar_inspeccion(self.archivo, inicial=False)
            return
        if semanal and self._inspeccion_semanal:
            self._validar_hojas_semanales()
        self._validar_periodo()

    def _mostrar_dashboard_semanal(self, resultado):
        metricas = horas_semanales.metricas(resultado)
        for hijo in self._dashboard_embebido.winfo_children():
            hijo.destroy()
        pagina = ttk.Frame(self._dashboard_embebido, padding=12)
        pagina.grid(sticky="ew")
        pagina.columnconfigure((0, 1, 2), weight=1)
        datos = (("Docentes seleccionados", metricas["seleccionados"]),
                 ("Encontrados en biométrico", metricas["encontrados"]),
                 ("Con horas registradas", metricas["con_horas"]),
                 ("Total de horas", horas_semanales.formato(metricas["total"])),
                 ("Promedio por docente", horas_semanales.formato(metricas["promedio"])),
                 ("Docentes con marcaciones incompletas", metricas["incompletos"]),
                 ("Días con marcaciones inválidas", metricas["invalidos"]))
        for i, (titulo, valor) in enumerate(datos):
            ttk.Label(pagina, text=f"{titulo}\n{valor}", padding=8,
                      relief="solid", font=("Segoe UI", 10, "bold")).grid(
                          row=i//3, column=i%3, sticky="ew", padx=4, pady=4)
        grafico = tk.Canvas(pagina, height=190, background="white", highlightthickness=0)
        grafico.grid(row=2, column=0, columnspan=3, sticky="ew", pady=8)
        maximo = max((m for _, m in metricas["semanas"]), default=0) or 1
        for i, (label, minutos) in enumerate(metricas["semanas"]):
            y=18+i*27; ancho=480*minutos/maximo
            grafico.create_text(8,y+9,text=label,anchor="w",fill=_TEXTO)
            grafico.create_rectangle(105,y,105+ancho,y+18,fill=_AZUL_BARRA,outline="")
            grafico.create_text(112+ancho,y+9,text=horas_semanales.formato(minutos),anchor="w",fill=_TEXTO)
        resumen = "\n".join(metricas["novedades"][:8]) or "Sin novedades pendientes."
        ttk.Label(pagina, text="Novedades pendientes\n"+resumen,
                  wraplength=850, justify="left").grid(row=3,column=0,columnspan=3,sticky="w")
        extras = ttk.Frame(pagina)
        extras.grid(row=4,column=0,columnspan=3,sticky="ew",pady=(8,0))
        ttk.Label(extras, text="Docentes con más horas\n" + "\n".join(
            f"{i}. {nombre}: {horas_semanales.formato(minutos)}"
            for i,(nombre,minutos) in enumerate(metricas["top"],1)
        ), justify="left").pack(side="left",anchor="nw",padx=(0,32))
        ttk.Label(extras, text="Distribución por dedicación\n" + "\n".join(
            f"{nombre}: {cantidad}"
            for nombre,cantidad in metricas["dedicaciones"].items()
        ), justify="left").pack(side="left",anchor="nw")
        dona = tk.Canvas(extras, width=150, height=150, background="white", highlightthickness=0)
        dona.pack(side="left", padx=18)
        total_dona = sum(metricas["dedicaciones"].values())
        if total_dona:
            inicio = 90
            colores = ("#2563EB", "#168A8A", "#D69200", "#E26A2C", "#98A2B3")
            for i, cantidad in enumerate(metricas["dedicaciones"].values()):
                extension = -360 * cantidad / total_dona
                dona.create_arc(8, 8, 142, 142, start=inicio, extent=extension,
                                fill=colores[i % len(colores)], outline="white", width=2)
                inicio += extension
            dona.create_oval(46,46,104,104,fill="white",outline="white")
            dona.create_text(75,75,text=str(total_dona),font=("Segoe UI",12,"bold"))
        else:
            dona.create_text(75,75,text="Sin datos",fill=_SECUNDARIO)

    def _trabajador_generar(self, entrada):
        equivalencias_ruta = ruta_equivalencias()
        try:
            equivalencias = leer_equivalencias(equivalencias_ruta)
            equivalencias_originales = equivalencias.copy()

            def preguntar(tipo, datos):
                respuesta = queue.Queue(maxsize=1)
                self._preguntas.put((tipo, datos, respuesta))
                return respuesta.get()

            opciones = {
                "equivalencias": equivalencias,
                "hoja_biometrico": entrada["hoja_biometrico"],
                "hoja_horarios": entrada["hoja_horarios"],
                "seleccionar_coincidencia": lambda nombre_h, candidatos: preguntar(
                    "coincidencia", (nombre_h, candidatos)
                ),
            }
            try:
                jornadas = cargar(entrada["archivo"], entrada["periodo"], **opciones)
            except PeriodoOrigenRequeridoError as error:
                anio_origen = preguntar("anio_origen", error)
                if anio_origen is None:
                    raise _Cancelado
                jornadas = cargar(
                    entrada["archivo"],
                    entrada["periodo"],
                    anio_origen,
                    **opciones,
                )
            resultado = generar(jornadas, entrada["excluidas"], entrada["cierres"])
            cumplimiento = None
            aviso_cumplimiento = ""
            if entrada.get("hoja_dedicacion"):
                try:
                    cumplimiento = calcular_cumplimiento(
                        entrada["archivo"], entrada["periodo"], jornadas,
                        entrada["excluidas"], entrada["cierres"],
                        entrada["hoja_horarios"],
                        entrada["hoja_biometrico"],
                        entrada["hoja_dedicacion"],
                    )
                except Exception as error_cumplimiento:
                    aviso_cumplimiento = (
                        "No se generó Cumplimiento de horas; los cuatro reportes "
                        f"anteriores se conservaron. Detalle: {error_cumplimiento}"
                    )
            else:
                aviso_cumplimiento = (
                    "No se generó Cumplimiento de horas: no existe una pestaña "
                    "DEDICACION válida seleccionada. Se conservaron los cuatro reportes originales."
                )
            casos = _casos_para_revisar(jornadas, entrada["excluidas"])
            alertas, notas = _preparar_alertas(jornadas, entrada["excluidas"])
            identidades = []
            for jornada in jornadas:
                observacion = clave(jornada.observacion or "")
                if jornada.revision_sin_fecha and (
                    "COINCIDENCIA SIN CONFIRMAR" in observacion
                    or "COINCIDENCIA AMBIGUA" in observacion
                ):
                    identidades.append({
                        "docente": jornada.nombre,
                        "cedula": jornada.cedula or "—",
                        "problema": jornada.observacion,
                        "origen": _origen_horarios(jornada),
                    })
            self._preguntas.put(("advertencias", (alertas, identidades, casos), None))
            ruta_salida = preguntar("guardar_reporte", entrada)
            if ruta_salida is None:
                raise _Cancelado
            while True:
                try:
                    exportar(ruta_salida, entrada["periodo"], resultado, cumplimiento)
                    break
                except Exception as error_guardado:
                    if cumplimiento is not None:
                        try:
                            exportar(ruta_salida, entrada["periodo"], resultado)
                            cumplimiento = None
                            aviso_fallback = (
                                "No se pudo escribir Cumplimiento de horas; se guardaron "
                                f"los cuatro reportes anteriores. Detalle: {error_guardado}"
                            )
                            aviso_cumplimiento = " ".join(
                                parte for parte in (aviso_cumplimiento, aviso_fallback) if parte
                            )
                            break
                        except Exception:
                            pass
                    reintentar = preguntar(
                        "error_guardado", (ruta_salida, error_guardado)
                    )
                    if not reintentar:
                        raise _Cancelado
                    ruta_salida = preguntar("guardar_reporte", entrada)
                    if ruta_salida is None:
                        raise _Cancelado
            aviso_configuracion = aviso_cumplimiento
            if equivalencias != equivalencias_originales:
                try:
                    guardar_equivalencias(equivalencias_ruta, equivalencias)
                except OSError as error:
                    aviso_configuracion = f"No se pudieron guardar las coincidencias: {error}"
            self._preguntas.put(
                (
                    "resultado",
                    (
                        ruta_salida, resultado, aviso_configuracion, cumplimiento, jornadas,
                        entrada["excluidas"], entrada["cierres"], entrada["periodo"],
                    ),
                    None,
                )
            )
        except _Cancelado:
            self._preguntas.put(("cancelado", None, None))
        except Exception as error:
            self._preguntas.put(("error", error, None))

    def _revisar_mensajes(self):
        try:
            while True:
                tipo, datos, respuesta = self._preguntas.get_nowait()
                if tipo == "coincidencia":
                    self._dialogo_coincidencia(datos, respuesta)
                elif tipo == "advertencias":
                    self._actualizar_advertencias(datos)
                elif tipo == "anio_origen":
                    self._dialogo_anio(datos, respuesta)
                elif tipo == "archivo_cargado":
                    self._mostrar_archivo_cargado(*datos)
                elif tipo == "guardar_reporte":
                    self._dialogo_guardar_reporte(datos, respuesta)
                elif tipo == "error_guardado":
                    ruta, error = datos
                    reintentar = messagebox.askretrycancel(
                        "No se pudo guardar el reporte",
                        f"No se pudo guardar el archivo en:\n{ruta}\n\n{error}\n\n"
                        "Pulsa Reintentar para elegir otra ruta o Cancelar para terminar sin guardar.",
                        parent=self.root,
                    )
                    respuesta.put(reintentar)
                elif tipo == "resultado":
                    self._mostrar_resultado(*datos)
                elif tipo == "resultado_semanal":
                    self._guardar_resultado_semanal(*datos)
                elif tipo == "error":
                    self._mostrar_error(datos)
                elif tipo == "cancelado":
                    self._establecer_ocupado(False)
                    self._reporte_estado_var.set(
                        "Guardado cancelado. No se generó el Excel; puedes volver a pulsar “Generar reporte”."
                    )
        except queue.Empty:
            pass
        if self.root.winfo_exists():
            self.root.after(100, self._revisar_mensajes)

    def _dialogo_guardar_reporte(self, entrada, respuesta):
        archivo_fuente = Path(entrada["archivo"])
        nombre_sugerido = f"reporte_{entrada['periodo'].replace('/', '_')}.xlsx"
        while True:
            seleccion = filedialog.asksaveasfilename(
                parent=self.root,
                title="Guardar reporte de Control Biométrico",
                initialdir=str(archivo_fuente.parent),
                initialfile=nombre_sugerido,
                defaultextension=".xlsx",
                filetypes=[("Libro de Excel", "*.xlsx")],
                confirmoverwrite=True,
            )
            if not seleccion:
                respuesta.put(None)
                return
            ruta_salida = Path(seleccion)
            if _misma_ruta_archivo(ruta_salida, archivo_fuente):
                messagebox.showerror(
                    "No se puede reemplazar el Excel fuente",
                    "El reporte debe guardarse en un archivo distinto al Excel fuente. "
                    "Elige otro nombre o carpeta.",
                    parent=self.root,
                )
                continue
            respuesta.put(ruta_salida)
            return

    def _guardar_resultado_semanal(self, archivo, resultado):
        periodo = resultado["periodo"].replace("/", "_")
        seleccion = filedialog.asksaveasfilename(
            parent=self.root, title="Guardar reporte de horas semanales",
            initialdir=str(Path(archivo).parent),
            initialfile=f"horas_trabajadas_{periodo}.xlsx",
            defaultextension=".xlsx", filetypes=[("Libro de Excel", "*.xlsx")],
            confirmoverwrite=True,
        )
        if not seleccion:
            self._establecer_ocupado(False)
            self._reporte_estado_var.set("Guardado cancelado. No se generó el Excel.")
            return
        try:
            if _misma_ruta_archivo(seleccion, archivo):
                raise ValueError("El reporte debe guardarse en un archivo distinto al Excel fuente.")
            horas_semanales.exportar(seleccion, resultado)
            self._salida_generada = Path(seleccion)
            self._mostrar_dashboard_semanal(resultado)
            self.reporte_nombre_var.set(f"Archivo: {self._salida_generada.name}")
            self.reporte_path_var.set(f"Ubicación: {self._salida_generada}")
            self._reporte_estado_var.set("Reporte semanal generado correctamente.")
            self._reporte_estado_label.configure(style="Success.TLabel")
            self.boton_abrir.state(["!disabled"])
        except Exception as error:
            self._reporte_estado_var.set(f"No se pudo guardar el reporte: {error}")
            self._reporte_estado_label.configure(style="Error.TLabel")
        finally:
            self._establecer_ocupado(False)

    def _dialogo_coincidencia(self, datos, respuesta):
        nombre_horario, candidatos = datos
        dialogo = tk.Toplevel(self.root)
        dialogo.title("Confirmar coincidencia de nombres")
        dialogo.transient(self.root)
        dialogo.geometry("620x390")
        dialogo.minsize(520, 330)
        dialogo.configure(background=_BLANCO)
        marco = ttk.Frame(dialogo, padding=22)
        marco.pack(fill="both", expand=True)
        marco.columnconfigure(0, weight=1)
        marco.rowconfigure(4, weight=1)
        ttk.Label(
            marco, text="Posible coincidencia de docente",
            font=("Segoe UI Semibold", 12),
        ).grid(row=0, column=0, sticky="w", pady=(0, 12))
        ttk.Label(marco, text="Nombre en HORARIOS AE", style="Muted.TLabel").grid(
            row=1, column=0, sticky="w"
        )
        ttk.Label(marco, text=nombre_horario, wraplength=540).grid(
            row=2, column=0, sticky="w", pady=(2, 10)
        )
        pregunta = (
            "Selecciona la persona de BIOMETRICO que corresponde:"
            if len(candidatos) > 1
            else "Confirma si este registro corresponde a la misma persona:"
        )
        ttk.Label(marco, text=pregunta, style="Muted.TLabel").grid(
            row=3, column=0, sticky="w", pady=(0, 6)
        )
        tabla = ttk.Treeview(
            marco, columns=("nombre", "cedula"), show="headings",
            height=max(1, min(7, len(candidatos))), selectmode="browse",
        )
        tabla.heading("nombre", text="Nombre en BIOMETRICO")
        tabla.heading("cedula", text="Cédula")
        tabla.column("nombre", width=360, anchor="w")
        tabla.column("cedula", width=130, anchor="w", stretch=False)
        tabla.grid(row=4, column=0, sticky="nsew")
        for indice, candidato in enumerate(candidatos):
            tabla.insert(
                "", "end", iid=str(indice),
                values=(candidato["nombre"], candidato["cedula"] or "Sin cédula"),
            )
        acciones = ttk.Frame(marco)
        acciones.grid(row=5, column=0, sticky="e", pady=(14, 0))

        def responder(confirmar):
            seleccion = tabla.selection()
            candidata = candidatos[int(seleccion[0])] if confirmar and seleccion else None
            if not respuesta.full():
                respuesta.put(candidata["identidad"] if candidata else None)
            dialogo.destroy()

        boton_confirmar = tk.Button(
            acciones,
            text=("Sí, es la misma persona" if len(candidatos) == 1
                  else "Usar candidato seleccionado"),
            command=lambda: responder(True),
            state=tk.DISABLED,
            background="#D0D5DD",
            foreground="#344054",
            activebackground="#D0D5DD",
            activeforeground="#344054",
            disabledforeground="#344054",
            relief="flat",
            borderwidth=0,
            padx=14,
            pady=8,
            font=("Segoe UI Semibold", 9),
        )
        boton_confirmar.pack(side="right")
        ttk.Button(
            acciones, text="No relacionar", command=lambda: responder(False)
        ).pack(side="right", padx=(0, 8))

        def actualizar_confirmacion(_evento=None):
            seleccionado = bool(tabla.selection())
            boton_confirmar.configure(
                state=tk.NORMAL if seleccionado else tk.DISABLED,
                background=_AZUL if seleccionado else "#D0D5DD",
                foreground=_BLANCO if seleccionado else "#344054",
                activebackground=_AZUL_OSCURO if seleccionado else "#D0D5DD",
                activeforeground=_BLANCO if seleccionado else "#344054",
                disabledforeground="#344054",
            )

        tabla.bind("<<TreeviewSelect>>", actualizar_confirmacion)
        if len(candidatos) == 1:
            tabla.selection_set("0")
            actualizar_confirmacion()
        tabla.bind("<Double-1>", lambda _evento: responder(True) if tabla.selection() else None)
        dialogo.protocol("WM_DELETE_WINDOW", lambda: responder(False))
        dialogo.grab_set()
        tabla.focus_set()

    def _dialogo_anio(self, error, respuesta):
        dialogo = tk.Toplevel(self.root)
        dialogo.title("Confirmar período de origen")
        dialogo.transient(self.root)
        dialogo.resizable(False, False)
        marco = ttk.Frame(dialogo, padding=22)
        marco.grid(sticky="nsew")
        ttk.Label(marco, text=str(error), wraplength=480).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 12))
        ttk.Label(marco, text="Año de origen").grid(row=1, column=0, sticky="w", padx=(0, 12))
        variable = tk.StringVar(value=str(error.anios_origen[0]) if error.anios_origen else "")
        selector = ttk.Combobox(
            marco, textvariable=variable, values=tuple(map(str, error.anios_origen)), state="readonly", width=12
        )
        selector.grid(row=1, column=1, sticky="w")
        acciones = ttk.Frame(marco)
        acciones.grid(row=2, column=0, columnspan=2, sticky="e", pady=(18, 0))

        def responder(valor):
            if valor is True and not variable.get():
                return
            if not respuesta.empty():
                return
            respuesta.put(int(variable.get()) if valor is True else None)
            dialogo.destroy()

        ttk.Button(acciones, text="Cancelar", command=lambda: responder(False)).pack(side="right", padx=(8, 0))
        ttk.Button(acciones, text="Confirmar período", style="Primary.TButton", command=lambda: responder(True)).pack(side="right")
        dialogo.protocol("WM_DELETE_WINDOW", lambda: responder(False))
        dialogo.grab_set()
        selector.focus_set()

    def _mostrar_resultado(
        self, ruta, filas, aviso,
        cumplimiento=None, jornadas=None, fechas_excluidas=None,
        cierres=None, periodo=None,
    ):
        self._establecer_ocupado(False)
        self._salida_generada = Path(ruta)
        self._datos_dashboard = calcular_metricas_dashboard(
            jornadas or (),
            filas,
            cumplimiento=cumplimiento,
            fechas_excluidas=fechas_excluidas or frozenset(),
            cierres=cierres,
            periodo=periodo,
        )
        actualizar_dashboard_embebido(
            self._dashboard_embebido,
            self._datos_dashboard,
        )
        for item in self.resumen.get_children():
            self.resumen.delete(item)
        for pestana in ("Marcaciones", "Atrasos", "Salidas anticipadas", "Horas extra"):
            self.resumen.insert("", "end", values=(pestana, len(filas.get(pestana, []))))
        self.resumen_empty.grid_remove()
        self.reporte_nombre_var.set(f"Archivo: {self._salida_generada.name}")
        self.reporte_path_var.set(f"Ubicación: {self._salida_generada}")
        self._reporte_estado_var.set("Reporte generado correctamente.")
        self._reporte_estado_label.configure(style="Success.TLabel")
        self.boton_abrir.state(["!disabled"])
        if aviso:
            self._reporte_estado_var.set(f"Reporte generado. {aviso}")
            self._reporte_estado_label.configure(style="Warning.TLabel")

    def _mostrar_error(self, error):
        self._establecer_ocupado(False)
        if isinstance(error, PeriodoSinRegistrosError):
            mensaje = str(error)
        elif isinstance(error, PermissionError) or getattr(error, "winerror", None) in (32, 33):
            mensaje = self._mensaje_acceso(error)
            self._estado_archivo_var.set(mensaje)
            self._estado_archivo_label.configure(style="Error.TLabel")
            self.boton_reintentar.grid()
            self._error_acceso = True
        elif isinstance(error, FileNotFoundError):
            mensaje = "No se encontró el archivo seleccionado. Vuelve a seleccionarlo."
        elif isinstance(error, (ValueError, KeyError)):
            mensaje = str(error)
        else:
            mensaje = "No se pudo generar el reporte. Revisa el archivo, las pestañas y el período e inténtalo otra vez."
        self._reporte_estado_var.set(mensaje)
        self._reporte_estado_label.configure(style="Error.TLabel")

    def _abrir_excel(self):
        if self._salida_generada is None:
            return
        try:
            os.startfile(self._salida_generada)
        except (AttributeError, OSError) as error:
            self._reporte_estado_var.set(f"No se pudo abrir el Excel: {error}")
            self._reporte_estado_label.configure(style="Error.TLabel")

    def _establecer_ocupado(self, ocupado):
        self._ocupado = ocupado
        self.progreso.stop()
        if ocupado:
            self._estado_proceso_footer.grid()
            self.progreso.grid()
            self.progreso.start(10)
            self._poner_estado_boton_generar(False)
        else:
            self._estado_proceso_footer.grid_remove()
            self.progreso.grid_remove()
        for control in self._controles:
            try:
                if control is self.excluida_cancelar:
                    deshabilitar = ocupado or self._editar_excluida is None
                elif control is self.cierre_cancelar:
                    deshabilitar = ocupado or self._editar_cierre is None
                else:
                    deshabilitar = ocupado
                control.state(["disabled"] if deshabilitar else ["!disabled"])
            except tk.TclError:
                pass
        self.boton_archivo.state(["disabled"] if ocupado else ["!disabled"])
        self.periodo_entry.state(["disabled"] if ocupado else ["!disabled"])
        for selector in (getattr(self, "pestana_bio_combo", None), getattr(self, "pestana_horarios_combo", None)):
            if selector is not None:
                selector.configure(state="disabled" if ocupado else "normal")
        if hasattr(self, "boton_reintentar"):
            self.boton_reintentar.state(["disabled"] if ocupado else ["!disabled"])
        if not ocupado:
            self._actualizar_estado_generar()

    def _cerrar(self):
        if self._ocupado:
            self._reporte_estado_var.set("El reporte sigue procesándose. Espera a que termine antes de cerrar.")
            return
        self.root.destroy()


def ejecutar_grafica():
    root = tk.Tk()
    VentanaControlBiometrico(root)
    root.mainloop()
