import calendar
import math
import re
from collections import defaultdict
from datetime import date, datetime, time, timedelta

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel

from control_biometrico.dominio.modelos import Jornada
from control_biometrico.dominio.nombres import clave
from control_biometrico.dominio.registros_biometricos import (
    es_fila_total_horas, iterar_registros_biometricos,
)
from control_biometrico.aplicacion.coincidencias import resolver_variantes


EQUIVALENCIAS_ANIO_BIOMETRICO = {2030: 2026}

ENCABEZADOS_BIOMETRICO = (
    "3. Apellidos y nombres", "4. Cedula", "7. Fecha", "8. Marc/Ent",
    "9. Marc/Sal", "9. Observaciones", "10. Justificacion",
)
ENCABEZADOS_HORARIOS = (
    "Docente", "Dia", "Hora de entrada", "Hora de salida", "Feriados",
)
REQUERIDOS_BIOMETRICO = ENCABEZADOS_BIOMETRICO[:5]
REQUERIDOS_HORARIOS = ENCABEZADOS_HORARIOS[:4]
ENCABEZADOS_DEDICACION = ("Identificacion", "Apellidos y nombres", "Descripcion", "Horas devengar")
ENCABEZADOS_PERMISOS = (
    "3. Apellidos y nombres", "4. Cedula", "7. Fecha", "9. Observaciones",
    "CCV", "SCV", "10. Justificacion",
)

_ALIAS_ENCABEZADOS = {
    "BIOMETRICO": {
        clave("3. Apellidos y nombres"): ("3. Apellidos y nombres", "Apellidos y nombres", "Nombre completo"),
        clave("4. Cedula"): ("4. Cedula", "Cedula", "Identificacion", "Numero de cedula", "Nro de cedula"),
        clave("7. Fecha"): ("7. Fecha", "Fecha", "Fecha de marcacion", "Fecha biometrica"),
        clave("8. Marc/Ent"): ("8. Marc/Ent", "Marc/Ent", "Entrada", "Hora de entrada real"),
        clave("9. Marc/Sal"): ("9. Marc/Sal", "Marc/Sal", "Salida", "Hora de salida real"),
        clave("9. Observaciones"): ("9. Observaciones", "Observaciones"),
        clave("10. Justificacion"): ("10. Justificacion", "Justificacion"),
        clave("CCV"): ("CCV", "Con cargo a vacaciones", "Con cargo a vacacion"),
        clave("SCV"): ("SCV", "Sin cargo a vacaciones", "Sin cargo a vacacion"),
    },
    "HORARIOS": {
        clave("Docente"): ("Docente", "Apellidos y nombres", "Nombre completo"),
        clave("Cedula"): ("Cedula", "Identificacion", "Numero de cedula", "Nro de cedula"),
        clave("Dia"): ("Dia", "Dia de semana"),
        clave("Hora de entrada"): ("Hora de entrada", "Hora entrada", "Entrada programada"),
        clave("Hora de salida"): ("Hora de salida", "Hora salida", "Salida programada"),
        clave("Feriados"): ("Feriados", "Fechas excluidas"),
    },
    "DEDICACION": {
        clave("Identificacion"): ("Identificacion", "Cedula", "Numero de cedula", "Nro de cedula"),
        clave("Apellidos y nombres"): ("Apellidos y nombres", "Nombre completo", "Docente"),
        clave("Descripcion"): ("Descripcion", "Tipo de dedicacion", "Jornada"),
        clave("Horas devengar"): ("Horas devengar", "Horas semanales", "Horas de dedicacion"),
    },
}


class PeriodoSinRegistrosError(ValueError):
    def __init__(self, periodo, periodos_disponibles):
        self.periodo = periodo
        self.periodos_disponibles = periodos_disponibles
        disponibles = ", ".join(periodos_disponibles)
        detalle = (
            f" Períodos detectados en el archivo: {disponibles}."
            if disponibles
            else " No se detectaron fechas válidas en BIOMETRICO."
        )
        super().__init__(f"No se encontraron marcaciones para {periodo}.{detalle}")


class PeriodoOrigenRequeridoError(ValueError):
    def __init__(self, periodo, periodos_disponibles, anios_origen):
        self.periodo = periodo
        self.periodos_disponibles = periodos_disponibles
        self.anios_origen = tuple(anios_origen)
        periodos = ", ".join(periodos_disponibles)
        anios = ", ".join(str(anio) for anio in anios_origen)
        super().__init__(
            f"No hay fechas para {periodo}. Períodos detectados: {periodos}. "
            f"Confirma cuál año de origen del mismo mes se debe reasignar: {anios}."
        )


def hora(valor):
    if isinstance(valor, datetime):
        return valor.time().replace(tzinfo=None)
    if isinstance(valor, time):
        return valor.replace(tzinfo=None)
    if isinstance(valor, timedelta):
        if valor.total_seconds() < 0:
            return None
        segundos = int(valor.total_seconds()) % 86400
        return (datetime.min + timedelta(seconds=segundos)).time()
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        if not math.isfinite(valor) or valor < 0:
            return None
        segundos = int((valor % 1) * 86400)
        return (datetime.min + timedelta(seconds=segundos)).time()
    if isinstance(valor, str):
        texto = valor.strip()
        if not texto:
            return None
        try:
            return datetime.fromisoformat(texto).time()
        except ValueError:
            pass
        for formato in ("%H:%M", "%H:%M:%S", "%H:%M:%S.%f"):
            try:
                return datetime.strptime(texto, formato).time()
            except ValueError:
                continue
    return None


def fecha(valor):
    """Interpreta la fecha almacenada sin reasignar su año."""
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        try:
            convertida = from_excel(valor)
            if isinstance(convertida, datetime):
                return convertida.date()
            if isinstance(convertida, date):
                return convertida
        except (OverflowError, TypeError, ValueError):
            return None
    if isinstance(valor, str):
        texto = valor.strip()
        for formato in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y"):
            try:
                return datetime.strptime(texto, formato).date()
            except ValueError:
                continue
        try:
            return datetime.fromisoformat(texto).date()
        except ValueError:
            return None
    return None


def _periodo(periodo):
    if not re.fullmatch(r"(0[1-9]|1[0-2])/\d{4}", periodo):
        raise ValueError("Período inválido, usa MM/AAAA")
    mes, anio = map(int, periodo.split("/"))
    return mes, anio


def _rol_encabezados(encabezados):
    claves = {clave(x) for x in encabezados}
    if clave("7. Fecha") in claves:
        return "BIOMETRICO"
    if clave("Horas devengar") in claves:
        return "DEDICACION"
    return "HORARIOS"


def _indices_fila(fila, encabezados, rol):
    aliases = _ALIAS_ENCABEZADOS[rol]
    indices = {}
    duplicados = {}
    campos = list(encabezados)
    if rol == "HORARIOS" and clave("Cedula") not in {clave(x) for x in campos}:
        campos.append("Cedula")
    if rol == "BIOMETRICO":
        campos.extend(x for x in ("CCV", "SCV") if clave(x) not in {clave(c) for c in campos})
    for indice, valor in enumerate(fila):
        if valor is None:
            continue
        normalizado = clave(valor)
        for nombre in campos:
            canonico = clave(nombre)
            opciones = aliases.get(canonico, (nombre,))
            if normalizado in {clave(opcion) for opcion in opciones}:
                if canonico in indices:
                    duplicados.setdefault(canonico, [indices[canonico]]).append(indice)
                else:
                    indices[canonico] = indice
    return indices, duplicados


def _localizar_encabezados(hoja, encabezados, requeridos=None):
    requeridos = tuple(requeridos or encabezados)
    rol = _rol_encabezados(encabezados)
    candidatos = []
    duplicados_encabezado = []
    for numero, fila in enumerate(hoja.iter_rows(values_only=True), 1):
        indices, duplicados = _indices_fila(fila, encabezados, rol)
        if all(clave(nombre) in indices for nombre in requeridos):
            if duplicados:
                duplicados_encabezado.append((numero, duplicados))
            else:
                candidatos.append((numero, indices, len(indices)))
    if duplicados_encabezado:
        numero, duplicados = duplicados_encabezado[0]
        raise ValueError(f"Encabezados duplicados o ambiguos en {hoja.title}, fila {numero}: " + ", ".join(duplicados))
    if candidatos:
        max_campos = max(c[2] for c in candidatos)
        mejores = [c for c in candidatos if c[2] == max_campos]
        if len(mejores) != 1:
            raise ValueError(f"Hay varias filas candidatas para encabezados en {hoja.title}; revise la estructura.")
        return mejores[0][0], mejores[0][1]
    faltantes = [nombre for nombre in requeridos if clave(nombre) not in {
        clave(opcion) for fila in hoja.iter_rows(values_only=True) for valor in fila if valor is not None
        for opcion in (valor,)
    }]
    raise ValueError(f"Faltan encabezados en la hoja {hoja.title}: " + ", ".join(faltantes or requeridos))


def _encabezados_disponibles(hoja, encabezados, requeridos=None):
    requeridos = tuple(requeridos or encabezados)
    rol = _rol_encabezados(encabezados)
    faltantes_globales = {clave(nombre) for nombre in requeridos}
    for numero, fila in enumerate(hoja.iter_rows(values_only=True), 1):
        indices, duplicados = _indices_fila(fila, encabezados, rol)
        faltantes = tuple(nombre for nombre in requeridos if clave(nombre) not in indices)
        if all(clave(nombre) in indices for nombre in requeridos) and not duplicados:
            return numero, ()
        if duplicados:
            return None, ("Encabezados duplicados o ambiguos: " + ", ".join(duplicados),)
        if not faltantes and not duplicados:
            return numero, ()
        if len(faltantes) < len(faltantes_globales):
            faltantes_globales = {clave(x) for x in faltantes}
    esperados = {clave(nombre): nombre for nombre in requeridos}
    return None, tuple(esperados[k] for k in esperados if k in faltantes_globales)


def _resolver_hoja(libro, nombre):
    buscada = clave(nombre)
    coincidencias = [hoja for hoja in libro.worksheets if clave(hoja.title) == buscada]
    if len(coincidencias) != 1:
        raise ValueError(f"No se encontró una pestaña única llamada «{nombre}».")
    return coincidencias[0]


def _dia_semana(valor):
    dias = {
        "MONDAY": "LUNES",
        "TUESDAY": "MARTES",
        "WEDNESDAY": "MIERCOLES",
        "THURSDAY": "JUEVES",
        "FRIDAY": "VIERNES",
        "SATURDAY": "SABADO",
        "SUNDAY": "DOMINGO",
    }
    return dias.get(clave(valor), clave(valor))


def _texto_cedula(valor):
    formato = getattr(valor, "number_format", "")
    if hasattr(valor, "value"):
        valor = valor.value
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        texto = str(int(valor))
        mascara = formato.split(";")[0]
        return texto.zfill(len(mascara)) if re.fullmatch(r"0+", mascara) else texto
    if isinstance(valor, int):
        texto = str(valor)
        mascara = formato.split(";")[0]
        return texto.zfill(len(mascara)) if re.fullmatch(r"0+", mascara) else texto
    return str(valor).strip()


def _vacio(valor):
    return valor is None or (isinstance(valor, str) and not valor.strip())


def _fecha_objetivo(fecha_origen, anio_objetivo):
    try:
        return fecha_origen.replace(year=anio_objetivo)
    except ValueError as error:
        raise ValueError(
            f"La fecha {fecha_origen:%d/%m/%Y} no existe en {anio_objetivo}; "
            "no se modificó el día ni el mes."
        ) from error


def _leer_feriados(hoja, fila_encabezado, indice_feriados, mes, anio_objetivo):
    feriados = set()
    if indice_feriados is None:
        return feriados
    for (valor,) in hoja.iter_rows(
        min_row=fila_encabezado + 1,
        min_col=indice_feriados + 1,
        max_col=indice_feriados + 1,
        values_only=True,
    ):
        candidatos = []
        if isinstance(valor, (datetime, date)):
            candidatos.append(valor.date() if isinstance(valor, datetime) else valor)
        elif isinstance(valor, (int, float)) and not isinstance(valor, bool):
            if float(valor).is_integer() and 1 <= int(valor) <= 31:
                try:
                    feriados.add(date(anio_objetivo, mes, int(valor)))
                except ValueError:
                    pass
                continue
            try:
                convertido = from_excel(valor)
                if isinstance(convertido, datetime):
                    candidatos.append(convertido.date())
                elif isinstance(convertido, date):
                    candidatos.append(convertido)
            except (OverflowError, TypeError, ValueError):
                pass
        elif isinstance(valor, str) and valor.strip():
            texto = valor.strip()
            for formato in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y"):
                try:
                    candidatos.append(datetime.strptime(texto, formato).date())
                    break
                except ValueError:
                    continue
            if not candidatos:
                sin_anio = re.fullmatch(r"(\d{1,2})[/-](\d{1,2})", texto)
                if sin_anio:
                    primero, segundo = map(int, sin_anio.groups())
                    dia_feriado = (
                        segundo if primero == mes else primero if segundo == mes else None
                    )
                    if dia_feriado is not None:
                        try:
                            feriados.add(date(anio_objetivo, mes, dia_feriado))
                        except ValueError:
                            pass
                        continue
                trozos = re.split(r"[,;\s]+", texto)
                if all(trozo.isdigit() for trozo in trozos if trozo):
                    for trozo in trozos:
                        if trozo and 1 <= int(trozo) <= 31:
                            try:
                                feriados.add(date(anio_objetivo, mes, int(trozo)))
                            except ValueError:
                                pass
        for feriado in candidatos:
            if feriado.month == mes and feriado.year == anio_objetivo:
                feriados.add(feriado)
            elif feriado.month == mes and feriado.year not in (anio_objetivo,):
                # Solo se corrige el año biométrico; el feriado conserva su año original.
                continue
    return feriados


def _seleccionar_anio_origen(mes, anio, periodos, anio_origen_confirmado):
    if (anio, mes) in periodos:
        return anio
    anios_mismo_mes = sorted(y for y, m in periodos if m == mes)
    disponibles = [f"{m:02d}/{y}" for y, m in sorted(periodos)]
    if not anios_mismo_mes:
        raise PeriodoSinRegistrosError(f"{mes:02d}/{anio}", disponibles)

    if anio_origen_confirmado in anios_mismo_mes:
        return anio_origen_confirmado
    if anio_origen_confirmado is not None:
        raise PeriodoOrigenRequeridoError(
            f"{mes:02d}/{anio}", disponibles, anios_mismo_mes
        )
    # Equivalencia conocida para el libro de referencia: 2030 -> 2026.
    anio_equivalente = next(
        (
            origen
            for origen, destino in EQUIVALENCIAS_ANIO_BIOMETRICO.items()
            if destino == anio and origen in anios_mismo_mes
        ),
        None,
    )
    if anio_equivalente is not None:
        return anio_equivalente
    raise PeriodoOrigenRequeridoError(f"{mes:02d}/{anio}", disponibles, anios_mismo_mes)


def cargar(
    ruta, periodo, anio_origen_confirmado=None, *,
    equivalencias=None, confirmar_coincidencia=None, seleccionar_coincidencia=None,
    hoja_biometrico="BIOMETRICO", hoja_horarios="HORARIOS AE",
):
    mes, anio = _periodo(periodo)
    libro = load_workbook(ruta, read_only=True, data_only=True)
    try:
        biometrico = _resolver_hoja(libro, hoja_biometrico)
        horarios = _resolver_hoja(libro, hoja_horarios)
        if biometrico is horarios:
            raise ValueError("Las pestañas de timbradas y horarios deben ser distintas.")
        fila_b, indices_b = _localizar_encabezados(biometrico, ENCABEZADOS_BIOMETRICO, REQUERIDOS_BIOMETRICO)
        fila_h, indices_h = _localizar_encabezados(horarios, ENCABEZADOS_HORARIOS, REQUERIDOS_HORARIOS)
        indice = lambda indices, nombre: indices[clave(nombre)]

        indice_cedula_h = next(
            (
                indices_h[clave(alias)]
                for alias in (
                    "Cedula",
                    "Cédula",
                    "Numero de cedula",
                    "Número de cédula",
                    "Nro de cedula",
                )
                if clave(alias) in indices_h
            ),
            None,
        )
        indice_feriados = indices_h.get(clave("Feriados"))
        feriados = _leer_feriados(horarios, fila_h, indice_feriados, mes, anio)

        horarios_por_persona = defaultdict(lambda: defaultdict(dict))
        nombres_horario = {}
        filas_horario_persona = {}
        columna_entrada = indice(indices_h, "Hora de entrada")
        columna_salida = indice(indices_h, "Hora de salida")
        for numero, fila in enumerate(
            horarios.iter_rows(min_row=fila_h + 1), fila_h + 1
        ):
            nombre = fila[indice(indices_h, "Docente")].value
            dia = fila[indice(indices_h, "Dia")].value
            cedula = (
                _texto_cedula(fila[indice_cedula_h])
                if indice_cedula_h is not None
                else ""
            )
            persona = clave(nombre)
            dia_normalizado = _dia_semana(dia)
            if not persona and not cedula or not dia_normalizado:
                continue
            identidad = (persona, cedula)
            entrada = hora(fila[indice(indices_h, "Hora de entrada")].value)
            salida = hora(fila[columna_salida].value)
            horarios_por_persona[identidad][dia_normalizado].setdefault(
                (entrada, salida), numero
            )
            nombres_horario.setdefault(
                identidad, str(nombre).strip() if nombre else "(Nombre no identificado)"
            )
            filas_horario_persona.setdefault(identidad, numero)

        filas_biometricas = []
        periodos_detectados = set()
        bio_identidades_por_nombre = defaultdict(set)
        identidades_biometricas = set()
        for numero, fila, valor_nombre, valor_cedula in iterar_registros_biometricos(
            enumerate(biometrico.iter_rows(min_row=fila_b + 1), fila_b + 1),
            indice(indices_b, "3. Apellidos y nombres"),
            indice(indices_b, "4. Cedula"),
            _texto_cedula,
        ):
            valor_fecha = fila[indice(indices_b, "7. Fecha")].value
            valor_entrada = fila[indice(indices_b, "8. Marc/Ent")].value
            valor_salida = fila[indice(indices_b, "9. Marc/Sal")].value
            valor_observacion = fila[indices_b[clave("9. Observaciones")]].value if clave("9. Observaciones") in indices_b else None
            valor_justificacion = fila[indices_b[clave("10. Justificacion")]].value if clave("10. Justificacion") in indices_b else None
            if all(
                _vacio(valor)
                for valor in (
                    valor_fecha,
                    valor_nombre,
                    valor_cedula,
                    valor_entrada,
                    valor_salida,
                    valor_observacion,
                    valor_justificacion,
                )
            ):
                continue
            fecha_origen = fecha(valor_fecha)
            if fecha_origen is None:
                # Una fecha ilegible no invalida el resto del libro.
                continue
            periodos_detectados.add((fecha_origen.year, fecha_origen.month))
            nombre_texto = str(valor_nombre).strip() if valor_nombre else ""
            nombre_clave = clave(nombre_texto)
            cedula = _texto_cedula(valor_cedula)
            identidad_bio = ("cedula", cedula) if cedula else ("nombre", nombre_clave)
            if identidad_bio[1]:
                identidades_biometricas.add(identidad_bio)
                if nombre_clave:
                    bio_identidades_por_nombre[nombre_clave].add(identidad_bio)
            filas_biometricas.append(
                {
                    "fila": numero,
                    "fecha_origen": fecha_origen,
                    "nombre": nombre_texto,
                    "nombre_clave": nombre_clave,
                    "cedula": cedula,
                    "identidad": identidad_bio,
                    "entrada": valor_entrada,
                    "salida": valor_salida,
                    "observacion": str(valor_observacion).strip()
                    if valor_observacion
                    else "",
                    "justificacion": str(valor_justificacion).strip()
                    if valor_justificacion
                    else "",
                }
            )

        anio_origen = _seleccionar_anio_origen(
            mes, anio, periodos_detectados, anio_origen_confirmado
        )
        biomarcaciones = defaultdict(list)
        nombres_por_cedula = defaultdict(set)
        nombres_por_identidad = defaultdict(set)
        for fila in filas_biometricas:
            fecha_origen = fila["fecha_origen"]
            if (fecha_origen.year, fecha_origen.month) != (anio_origen, mes):
                continue
            fecha_objetivo = _fecha_objetivo(fecha_origen, anio)
            fila["fecha"] = fecha_objetivo
            if fila["cedula"] and fila["nombre"]:
                nombres_por_cedula[fila["cedula"]].add(fila["nombre"])
            if fila["nombre"]:
                nombres_por_identidad[fila["identidad"]].add(fila["nombre"])
            biomarcaciones[(fila["identidad"], fecha_objetivo)].append(fila)

        candidatos_por_horario = {
            (nombre, cedula): (
                {("cedula", cedula)} & identidades_biometricas
                if cedula
                else bio_identidades_por_nombre.get(nombre, set())
            )
            for nombre, cedula in horarios_por_persona
        }
        avisos_identidad = resolver_variantes(
            candidatos_por_horario, nombres_horario, nombres_por_cedula,
            equivalencias if equivalencias is not None else {},
            confirmar_coincidencia,
            seleccionar_coincidencia,
            nombres_por_identidad,
        )

        jornadas = []
        ancla_periodo = date(anio, mes, 1)
        for identidad_horario, dias in horarios_por_persona.items():
            _, cedula_horario = identidad_horario
            nombre = nombres_horario[identidad_horario]
            candidatos = candidatos_por_horario[identidad_horario]

            if len(candidatos) != 1:
                if not candidatos:
                    texto_revision = avisos_identidad.get(
                        identidad_horario,
                        "No se encontró una coincidencia para este docente en BIOMETRICO",
                    )
                else:
                    texto_revision = (
                        "La identidad no es inequívoca en BIOMETRICO; confirmar docente"
                    )
                jornadas.append(
                    Jornada(
                        cedula_horario,
                        nombre,
                        ancla_periodo,
                        None,
                        None,
                        None,
                        None,
                        texto_revision,
                        registro_biometrico=False,
                        revision_sin_fecha=True,
                        hoja_horarios=horarios.title,
                        fila_horario=filas_horario_persona.get(identidad_horario),
                    )
                )
                continue

            identidad_bio = next(iter(candidatos))
            cedula_salida = (
                cedula_horario
                or (identidad_bio[1] if identidad_bio[0] == "cedula" else "")
            )
            for dia_numero in range(1, calendar.monthrange(anio, mes)[1] + 1):
                fecha_dia = date(anio, mes, dia_numero)
                if fecha_dia in feriados:
                    continue
                dia_nombre = _dia_semana(fecha_dia.strftime("%A"))
                if dia_nombre not in dias:
                    continue
                horarios_dia = dias[dia_nombre]
                if len(horarios_dia) != 1:
                    jornadas.append(
                        Jornada(
                            cedula_salida,
                            nombre,
                            fecha_dia,
                            None,
                            None,
                            None,
                            None,
                            "Horario ambiguo para este día; revisar HORARIOS AE",
                            registro_biometrico=False,
                            hoja_horarios=horarios.title,
                            fila_horario=next(iter(horarios_dia.values())),
                            filas_horario=tuple(horarios_dia.values()),
                        )
                    )
                    continue
                (entrada_programada, salida_programada), fila_horario = next(
                    iter(horarios_dia.items())
                )
                if entrada_programada is None and salida_programada is None:
                    continue
                if entrada_programada is None:
                    jornadas.append(
                        Jornada(
                            cedula_salida,
                            nombre,
                            fecha_dia,
                            entrada_programada,
                            salida_programada,
                            None,
                            None,
                            "Horario incompleto; revisar HORARIOS AE",
                            registro_biometrico=False,
                            hoja_horarios=horarios.title,
                            fila_horario=fila_horario,
                            celda_entrada_horario=(f"{get_column_letter(columna_entrada + 1)}{fila_horario}" if entrada_programada is None else ""),
                            celda_salida_horario=(f"{get_column_letter(columna_salida + 1)}{fila_horario}" if salida_programada is None else ""),
                        )
                    )
                    continue

                obs = []
                if salida_programada is None:
                    celda = f"{get_column_letter(columna_salida + 1)}{fila_horario}"
                    obs.append(
                        f"Sin hora de salida programada válida en {horarios.title}!{celda}. "
                        "Revisa el horario. No se calculó salida anticipada ni horas extra."
                    )
                registros = biomarcaciones.get((identidad_bio, fecha_dia), [])
                if not registros:
                    jornadas.append(
                        Jornada(
                            cedula_salida,
                            nombre,
                            fecha_dia,
                            entrada_programada,
                            salida_programada,
                            None,
                            None,
                            "; ".join([*obs, "Sin registro en BIOMETRICO"]),
                            registro_biometrico=False,
                            hoja_biometrico=biometrico.title,
                            hoja_horarios=horarios.title,
                            fila_horario=fila_horario,
                            celda_entrada_horario=f"{get_column_letter(columna_entrada + 1)}{fila_horario}",
                            celda_salida_horario=f"{get_column_letter(columna_salida + 1)}{fila_horario}",
                        )
                    )
                    continue

                notas = sorted(
                    {
                        fila["observacion"]
                        for fila in registros
                        if fila["observacion"]
                    }
                )
                justificaciones = sorted(
                    {
                        fila["justificacion"]
                        for fila in registros
                        if fila["justificacion"]
                    }
                )
                duplicada = len(registros) > 1
                entrada_real = salida_real = None
                entrada_invalida = salida_invalida = False
                if duplicada:
                    obs.append(
                        f"Hay {len(registros)} filas biométricas para esta fecha; revisar"
                    )
                else:
                    registro = registros[0]
                    entrada_real = hora(registro["entrada"])
                    salida_real = hora(registro["salida"])
                    entrada_invalida = (
                        not _vacio(registro["entrada"]) and entrada_real is None
                    )
                    salida_invalida = (
                        not _vacio(registro["salida"]) and salida_real is None
                    )
                    if entrada_invalida:
                        obs.append("Timbre de entrada inválido; revisar")
                    if salida_invalida:
                        obs.append("Timbre de salida inválido; revisar")
                    if (
                        entrada_real is not None
                        and salida_real is not None
                        and salida_real < entrada_real
                    ):
                        salida_invalida = True
                        obs.append(
                            f"Entrada {entrada_real:%H:%M:%S} y salida {salida_real:%H:%M:%S} "
                            f"en {biometrico.title}, fila {registro['fila']}. "
                            "La salida figura antes de la entrada. Confirma su fecha real. "
                            "No se calculó salida anticipada ni horas extra."
                        )
                jornadas.append(
                    Jornada(
                        cedula_salida,
                        nombre,
                        fecha_dia,
                        entrada_programada,
                        salida_programada,
                        None if duplicada else entrada_real,
                        None if duplicada else salida_real,
                        "; ".join(obs),
                        entrada_invalida,
                        salida_invalida,
                        duplicada,
                        True,
                        " | ".join(notas),
                        " | ".join(justificaciones),
                        hoja_biometrico=biometrico.title,
                        filas_biometricas=tuple(registro["fila"] for registro in registros),
                        marcas_fuente=tuple(
                            f"fila {registro['fila']}: entrada {registro['entrada'] or '—'}, salida {registro['salida'] or '—'}"
                            for registro in registros
                        ),
                        hoja_horarios=horarios.title,
                        fila_horario=fila_horario,
                        celda_entrada_horario=f"{get_column_letter(columna_entrada + 1)}{fila_horario}",
                        celda_salida_horario=f"{get_column_letter(columna_salida + 1)}{fila_horario}",
                        entrada_original=(str(registros[0]["entrada"]) if len(registros) == 1 and not _vacio(registros[0]["entrada"]) else ""),
                        salida_original=(str(registros[0]["salida"]) if len(registros) == 1 and not _vacio(registros[0]["salida"]) else ""),
                    )
                )

        return sorted(
            jornadas,
            key=lambda jornada: (
                clave(jornada.nombre),
                jornada.fecha,
                jornada.cedula,
            ),
        )
    finally:
        libro.close()


def inspeccionar_libro(ruta):
    """Detecta hojas compatibles y periodos por hoja, abriendo el libro en lectura."""
    libro = load_workbook(ruta, read_only=True, data_only=True)
    try:
        compatibles = {"biometrico": {}, "horarios": {}, "dedicacion": {}}
        periodos_por_hoja = {}
        errores_periodo = {}
        fechas_invalidas = {}
        for hoja in libro.worksheets:
            fila_b, faltantes_b = _encabezados_disponibles(hoja, ENCABEZADOS_BIOMETRICO, REQUERIDOS_BIOMETRICO)
            compatibles["biometrico"][hoja.title] = {"fila": fila_b, "faltantes": faltantes_b}
            fila_h, faltantes_h = _encabezados_disponibles(hoja, ENCABEZADOS_HORARIOS, REQUERIDOS_HORARIOS)
            compatibles["horarios"][hoja.title] = {"fila": fila_h, "faltantes": faltantes_h}
            fila_d, faltantes_d = _encabezados_disponibles(
                hoja, ENCABEZADOS_DEDICACION,
                ("Apellidos y nombres", "Horas devengar"),
            )
            compatibles["dedicacion"][hoja.title] = {"fila": fila_d, "faltantes": faltantes_d}
            if fila_b is None:
                continue
            _, indices = _localizar_encabezados(hoja, ENCABEZADOS_BIOMETRICO, REQUERIDOS_BIOMETRICO)
            periodos = set()
            filas_fecha_invalida = []
            try:
                for numero, fila in enumerate(hoja.iter_rows(min_row=fila_b + 1, values_only=True), fila_b + 1):
                    if es_fila_total_horas(fila):
                        continue
                    relevantes = tuple(fila[indices[clave(nombre)]] for nombre in REQUERIDOS_BIOMETRICO)
                    if all(_vacio(valor) for valor in relevantes):
                        continue
                    fecha_biometrica = fecha(relevantes[2])
                    if fecha_biometrica is None:
                        filas_fecha_invalida.append(numero)
                        continue
                    periodos.add((fecha_biometrica.year, fecha_biometrica.month))
                periodos_por_hoja[hoja.title] = tuple(f"{mes:02d}/{anio}" for anio, mes in sorted(periodos))
            except ValueError as error:
                errores_periodo[hoja.title] = str(error)
            if filas_fecha_invalida:
                fechas_invalidas[hoja.title] = tuple(filas_fecha_invalida)
        return {
            "hojas": tuple(hoja.title for hoja in libro.worksheets),
            "compatibles": compatibles,
            "periodos_por_hoja": periodos_por_hoja,
            "errores_periodo": errores_periodo,
            "fechas_invalidas": fechas_invalidas,
        }
    finally:
        libro.close()


def inspeccionar_excel(ruta, hoja_biometrico="BIOMETRICO", hoja_horarios="HORARIOS AE",
                       hoja_dedicacion=None):
    """Valida las hojas elegidas y devuelve los periodos biometricos detectados."""
    inspeccion = inspeccionar_libro(ruta)
    roles = (("biometrico", hoja_biometrico), ("horarios", hoja_horarios))
    if hoja_dedicacion:
        roles += (("dedicacion", hoja_dedicacion),)
    for rol, nombre in roles:
        info = next((datos for titulo, datos in inspeccion["compatibles"][rol].items()
                     if clave(titulo) == clave(nombre)), None)
        if info is None:
            raise ValueError(f"No se encontro la pestana '{nombre}'.")
        if info["faltantes"]:
            raise ValueError(f"La pestana '{nombre}' no es compatible. Faltan columnas: " + ", ".join(info["faltantes"]))
    titulo = next((x for x in inspeccion["periodos_por_hoja"] if clave(x) == clave(hoja_biometrico)), None)
    if titulo is None:
        detalle = next((v for k, v in inspeccion["errores_periodo"].items() if clave(k) == clave(hoja_biometrico)), None)
        if detalle:
            raise ValueError(detalle)
        raise ValueError(f"No se detectaron fechas en '{hoja_biometrico}'.")
    return inspeccion["periodos_por_hoja"][titulo]
