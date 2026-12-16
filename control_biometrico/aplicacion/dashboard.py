from collections import defaultdict


def identidad_docente(jornada):
    if jornada.cedula:
        return ("cedula", str(jornada.cedula))
    nombre = " ".join(str(jornada.nombre or "").split()).upper()
    return ("nombre", nombre)


def minutos_acumulados(filas, campo="total_minutos"):
    return sum(max(0, int(fila.get(campo, 0) or 0)) for fila in filas)


def formato_duracion(minutos):
    minutos = max(0, int(round(minutos or 0)))
    horas, resto = divmod(minutos, 60)
    return f"{horas:02d}:{resto:02d}"


def porcentaje(cantidad, total):
    if not total:
        return 0.0
    return cantidad * 100.0 / total


def minutos_cumplimiento(valor):
    if valor is None:
        return None
    numero = float(valor)
    if 0 <= numero < 10:
        return int(round(numero * 1440))
    return int(round(numero))


def cargar_horaria(valor):
    minutos = minutos_cumplimiento(valor)
    if minutos is None:
        return None
    return minutos / 60


def _conteo_incidencias_marcaciones(filas):
    categorias = {
        "Sin entrada": 0,
        "Sin salida": 0,
        "Sin entrada ni salida": 0,
    }
    pendientes = 0
    for fila in filas:
        for detalle in fila.get("detalle_timbres_faltantes", []):
            texto = str(detalle)
            if "Sin entrada ni salida" in texto:
                categorias["Sin entrada ni salida"] += 1
            elif "Sin entrada" in texto:
                categorias["Sin entrada"] += 1
            elif "Sin salida" in texto:
                categorias["Sin salida"] += 1
        if fila.get("casos_revision"):
            pendientes += 1
    if pendientes:
        categorias["Pendientes de revisión"] = pendientes
    return categorias


def calcular_metricas_dashboard(jornadas, resultado, cumplimiento=None,
                                fechas_excluidas=frozenset(), cierres=None,
                                periodo=None):
    cierres = cierres or {}
    docentes = set()
    for jornada in jornadas:
        if getattr(jornada, "revision_sin_fecha", False):
            continue
        if jornada.fecha in fechas_excluidas:
            continue
        docentes.add(identidad_docente(jornada))

    marcaciones = resultado.get("Marcaciones", [])
    atrasos = resultado.get("Atrasos", [])
    salidas = resultado.get("Salidas anticipadas", [])
    extra = resultado.get("Horas extra", [])

    marcacion_incidencia_docentes = len(marcaciones)
    dias_timbres = sum(
        max(0, int(fila.get("dias_con_timbres_faltantes", 0) or 0))
        for fila in marcaciones
    )

    incidencias_atrasos = sum(
        len(fila.get("observaciones", [])) for fila in atrasos
    )
    incidencias_salidas = sum(
        len(fila.get("observaciones", [])) for fila in salidas
    )
    registros_extra = sum(len(fila.get("observaciones", [])) for fila in extra)

    cumplimiento_filas = cumplimiento or []
    estados_cumplimiento = {
        "Sin novedades": 0,
        "Con horas faltantes": 0,
        "Otras novedades sin déficit": 0,
        "No evaluables": 0,
    }
    carga_horaria = defaultdict(int)
    faltantes_semanales = defaultdict(int)
    faltantes_docente = []
    total_justificadas = 0
    total_por_cumplir = 0
    total_trabajadas = 0
    total_faltantes = 0

    if cumplimiento_filas:
        for fila in cumplimiento_filas:
            faltantes = minutos_cumplimiento(fila.get("faltantes"))
            exigibles = minutos_cumplimiento(fila.get("exigibles"))
            trabajadas = minutos_cumplimiento(fila.get("trabajadas"))
            justificadas = minutos_cumplimiento(fila.get("justificadas"))
            carga = cargar_horaria(fila.get("horas_semanales"))

            if faltantes is None or exigibles is None:
                estados_cumplimiento["No evaluables"] += 1
            elif faltantes > 0:
                estados_cumplimiento["Con horas faltantes"] += 1
            elif fila.get("revisar"):
                estados_cumplimiento["Otras novedades sin déficit"] += 1
            else:
                estados_cumplimiento["Sin novedades"] += 1

            if carga is not None:
                carga_horaria[carga] += 1
            else:
                carga_horaria["No evaluable"] += 1

            total_justificadas += justificadas or 0
            total_por_cumplir += exigibles or 0
            total_trabajadas += trabajadas or 0
            total_faltantes += faltantes or 0

            faltantes_docente.append((str(fila.get("nombre") or "Sin nombre"), faltantes or 0))
            for semana in fila.get("semanas", []):
                clave = (
                    str(semana.get("inicio")),
                    str(semana.get("fin")),
                    int(semana.get("numero", 0) or 0),
                )
                faltantes_semanales[clave] += max(
                    0, int(semana.get("faltantes", 0) or 0)
                )
    else:
        if docentes:
            estados_cumplimiento["No evaluables"] = len(docentes)

    total_docentes = (
        len(cumplimiento_filas)
        if cumplimiento_filas
        else len(docentes)
    )

    marcacion_docentes_sin_incidencias = max(
        0, total_docentes - marcacion_incidencia_docentes
    )
    atrasos_docentes = len(atrasos)
    salidas_docentes = len(salidas)
    extra_docentes = len(extra)

    return {
        "periodo": periodo or "—",
        "fechas_excluidas": tuple(sorted(fechas_excluidas)),
        "salidas_excepcionales": tuple(sorted(cierres.items())),
        "total_docentes": total_docentes,
        "dias_timbres_faltantes": dias_timbres,
        "minutos_atraso": minutos_acumulados(atrasos),
        "minutos_salidas": minutos_acumulados(salidas),
        "minutos_extra": minutos_acumulados(extra),
        "horas_faltantes": total_faltantes,
        "marcaciones": {
            "con_incidencias": marcacion_incidencia_docentes,
            "sin_incidencias": marcacion_docentes_sin_incidencias,
            "dias_faltantes": dias_timbres,
            "incidencias": _conteo_incidencias_marcaciones(marcaciones),
        },
        "atrasos": {
            "con": atrasos_docentes,
            "sin": max(0, total_docentes - atrasos_docentes),
            "total": minutos_acumulados(atrasos),
            "incidencias": incidencias_atrasos,
            "top": sorted(
                (
                    (str(fila.get("nombre") or "Sin nombre"),
                     int(fila.get("total_minutos", 0) or 0))
                    for fila in atrasos
                ),
                key=lambda item: (-item[1], item[0]),
            )[:5],
        },
        "salidas": {
            "con": salidas_docentes,
            "sin": max(0, total_docentes - salidas_docentes),
            "total": minutos_acumulados(salidas),
            "incidencias": incidencias_salidas,
            "top": sorted(
                (
                    (str(fila.get("nombre") or "Sin nombre"),
                     int(fila.get("total_minutos", 0) or 0))
                    for fila in salidas
                ),
                key=lambda item: (-item[1], item[0]),
            )[:5],
        },
        "extra": {
            "con": extra_docentes,
            "sin": max(0, total_docentes - extra_docentes),
            "total": minutos_acumulados(extra),
            "registros": registros_extra,
            "top": sorted(
                (
                    (str(fila.get("nombre") or "Sin nombre"),
                     int(fila.get("total_minutos", 0) or 0))
                    for fila in extra
                ),
                key=lambda item: (-item[1], item[0]),
            )[:5],
        },
        "cumplimiento": {
            "estados": estados_cumplimiento,
            "cargas": dict(carga_horaria),
            "justificadas": total_justificadas,
            "por_cumplir": total_por_cumplir,
            "trabajadas": total_trabajadas,
            "faltantes": total_faltantes,
            "semanales": [
                (clave[2], clave[0], clave[1], valor)
                for clave, valor in sorted(
                    faltantes_semanales.items(),
                    key=lambda item: (item[0][0], item[0][2]),
                )
            ],
            "top": sorted(
                faltantes_docente,
                key=lambda item: (-item[1], item[0]),
            )[:5],
            "disponible": bool(cumplimiento_filas),
        },
    }
