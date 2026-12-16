"""Cálculo diario, semanal y mensual de cumplimiento docente."""
import calendar
from datetime import date, datetime, time, timedelta
import re

from openpyxl import load_workbook

from control_biometrico.dominio.nombres import clave
from control_biometrico.dominio.registros_biometricos import iterar_registros_biometricos
from control_biometrico.infraestructura.lector_excel import (
    ENCABEZADOS_DEDICACION, ENCABEZADOS_HORARIOS, ENCABEZADOS_PERMISOS,
    REQUERIDOS_HORARIOS, _dia_semana, _leer_feriados, _localizar_encabezados, _texto_cedula,
    fecha as _fecha, hora,
)

_DIAS = ("LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES", "SABADO", "DOMINGO")
_ALIAS_HOJAS = {
    "horarios": ("HORARIOS AE", "HORARIOS", "HORARIO AE"),
    "dedicacion": ("DEDICACION", "DEDICACIONES"),
    "biometrico": ("BIOMETRICO", "BIOMETRICO GENERAL", "MARCACIONES BIOMETRICAS"),
}


def _hoja_alias(libro, papel, preferida=None):
    permitidos = {clave(x) for x in _ALIAS_HOJAS[papel]}
    if preferida:
        exactas = [h for h in libro.worksheets if clave(h.title) == clave(preferida)]
        if len(exactas) == 1:
            return exactas[0]
        permitidos.add(clave(preferida))
    encontradas = [h for h in libro.worksheets if clave(h.title) in permitidos]
    if not encontradas and papel == "dedicacion":
        raise ValueError("No existe la pestaña DEDICACION; no se generó Cumplimiento de horas.")
    if len(encontradas) != 1:
        nombres = ", ".join(h.title for h in encontradas) or ", ".join(_ALIAS_HOJAS[papel])
        raise ValueError(f"No se encontró una pestaña única para {papel}: {nombres}.")
    return encontradas[0]


def _minutos(inicio, fin):
    if inicio is None or fin is None or fin <= inicio:
        return 0
    return int((datetime.combine(date.min, fin) - datetime.combine(date.min, inicio)).total_seconds() // 60)


def _unir_intervalos(intervalos):
    unidos = []
    for inicio, fin in sorted(intervalos):
        if unidos and inicio <= unidos[-1][1]:
            unidos[-1] = (unidos[-1][0], max(unidos[-1][1], fin))
        else:
            unidos.append((inicio, fin))
    return unidos


def _intervalos_biometricos(jornadas_dia):
    intervalos = []
    incompleta = False
    tipo_marcacion = ""
    for jornada in jornadas_dia:
        marcas = getattr(jornada, "marcas_fuente", ())
        if jornada.duplicada and marcas:
            marcas_sin_entrada = False
            marcas_sin_salida = False
            for marca in marcas:
                coincidencia = re.search(r": entrada (.*), salida (.*)$", str(marca))
                if not coincidencia:
                    incompleta = True
                    continue
                entrada = hora(coincidencia.group(1).strip())
                salida = hora(coincidencia.group(2).strip())
                if entrada is None or salida is None or salida <= entrada:
                    incompleta = True
                    if entrada is None and salida is not None:
                        marcas_sin_entrada = True
                    if salida is None and entrada is not None:
                        marcas_sin_salida = True
                else:
                    intervalos.append((entrada, salida))
            if marcas_sin_entrada:
                tipo_marcacion = "falta entrada"
            elif marcas_sin_salida:
                tipo_marcacion = "falta salida"
            if intervalos and incompleta:
                tipo_marcacion = "marcación incompleta"
            continue
        entrada, salida = jornada.entrada_real, jornada.salida_real
        if (jornada.registro_biometrico and entrada is not None and salida is not None
                and salida > entrada and not jornada.entrada_invalida and not jornada.salida_invalida):
            intervalos.append((entrada, salida))
        elif jornada.entrada_invalida or jornada.salida_invalida:
            incompleta = True
        elif jornada.registro_biometrico and entrada is None and salida is not None:
            incompleta = True
            tipo_marcacion = "falta entrada"
        elif jornada.registro_biometrico and salida is None and entrada is not None:
            incompleta = True
            tipo_marcacion = "falta salida"
        elif jornada.registro_biometrico and entrada is None and salida is None:
            incompleta = True
            tipo_marcacion = "sin marcaciones"
        elif not jornada.registro_biometrico:
            tipo_marcacion = "sin marcaciones"
        elif jornada.duplicada:
            incompleta = True
            tipo_marcacion = "marcación incompleta"

    unidos = _unir_intervalos(intervalos)
    if sum(_minutos(a, b) for a, b in intervalos) != sum(_minutos(a, b) for a, b in unidos):
        incompleta = True
    if not tipo_marcacion and incompleta:
        tipo_marcacion = "marcación incompleta"
    if not jornadas_dia:
        tipo_marcacion = "sin marcaciones"
    return tuple(unidos), incompleta, tipo_marcacion


def _excel(mins):
    return max(0, mins) / 1440


def _fmt(mins):
    return f"{max(0, mins) // 60:02d}:{max(0, mins) % 60:02d}"


def _fmt_dedicacion(mins):
    horas, minutos = divmod(max(0, mins), 60)
    return f"{horas} h" if not minutos else f"{horas}:{minutos:02d} h"


def _cedula(celda):
    valor = celda.value
    texto = _texto_cedula(valor)
    formato = getattr(celda, "number_format", "")
    if isinstance(valor, (int, float)) and not isinstance(valor, bool) and float(valor).is_integer():
        mascara = formato.split(";")[0]
        if re.fullmatch(r"0+", mascara):
            texto = texto.zfill(len(mascara))
    return texto


def _dedicaciones(libro, preferida=None):
    hoja = _hoja_alias(libro, "dedicacion", preferida)
    numero, indices = _localizar_encabezados(
        hoja, ENCABEZADOS_DEDICACION,
        ("Apellidos y nombres", "Horas devengar"),
    )
    col_id, col_nombre = clave("Identificacion"), clave("Apellidos y nombres")
    col_desc, col_horas = clave("Descripcion"), clave("Horas devengar")
    filas = []
    for fila in hoja.iter_rows(min_row=numero + 1):
        ident = _cedula(fila[indices[col_id]]) if col_id in indices else ""
        nombre = str(fila[indices[col_nombre]].value or "").strip()
        if not ident and not nombre:
            continue
        try:
            mins = round(float(fila[indices[col_horas]].value) * 60)
            if mins < 0:
                mins = None
        except (TypeError, ValueError):
            mins = None
        descripcion = str(fila[indices[col_desc]].value or "").strip() if col_desc in indices else ""
        filas.append({"id": ident, "nombre": clave(nombre), "descripcion": descripcion, "mins": mins})
    return filas


def _buscar_dedicacion(doc, dedicaciones, id_alternativo=""):
    ident = doc["id"] or id_alternativo
    if ident:
        por_id = [d for d in dedicaciones if d["id"] == ident]
        if por_id:
            return por_id
    por_nombre = [d for d in dedicaciones if d["nombre"] == clave(doc["nombre"])]
    return por_nombre


def _resolver_identificacion(doc, dedicaciones):
    """Resuelve IDs de DEDICACION sin inventar ceros ni cambiar otras fuentes."""
    ident = doc["id"]
    nombre = clave(doc["nombre"])
    por_nombre = [d for d in dedicaciones if d["nombre"] == nombre]
    ids_nombre = {d["id"] for d in por_nombre if d["id"]}

    if ident:
        exactas = [d for d in dedicaciones if d["id"] == ident]
        if exactas:
            ids_exactas = {d["id"] for d in exactas}
            nombres_exactos = {d["nombre"] for d in exactas}
            coincide_nombre = not nombre or nombre in nombres_exactos
            if len(ids_exactas) == 1 and coincide_nombre:
                return ident, ""
            return ident, "conflicto"

        equivalentes = []
        if ident.isdigit():
            equivalente_numero = ident.lstrip("0") or "0"
            for dedicacion in por_nombre:
                id_dedicacion = dedicacion["id"]
                if (id_dedicacion.isdigit()
                        and (id_dedicacion.lstrip("0") or "0") == equivalente_numero):
                    equivalentes.append(dedicacion)
        ids_equivalentes = {d["id"] for d in equivalentes}
        if len(ids_equivalentes) == 1:
            return next(iter(ids_equivalentes)), ""
        equivalentes_globales = [
            d for d in dedicaciones
            if d["id"].isdigit()
            and (d["id"].lstrip("0") or "0") == equivalente_numero
        ]
        if equivalentes_globales:
            return ident, "conflicto"
        if ids_nombre:
            return ident, "conflicto"
        return ident, ""

    if len(ids_nombre) == 1:
        return next(iter(ids_nombre)), ""
    if ids_nombre:
        return "", "conflicto"
    return "", ""


def _solape(a, b, c, d):
    inicio, fin = max(a, c), min(b, d)
    return _minutos(inicio, fin) if fin > inicio else 0


def _restar_intervalos(base, excluidos):
    """Devuelve los tramos de base que no están cubiertos por excluidos."""
    resultado = list(base)
    for c, d in excluidos:
        siguiente = []
        for a, b in resultado:
            if d <= a or c >= b:
                siguiente.append((a, b))
            else:
                if a < c:
                    siguiente.append((a, c))
                if d < b:
                    siguiente.append((d, b))
        resultado = siguiente
    return resultado


def _leer_permisos(libro, periodo, preferida=None):
    hoja = _hoja_alias(libro, "biometrico", preferida)
    fila_h, columnas = _localizar_encabezados(hoja, ENCABEZADOS_PERMISOS, ("7. Fecha",))
    col_id, col_nombre, col_fecha = clave("4. Cedula"), clave("3. Apellidos y nombres"), clave("7. Fecha")
    col_ccv, col_scv = clave("CCV"), clave("SCV")
    col_just, col_obs = clave("10. Justificacion"), clave("9. Observaciones")
    if not (col_id in columnas or col_nombre in columnas):
        raise ValueError(f"Falta identificación por cédula o nombre en {hoja.title}.")
    if not any(x in columnas for x in (col_ccv, col_scv, col_just)):
        return [], []
    mes, anio = map(int, periodo.split("/"))
    filas = []
    anios_origen = set()
    periodos_reales = set()
    for numero, fila, nombre_actual, cedula_actual in iterar_registros_biometricos(
        enumerate(hoja.iter_rows(min_row=fila_h + 1), fila_h + 1),
        columnas.get(col_nombre),
        columnas.get(col_id),
        _cedula,
    ):
        ident = _cedula(cedula_actual) if cedula_actual is not None else ""
        nombre = nombre_actual
        fecha = _fecha(fila[columnas[col_fecha]].value)
        fecha_original = fila[columnas[col_fecha]].value
        if not fecha and not ident and not nombre:
            continue
        valores = {
            k: fila[i].value for k, i in columnas.items()
            if k in (col_ccv, col_scv, col_just, col_obs)
        }
        valores = {
            {col_ccv: "ccv", col_scv: "scv", col_just: "justificacion", col_obs: "observaciones"}[k]: v
            for k, v in valores.items()
        }
        if fecha and fecha.month == mes:
            anios_origen.add(fecha.year)
            periodos_reales.add((fecha.month, fecha.year))
        filas.append({"id": ident, "nombre": clave(nombre), "fecha": fecha, "fecha_original": fecha_original, "valores": valores, "linea": numero})

    registros, advertencias = [], []
    periodos_cabecera = set()
    for fila_cabecera in hoja.iter_rows(min_row=1, max_row=max(1, fila_h - 1), values_only=True):
        texto_cabecera = " ".join(str(v) for v in fila_cabecera if v is not None)
        coincidencia = re.search(r"(?:PER[IÍ]ODO|PERIODO)\s*[:\-]?\s*(0?[1-9]|1[0-2])[/-](\d{4})", texto_cabecera, re.IGNORECASE)
        if coincidencia:
            periodos_cabecera.add((int(coincidencia.group(1)), int(coincidencia.group(2))))
    if periodos_cabecera and not (periodos_cabecera & periodos_reales) and (mes, anio) not in periodos_cabecera:
        for periodo_cabecera in periodos_cabecera:
            advertencias.append({"id": "", "nombre": "", "mensaje": f"Encabezado informativo del BIOMETRICO indica {periodo_cabecera[0]:02d}/{periodo_cabecera[1]}, pero las fechas reales no coinciden." , "global": True})
    for registro in filas:
        fecha = registro["fecha"]
        contenido = registro["valores"]
        if fecha is None and registro["fecha_original"] not in (None, "") and (registro["id"] or registro["nombre"]):
            advertencias.append({**registro, "mensaje": f"Fila {registro['linea']}: fecha biométrica inválida; revisar el registro."})
        ccv = contenido.get("ccv")
        scv = contenido.get("scv")
        justificacion = str(contenido.get("justificacion") or "")
        observacion = str(contenido.get("observaciones") or "")
        detalle = " ".join((justificacion, observacion))
        texto_total = clave(" ".join((detalle, str(ccv or ""), str(scv or ""))))
        intencion = any(x in texto_total for x in (
            "PERMISO", "LICENCIA", "CERTIFICADO", "MEDICO", "CITA MEDICA",
            "CCV", "SCV", "SUSPENSION INSTITUCIONAL", "TRABAJO VIRTUAL", "CLASE VIRTUAL",
        ))
        texto_detalle = clave(detalle)
        autorizado = (
            any(x in texto_detalle for x in ("AUTORIZADO", "APROBADO", "CONCEDIDO", "VALIDADO"))
            and not any(x in texto_detalle for x in ("NO AUTORIZADO", "NO APROBADO", "DENEGADO", "RECHAZADO"))
        )
        denegado_detalle = any(
            x in texto_detalle for x in ("NO AUTORIZADO", "NO APROBADO", "DENEGADO", "RECHAZADO")
        )
        tipo_texto = next((tipo for tipo, token in (
            ("CCV", "CCV"), ("SCV", "SCV"), ("certificado médico", "CERTIFICADO"),
            ("suspensión institucional", "SUSPENSION INSTITUCIONAL"), ("trabajo virtual", "TRABAJO VIRTUAL"),
        ) if token in texto_total), "permiso")
        fuente = []
        for tipo, valor in (("CCV", ccv), ("SCV", scv)):
            texto = str(valor or "").strip()
            if not texto:
                continue
            normalizado = clave(texto)
            if normalizado in {"NO", "0", "FALSE"} or any(
                x in normalizado for x in ("NO AUTORIZADO", "NO APROBADO", "DENEGADO", "RECHAZADO")
            ):
                continue
            if any(x in normalizado for x in ("PENDIENTE", "SOLICITADO", "EN TRAMITE", "POR APROBAR")):
                fuente.append({"tipo": tipo, "estado": "pendiente", "intervalos": (), "razon": "solicitud pendiente"})
                continue
            autorizado_tipo = not denegado_detalle and (
                autorizado or any(x in normalizado for x in ("AUTORIZADO", "APROBADO", "CONCEDIDO", "VALIDADO"))
            )
            if intencion and not fecha:
                advertencias.append({**registro, "mensaje": f"Fila {registro['linea']}: permiso individual con fecha ilegible; requiere validación."})
                continue
            if not autorizado_tipo:
                fuente.append({"tipo": tipo, "estado": "pendiente", "intervalos": (), "razon": "valor sin autorización explícita"})
                continue
            if any(x in texto_total for x in ("DIA COMPLETO", "JORNADA COMPLETA", "TODO EL DIA", "JORNADA ENTERA", "SUSPENSION INSTITUCIONAL")):
                fuente.append({"tipo": tipo, "estado": "completo", "intervalos": (), "razon": "permiso de jornada completa"})
                continue
            rangos = re.findall(r"(?<!\d)([01]?\d|2[0-3]):([0-5]\d)\s*(?:A|HASTA|[-–])\s*([01]?\d|2[0-3]):([0-5]\d)(?!\d)", str(detalle) + " " + texto, re.IGNORECASE)
            if rangos:
                intervalos = tuple((time(int(a), int(b)), time(int(c), int(d))) for a, b, c, d in rangos)
                fuente.append({"tipo": tipo, "estado": "parcial", "intervalos": intervalos, "razon": "intervalo autorizado"})
            else:
                fuente.append({"tipo": tipo, "estado": "pendiente", "intervalos": (), "razon": "autorización sin duración o intervalo verificable"})
        if intencion and not fuente:
            if not fecha:
                advertencias.append({**registro, "mensaje": f"Fila {registro['linea']}: {tipo_texto} con fecha ilegible; requiere validación."})
                continue
            if autorizado and any(x in texto_total for x in ("DIA COMPLETO", "JORNADA COMPLETA", "TODO EL DIA", "JORNADA ENTERA", "SUSPENSION INSTITUCIONAL")):
                fuente.append({"tipo": tipo_texto, "estado": "completo", "intervalos": (), "razon": "jornada completa autorizada"})
            elif autorizado:
                rangos = re.findall(r"(?<!\d)([01]?\d|2[0-3]):([0-5]\d)\s*(?:A|HASTA|[-–])\s*([01]?\d|2[0-3]):([0-5]\d)(?!\d)", detalle, re.IGNORECASE)
                if rangos:
                    intervalos = tuple((time(int(a), int(b)), time(int(c), int(d))) for a, b, c, d in rangos)
                    fuente.append({"tipo": tipo_texto, "estado": "parcial", "intervalos": intervalos, "razon": "intervalo autorizado"})
                else:
                    fuente.append({"tipo": tipo_texto, "estado": "pendiente", "intervalos": (), "razon": "duración no verificable"})
            else:
                fuente.append({"tipo": tipo_texto, "estado": "pendiente", "intervalos": (), "razon": "autorización no verificable"})
        if not fuente:
            continue
        if fecha and fecha.month == mes:
            if fecha.year != anio and len(anios_origen) == 1:
                try:
                    fecha = fecha.replace(year=anio)
                except ValueError:
                    fecha = None
        if fecha is None:
            advertencias.append({**registro, "mensaje": f"Fila {registro['linea']}: permiso individual sin fecha válida; requiere validación."})
        elif fecha.month == mes and fecha.year == anio:
            registros.append({**registro, "fecha": fecha, "permisos": fuente})
    return registros, advertencias


def calcular(ruta, periodo, jornadas, fechas_excluidas=(), salidas_excepcionales=None,
             hoja_horarios="HORARIOS AE", hoja_biometrico=None, hoja_dedicacion=None):
    """Calcula una sola fuente estructurada para las vistas diaria, semanal y mensual."""
    mes, anio = map(int, periodo.split("/"))
    inicio_mes, fin_mes = date(anio, mes, 1), date(anio, mes, calendar.monthrange(anio, mes)[1])
    exclusiones = set(fechas_excluidas)
    fechas_no_laborables = set(exclusiones)
    cortes = salidas_excepcionales or {}
    libro = load_workbook(ruta, read_only=True, data_only=True)
    try:
        hoja = _hoja_alias(libro, "horarios", hoja_horarios)
        fila_h, indices = _localizar_encabezados(hoja, ENCABEZADOS_HORARIOS, REQUERIDOS_HORARIOS)
        col_doc, col_id = clave("Docente"), clave("Cedula")
        col_dia, col_ent, col_sal = clave("Dia"), clave("Hora de entrada"), clave("Hora de salida")
        fechas_no_laborables.update(
            _leer_feriados(hoja, fila_h, indices.get(clave("Feriados")), mes, anio)
        )
        docs = {}
        for fila in hoja.iter_rows(min_row=fila_h + 1):
            nombre = str(fila[indices[col_doc]].value or "").strip()
            ident = _cedula(fila[indices[col_id]]) if col_id in indices else ""
            dia = _dia_semana(fila[indices[col_dia]].value)
            if not ident and not nombre:
                continue
            key = ("id", ident) if ident else ("nombre", clave(nombre))
            doc = docs.setdefault(key, {"id": ident, "nombre": nombre, "schedule": {}, "free_days": set(), "issues": []})
            if not doc["nombre"] and nombre:
                doc["nombre"] = nombre
            if dia not in _DIAS:
                doc["issues"].append("Horario incompleto o inválido en HORARIOS AE.")
                continue
            entrada_raw = fila[indices[col_ent]].value
            salida_raw = fila[indices[col_sal]].value
            entrada_vacia = entrada_raw is None or (isinstance(entrada_raw, str) and not entrada_raw.strip())
            salida_vacia = salida_raw is None or (isinstance(salida_raw, str) and not salida_raw.strip())
            ent, sal = hora(entrada_raw), hora(salida_raw)
            if entrada_vacia and salida_vacia:
                doc["free_days"].add(dia)
                continue
            if ent is None or sal is None or sal <= ent:
                doc["issues"].append(f"Horario incompleto o inválido en {dia}.")
                doc["schedule"].setdefault(dia, []).append(None)
            else:
                doc["schedule"].setdefault(dia, []).append((ent, sal))

        dedicaciones = _dedicaciones(libro, hoja_dedicacion)
        biometricas, advertencias_biometricas = _leer_permisos(libro, periodo, hoja_biometrico)
    finally:
        libro.close()

    # Un turno sin cédula se incorpora al único registro con cédula y nombre
    # normalizado coincidente; si hay varios candidatos se conserva separado.
    por_nombre = {}
    for key, doc in docs.items():
        por_nombre.setdefault(clave(doc["nombre"]), []).append((key, doc))
    for coincidencias in por_nombre.values():
        con_id = [(k, d) for k, d in coincidencias if d["id"]]
        sin_id = [(k, d) for k, d in coincidencias if not d["id"]]
        if len(con_id) == 1 and len(sin_id) == 1:
            key_id, destino = con_id[0]
            key_nombre, origen = sin_id[0]
            for dia, turnos in origen["schedule"].items():
                destino["schedule"].setdefault(dia, []).extend(turnos)
            destino["issues"].extend(origen["issues"])
            destino["free_days"].update(origen["free_days"])
            docs.pop(key_nombre, None)

    for doc in docs.values():
        resolucion, conflicto = _resolver_identificacion(doc, dedicaciones)
        if resolucion:
            doc["id"] = resolucion
        doc["id_conflicto"] = bool(conflicto)

    jornada_id, jornada_nombre = {}, {}
    for j in jornadas:
        if j.cedula:
            jornada_id.setdefault(j.cedula, []).append(j)
        if clave(j.nombre):
            jornada_nombre.setdefault(clave(j.nombre), []).append(j)

    permisos_por_doc = {id(doc): [] for doc in docs.values()}
    avisos_permiso_por_doc = {id(doc): [] for doc in docs.values()}
    for registro in advertencias_biometricas:
        if registro.get("global"):
            for doc_match in docs.values():
                avisos_permiso_por_doc[id(doc_match)].append(registro["mensaje"])
            continue
        coincidencias = [d for d in docs.values() if registro["id"] and d["id"] == registro["id"]]
        if not coincidencias and registro["nombre"]:
            coincidencias = [d for d in docs.values() if clave(d["nombre"]) == registro["nombre"]]
        if len(coincidencias) == 1:
            avisos_permiso_por_doc[id(coincidencias[0])].append(registro["mensaje"])
    for registro in biometricas:
        coincidencias = [d for d in docs.values() if registro["id"] and d["id"] == registro["id"]]
        if not coincidencias and registro["nombre"]:
            coincidencias = [d for d in docs.values() if clave(d["nombre"]) == registro["nombre"]]
        if len(coincidencias) == 1:
            permisos_por_doc[id(coincidencias[0])].append(registro)
        elif len(coincidencias) > 1:
            for doc_match in coincidencias:
                avisos_permiso_por_doc[id(doc_match)].append(
                    f"{registro['fecha']:%d/%m/%Y}: permiso individual con identidad ambigua; pendiente de validación."
                )

    # Las semanas se numeran de forma común para todas las personas: cada
    # período lunes-domingo que intersecta el mes recibe su ordinal mensual.
    lunes = inicio_mes - timedelta(days=inicio_mes.weekday())
    semanas_candidatas = []
    cursor = lunes
    while cursor <= fin_mes:
        ini, fin = max(cursor, inicio_mes), min(cursor + timedelta(days=6), fin_mes)
        if any(
            any(turno is not None for turno in doc["schedule"].get(_DIAS[(ini + timedelta(days=d)).weekday()], ()))
            for doc in docs.values()
            for d in range((fin - ini).days + 1)
        ):
            semanas_candidatas.append((ini, fin, cursor))
        cursor += timedelta(days=7)
    semanas = semanas_candidatas
    ordinal_semana = {lunes_sem: n for n, (_, _, lunes_sem) in enumerate(semanas, 1)}

    filas = []
    for doc in sorted(docs.values(), key=lambda d: (clave(d["nombre"]), d["id"])):
        candidatos = jornada_id.get(doc["id"], []) if doc["id"] else []
        if not candidatos:
            candidatos = jornada_nombre.get(clave(doc["nombre"]), [])
        ids_candidatos = {j.cedula for j in candidatos if j.cedula}
        id_alternativo = next(iter(ids_candidatos)) if len(ids_candidatos) == 1 else ""
        identificacion = doc["id"] or id_alternativo
        identidad_pendiente = bool(candidatos) and not any(not j.revision_sin_fecha for j in candidatos)
        jdia = {}
        for jornada in candidatos:
            if not jornada.revision_sin_fecha and inicio_mes <= jornada.fecha <= fin_mes:
                jdia.setdefault(jornada.fecha, []).append(jornada)
        dedic = _buscar_dedicacion(doc, dedicaciones, id_alternativo)
        horario_valido = (
            any(turno is not None for turnos in doc["schedule"].values() for turno in turnos)
        )
        issues = list(dict.fromkeys([*doc["issues"], *avisos_permiso_por_doc[id(doc)]]))
        ids_dedicacion = {d["id"] for d in dedic if d["id"]}
        if not identificacion and len(ids_dedicacion) == 1:
            identificacion = next(iter(ids_dedicacion))
        elif doc.get("id_conflicto") or (
            identificacion and ids_dedicacion and identificacion not in ids_dedicacion
        ):
            issues.append("Identificación en conflicto.")
        if not horario_valido:
            tiene_horario_parcial = any(
                turno is None for turnos in doc["schedule"].values() for turno in turnos
            )
            if doc["free_days"] and not doc["schedule"] and not tiene_horario_parcial:
                issues.append("No tiene horario asignado.")
            else:
                issues.append("Sin horario válido.")
        if identidad_pendiente:
            issues.append("Identificación pendiente.")
        permisos_fecha = {}
        for registro in permisos_por_doc[id(doc)]:
            permisos_fecha.setdefault(registro["fecha"], []).extend(registro["permisos"])
        if len(dedic) != 1:
            issues.append("Dedicación no identificada." if not dedic else "Dedicación ambigua.")
            hsemanales, descripcion = None, ""
        else:
            hsemanales, descripcion = dedic[0]["mins"], dedic[0]["descripcion"]
            if hsemanales is None:
                issues.append("Las horas de dedicación no son válidas; revisar DEDICACION.")

        diario = []
        for n in range(1, fin_mes.day + 1):
            fecha = date(anio, mes, n)
            turnos = doc["schedule"].get(_DIAS[fecha.weekday()], [])
            horario_ambiguo = any(t is None for t in turnos) or len(set(turnos)) > 1
            turnos = [x for x in turnos if x is not None]
            # Unir turnos solapados para que ningún minuto se contabilice dos veces.
            turnos.sort()
            unidos = []
            for ent, sal in turnos:
                if unidos and ent <= unidos[-1][1]:
                    unidos[-1] = (unidos[-1][0], max(unidos[-1][1], sal))
                else:
                    unidos.append((ent, sal))
            plan = sum(_minutos(a, b) for a, b in unidos)
            just = 0
            just_salida = 0
            just_permiso = 0
            ajustados = []
            motivo = ""
            if fecha in fechas_no_laborables and plan:
                just, motivo = plan, "Fecha excluida"
            else:
                corte = cortes.get(fecha)
                for ent, sal in unidos:
                    fin_ajustado = sal
                    if corte is not None and corte < sal:
                        fin_ajustado = max(ent, corte)
                        minutos_corte = _minutos(fin_ajustado, sal)
                        just += minutos_corte
                        just_salida += minutos_corte
                        motivo = f"Salida autorizada a las {corte:%H:%M}"
                    if fin_ajustado > ent:
                        ajustados.append((ent, fin_ajustado))
            permiso_hoy = permisos_fecha.get(fecha, [])
            permiso_pendiente = any(p["estado"] == "pendiente" for p in permiso_hoy)
            permiso_completo = any(p["estado"] == "completo" for p in permiso_hoy)
            intervalos_permiso = [intervalo for p in permiso_hoy if p["estado"] == "parcial" for intervalo in p["intervalos"]]
            if plan and fecha not in fechas_no_laborables and permiso_completo:
                just = plan
                just_permiso = max(0, just - just_salida)
                ajustados = []
                motivo = "Permiso individual completo"
            elif plan and fecha not in fechas_no_laborables and intervalos_permiso:
                permitidos = []
                for p_ini, p_fin in intervalos_permiso:
                    for a, b in ajustados:
                        ini, fin = max(a, p_ini), min(b, p_fin)
                        if fin > ini:
                            permitidos.append((ini, fin))
                permitidos.sort()
                union_permiso = []
                for a, b in permitidos:
                    if union_permiso and a <= union_permiso[-1][1]:
                        union_permiso[-1] = (union_permiso[-1][0], max(union_permiso[-1][1], b))
                    else:
                        union_permiso.append((a, b))
                just_permiso = sum(_minutos(a, b) for a, b in union_permiso)
                just += just_permiso
                restantes = []
                for a, b in ajustados:
                    tramos = [(a, b)]
                    for p_ini, p_fin in union_permiso:
                        nuevos = []
                        for x, y in tramos:
                            if p_fin <= x or p_ini >= y:
                                nuevos.append((x, y))
                            else:
                                if x < p_ini:
                                    nuevos.append((x, p_ini))
                                if p_fin < y:
                                    nuevos.append((p_fin, y))
                        tramos = nuevos
                    restantes.extend(tramos)
                ajustados = restantes
                motivo = "Permiso individual parcial"
            due = plan - just
            intervalos_justificados = _restar_intervalos(unidos, ajustados)
            jornadas_fecha = jdia.get(fecha, [])
            j = jornadas_fecha[0] if jornadas_fecha else None
            intervalos_marca, marcacion_defectuosa, tipo_marcacion = _intervalos_biometricos(jornadas_fecha)
            registered = recognized = additional = missing = pending = worked = 0
            registered = sum(_minutos(a, b) for a, b in intervalos_marca)
            estado = "sin horario"
            if plan:
                if fecha in fechas_no_laborables:
                    estado = "justificada"
                elif due == 0:
                    estado = "justificada"
                elif horario_ambiguo:
                    pending, estado = due, "pendiente"
                    issues.append(f"{fecha:%d/%m/%Y}: hay más de un horario asignado; revisar HORARIOS AE.")
                elif identidad_pendiente:
                    pending, estado = due, "pendiente"
                elif not jornadas_fecha or not any(item.registro_biometrico for item in jornadas_fecha):
                    estado = "pendiente" if permiso_pendiente else "sin marcaciones"
                elif marcacion_defectuosa and not intervalos_marca:
                    estado = "marcacion incompleta"
                elif not intervalos_marca:
                    estado = "sin marcaciones"
                else:
                    recognized = sum(
                        _solape(inicio, fin, a, b)
                        for inicio, fin in intervalos_marca
                        for a, b in ajustados
                    )
                    recognized = min(due, recognized)
                    additional = max(0, registered - recognized)
                    if fecha not in fechas_no_laborables and due > 0:
                        tiempo_justificado_registrado = sum(
                            _solape(inicio, fin, a, b)
                            for inicio, fin in intervalos_marca
                            for a, b in intervalos_justificados
                        )
                        worked = max(0, registered - tiempo_justificado_registrado)
                    if permiso_pendiente:
                        pending = max(0, due - worked)
                        estado = "pendiente" if pending else "cumple"
                    else:
                        estado = "registrada" if worked >= due else "faltante"
                if fecha not in fechas_no_laborables:
                    missing = max(0, due - worked)
                    if permiso_pendiente:
                        pending = max(pending, max(0, due - worked))
            diario.append({"fecha": fecha, "entrada_programada": unidos[0][0] if unidos else None,
                "salida_programada": unidos[-1][1] if unidos else None,
                "entrada_real": j.entrada_real if j and len(jornadas_fecha) == 1 else None,
                "salida_real": j.salida_real if j and len(jornadas_fecha) == 1 else None,
                "horario_ajustado": tuple(ajustados), "planificadas": plan, "justificadas": just,
                "por_cumplir": due, "registradas": registered, "reconocidas": recognized,
                "trabajadas_elegibles": worked,
                "adicionales": additional, "faltantes": missing, "pendientes": pending,
                "justificadas_salida": just_salida, "justificadas_permiso": just_permiso,
                "permiso_pendiente": permiso_pendiente and plan > 0 and fecha not in fechas_no_laborables,
                "marcacion_incompleta": bool(marcacion_defectuosa and due > 0
                                               and plan > 0 and fecha not in fechas_no_laborables),
                "tipo_marcacion": tipo_marcacion,
                "intervalos_validos_contabilizados": bool(intervalos_marca),
                "motivo_excepcion": motivo, "estado": estado})

        semanas_doc = []
        for ini, fin, lunes_sem in semanas:
            dias = [d for d in diario if ini <= d["fecha"] <= fin]
            total = {k: sum(d[k] for d in dias) for k in ("planificadas", "justificadas", "por_cumplir", "registradas", "reconocidas", "trabajadas_elegibles", "adicionales", "faltantes", "pendientes")}
            total["faltantes"] = max(0, total["por_cumplir"] - total["trabajadas_elegibles"])
            total["excedentes"] = max(0, total["trabajadas_elegibles"] - total["por_cumplir"])
            if total["planificadas"] == 0:
                estado = "sin horario"
            elif total["por_cumplir"] == 0 and total["justificadas"]:
                estado = "Jornada justificada"
            elif total["faltantes"]:
                estado = f"Faltan {_fmt(total['faltantes'])} h"
            elif total["pendientes"]:
                estado = "pendiente de validación"
            else:
                estado = "Cumple"
            parcial = ini == inicio_mes and inicio_mes.weekday() != 0 or fin == fin_mes and fin_mes.weekday() != 6
            rango = f"{ini:%d/%m}–{fin:%d/%m}"
            detalle = f"S{ordinal_semana[lunes_sem]} ({rango}): {_fmt(total['trabajadas_elegibles'])} de {_fmt(total['por_cumplir'])} h"
            if total["faltantes"]:
                detalle += f"; faltan {_fmt(total['faltantes'])} h"
            detalle += "."
            semanas_doc.append({"numero": ordinal_semana[lunes_sem], "inicio": ini, "fin": fin, **total, "estado": estado, "resumen": detalle, "parcial": parcial})

        sumas = {k: sum(d[k] for d in diario) for k in ("planificadas", "justificadas", "por_cumplir", "registradas", "reconocidas", "trabajadas_elegibles", "adicionales", "faltantes", "pendientes")}
        sumas["faltantes"] = sum(s["faltantes"] for s in semanas_doc)
        sumas["excedentes"] = sum(s["excedentes"] for s in semanas_doc)
        if (sumas["planificadas"] != sumas["justificadas"] + sumas["por_cumplir"]
                or sumas["faltantes"] != sum(s["faltantes"] for s in semanas_doc)
                or sumas["trabajadas_elegibles"] != sum(s["trabajadas_elegibles"] for s in semanas_doc)
                or sumas["justificadas"] != sum(s["justificadas"] for s in semanas_doc)):
            issues.append("Inconsistencia interna: los totales diarios no coinciden con la suma de componentes.")
        habitual = sum(_minutos(a, b) for turnos in doc["schedule"].values() for turno in turnos if turno for a, b in (turno,))
        tiene_turnos = any(turno is not None for turnos in doc["schedule"].values() for turno in turnos)
        if tiene_turnos and horario_valido and hsemanales is not None and habitual != hsemanales:
            issues.append(
                f"Horario asignado: {_fmt_dedicacion(habitual)}; dedicación: {_fmt_dedicacion(hsemanales)}."
            )
        obs = []
        permisos_observacion = []
        fechas_incompletas = []
        fechas_incompletas_parciales = []
        fechas_sin_marcaciones = []
        fechas_falta_entrada = []
        fechas_falta_salida = []
        for d in diario:
            fecha_dia = d["fecha"]
            if d["justificadas_salida"]:
                corte = cortes.get(fecha_dia)
                if corte is not None:
                    obs.append(f"{fecha_dia:%d/%m}: salida autorizada {corte:%H:%M} \u2014 {_fmt(d['justificadas_salida'])} h justificadas.")
            if d["motivo_excepcion"] == "Fecha excluida" and d["planificadas"]:
                obs.append(f"{fecha_dia:%d/%m}: fecha excluida.")
            tipo_marcacion = d["tipo_marcacion"]
            if d["planificadas"] and d["por_cumplir"] and fecha_dia not in fechas_no_laborables:
                if tipo_marcacion == "sin marcaciones":
                    fechas_sin_marcaciones.append(fecha_dia)
                elif tipo_marcacion == "falta entrada":
                    fechas_falta_entrada.append(fecha_dia)
                elif tipo_marcacion == "falta salida":
                    fechas_falta_salida.append(fecha_dia)
                elif d["marcacion_incompleta"]:
                    destino = fechas_incompletas_parciales if d["intervalos_validos_contabilizados"] else fechas_incompletas
                    destino.append(fecha_dia)
            if d["permiso_pendiente"] or d["justificadas_permiso"]:
                permisos_dia = permisos_fecha.get(fecha_dia, [])
                tipos = sorted({p["tipo"] for p in permisos_dia}) or ["permiso"]
                for tipo in tipos:
                    permisos_tipo = [p for p in permisos_dia if p["tipo"] == tipo]
                    pendiente_tipo = any(p["estado"] == "pendiente" for p in permisos_tipo)
                    confirmado_tipo = any(p["estado"] != "pendiente" for p in permisos_tipo)
                    if not pendiente_tipo and not confirmado_tipo:
                        continue
                    permisos_observacion.append({
                        "fecha": fecha_dia, "tipo": tipo,
                        "estado": "pendiente" if pendiente_tipo else "confirmado",
                        "minutos": 0 if pendiente_tipo else d["justificadas_permiso"],
                    })
        permisos_por_tipo_estado = {}
        for item in permisos_observacion:
            clave_grupo = (item["tipo"], item["estado"])
            permisos_por_tipo_estado.setdefault(clave_grupo, []).append(item)
        grupos_permiso = []
        for (tipo, estado), items in permisos_por_tipo_estado.items():
            for item in items:
                if (grupos_permiso and grupos_permiso[-1]["tipo"] == tipo
                        and grupos_permiso[-1]["estado"] == estado
                        and (item["fecha"] - grupos_permiso[-1]["fin"]).days == 1):
                    grupos_permiso[-1]["fin"] = item["fecha"]
                    grupos_permiso[-1]["minutos"] += item["minutos"]
                else:
                    grupos_permiso.append({"inicio": item["fecha"], "fin": item["fecha"],
                                           "tipo": tipo, "estado": estado,
                                           "minutos": item["minutos"]})
        grupos_permiso.sort(key=lambda grupo: (grupo["inicio"], grupo["tipo"], grupo["estado"]))
        for grupo in grupos_permiso:
            periodo_permiso = (grupo["inicio"].strftime("%d/%m") if grupo["inicio"] == grupo["fin"]
                               else f"{grupo['inicio']:%d}\u2013{grupo['fin']:%d/%m}")
            if grupo["estado"] == "pendiente":
                tipo_permiso = str(grupo["tipo"]).strip()
                tipo_permiso = "permiso" if clave(tipo_permiso) == clave("permiso") else tipo_permiso
                if clave(tipo_permiso) == clave("permiso"):
                    obs.append(f"{periodo_permiso}: permiso pendiente de validaci\u00f3n.")
                else:
                    obs.append(f"{periodo_permiso}: permiso {tipo_permiso} pendiente de validaci\u00f3n.")
            else:
                obs.append(f"{periodo_permiso}: permiso {grupo['tipo']} \u2014 {_fmt(grupo['minutos'])} h justificadas.")
        for fechas, etiqueta in (
            (fechas_sin_marcaciones, "sin marcaciones"),
            (fechas_falta_entrada, "falta entrada"),
            (fechas_falta_salida, "falta salida"),
        ):
            grupos_marcacion = []
            for fecha_marcacion in fechas:
                if grupos_marcacion and (fecha_marcacion - grupos_marcacion[-1]["fin"]).days == 1:
                    grupos_marcacion[-1]["fin"] = fecha_marcacion
                else:
                    grupos_marcacion.append({"inicio": fecha_marcacion, "fin": fecha_marcacion})
            for grupo in grupos_marcacion:
                rango = (grupo["inicio"].strftime("%d/%m") if grupo["inicio"] == grupo["fin"]
                         else f"{grupo['inicio']:%d}\u2013{grupo['fin']:%d/%m}")
                obs.append(f"{rango}: {etiqueta}; jornada no contabilizada.")
        for fechas, texto_unico, texto_grupo in (
            (fechas_incompletas, "jornada no contabilizada", "jornadas no contabilizadas"),
            (fechas_incompletas_parciales, "solo se contabilizan intervalos válidos",
             "solo se contabilizan intervalos válidos"),
        ):
            grupos_incompletos = []
            for fecha_incompleta in fechas:
                if grupos_incompletos and (fecha_incompleta - grupos_incompletos[-1]["fin"]).days == 1:
                    grupos_incompletos[-1]["fin"] = fecha_incompleta
                else:
                    grupos_incompletos.append({"inicio": fecha_incompleta, "fin": fecha_incompleta})
            for grupo in grupos_incompletos:
                rango = (grupo["inicio"].strftime("%d/%m") if grupo["inicio"] == grupo["fin"]
                         else f"{grupo['inicio']:%d}\u2013{grupo['fin']:%d/%m}")
                if grupo["inicio"] == grupo["fin"]:
                    obs.append(f"{rango}: marcación incompleta; {texto_unico}.")
                else:
                    obs.append(f"{rango}: marcaciones incompletas; {texto_grupo}.")
        if issues:
            obs.extend(issues)
        obs = list(dict.fromkeys(obs))
        if not obs:
            obs.append("Sin novedades.")
        con_novedades = [s["resumen"] for s in semanas_doc if s["faltantes"]]
        if con_novedades:
            resumen_semanal = "\n".join(con_novedades)
        elif not horario_valido:
            resumen_semanal = "No evaluable."
        else:
            resumen_semanal = "Cumple las horas semanales."
        revisar = bool(
            sumas["faltantes"] or issues or any(d["marcacion_incompleta"] for d in diario)
            or any(d["permiso_pendiente"] for d in diario)
        )
        if descripcion:
            horas_texto = f"{hsemanales // 60} h" if hsemanales is not None and hsemanales % 60 == 0 else f"{_fmt(hsemanales)} h" if hsemanales is not None else ""
            dedicacion_texto = f"{descripcion} – {horas_texto}" if horas_texto else descripcion
        else:
            dedicacion_texto = horas_texto if hsemanales is not None else "No identificada"
        filas.append({"identificacion": identificacion, "nombre": doc["nombre"], "descripcion": descripcion,
            "dedicacion": dedicacion_texto,
            "horas_semanales": _excel(hsemanales) if hsemanales is not None else None,
            "planificadas": _excel(sumas["planificadas"]) if horario_valido else None,
            "justificadas": _excel(sumas["justificadas"]) if horario_valido else None,
            "exigibles": _excel(sumas["por_cumplir"]) if horario_valido else None,
            "trabajadas": _excel(sumas["trabajadas_elegibles"]) if horario_valido else None,
            "faltantes": _excel(sumas["faltantes"]) if horario_valido else None,
            "cumplimiento_semanal": resumen_semanal,
            "observaciones": "\n".join(obs), "pendientes": _excel(sumas["pendientes"]),
            "registradas": _excel(sumas["registradas"]), "adicionales": _excel(sumas["adicionales"]),
            "revisar": revisar, "diario": diario, "semanas": semanas_doc})
    return filas
