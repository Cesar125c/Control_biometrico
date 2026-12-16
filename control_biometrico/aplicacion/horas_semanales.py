"""Flujo independiente para calcular duración biométrica por semana."""
from __future__ import annotations

import calendar
import re
import unicodedata
from collections import defaultdict
from datetime import date, datetime, time, timedelta
from pathlib import Path

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from control_biometrico.dominio.registros_biometricos import iterar_registros_biometricos


def normalizar(valor):
    texto = unicodedata.normalize("NFKD", str(valor or "")).encode("ascii", "ignore").decode().upper()
    return " ".join(re.findall(r"[A-Z0-9]+", texto))


def _id(valor):
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    digitos = re.sub(r"\D", "", str(valor))
    return digitos.lstrip("0") or ("0" if digitos else "")


def _id_celda(celda):
    return _id(getattr(celda, "value", celda))


def _buscar_encabezado(ws, requerido, aliases, max_filas=35):
    mejor_encontrados = {}
    for n, fila in enumerate(ws.iter_rows(min_row=1, max_row=min(max_filas, ws.max_row), values_only=True), 1):
        encontrados = {}
        for i, valor in enumerate(fila):
            k = normalizar(valor)
            for nombre, opciones in aliases.items():
                if k in opciones:
                    encontrados.setdefault(nombre, i)
        if len(encontrados) > len(mejor_encontrados):
            mejor_encontrados = encontrados
        if requerido <= encontrados.keys():
            return n, encontrados
    nombres = {
        "id": "Identificación",
        "nombre": "Nombre docente",
        "fecha": "Fecha",
        "entrada": "Entrada",
        "salida": "Salida",
        "devengar": "Horas devengar",
    }
    faltantes = [nombres.get(campo, campo) for campo in sorted(requerido - mejor_encontrados.keys())]
    raise ValueError(
        f"La hoja seleccionada «{ws.title}» no contiene los campos requeridos: "
        + ", ".join(faltantes)
    )


ALIAS = {
    "id": {"IDENTIFICACION", "IDENTIFICACION DOCENTE", "CEDULA", "CEDULA DE IDENTIDAD", "4 CEDULA"},
    "nombre": {"APELLIDOS Y NOMBRES", "NOMBRES Y APELLIDOS", "DOCENTE", "NOMBRE COMPLETO", "3 APELLIDOS Y NOMBRES"},
    "fecha": {"FECHA", "7 FECHA"},
    "entrada": {"ENTRADA", "HORA ENTRADA", "MARC ENT", "8 MARC ENT", "MARCACION ENTRADA"},
    "salida": {"SALIDA", "HORA SALIDA", "MARC SAL", "9 MARC SAL", "MARCACION SALIDA"},
    "horas": {"HORAS", "HORA", "DURACION"},
    "descripcion": {"DESCRIPCION", "DESCRIPCION DEDICACION"},
    "devengar": {"HORAS DEVENGAR", "HORAS A DEVENGAR"},
}

_ROLES_HOJAS = {
    "biometrico": {
        "requeridos": {"fecha", "entrada", "salida"},
        "nombre": "Registros biométricos",
        "alias": {
            "BIOMETRICO", "BIOMETRICO GENERAL", "REGISTRO BIOMETRICO",
            "REGISTROS BIOMETRICOS", "MARCACIONES BIOMETRICAS",
        },
    },
    "docentes": {
        "requeridos": {"id", "nombre"},
        "nombre": "Docentes a evaluar",
        "alias": {
            "DOCENTES", "DOCENTE", "DOCENTES A EVALUAR",
            "LISTADO DOCENTES", "PERSONAL DOCENTE",
        },
    },
    "devengar": {
        "requeridos": {"nombre", "devengar"},
        "nombre": "Horas semanales por devengar",
        "alias": {
            "DEVENGAR", "DEDICACION", "DEDICACIONES",
            "HORAS DEVENGAR", "HORAS POR DEVENGAR", "CARGA HORARIA",
        },
    },
}


def _inspeccionar_hojas(wb):
    hojas = list(wb.sheetnames)
    compatibles = {rol: [] for rol in _ROLES_HOJAS}
    errores = {rol: {} for rol in _ROLES_HOJAS}

    for titulo in hojas:
        ws = wb[titulo]
        for rol, especificacion in _ROLES_HOJAS.items():
            try:
                _buscar_encabezado(ws, especificacion["requeridos"], ALIAS)
            except ValueError as error:
                errores[rol][titulo] = str(error)
            else:
                compatibles[rol].append(titulo)

    sugerencias = {}
    for rol, especificacion in _ROLES_HOJAS.items():
        nombres = {
            titulo for titulo in hojas
            if normalizar(titulo) in {
                normalizar(alias) for alias in especificacion["alias"]
            }
        }
        candidatas_validas = compatibles[rol]
        if len(candidatas_validas) == 1:
            sugerencias[rol] = candidatas_validas[0]
        elif len(candidatas_validas) > 1:
            por_nombre = [titulo for titulo in candidatas_validas if titulo in nombres]
            sugerencias[rol] = por_nombre[0] if len(por_nombre) == 1 else ""
        else:
            sugerencias[rol] = next(iter(nombres)) if len(nombres) == 1 else ""

    asignadas = {}
    for rol, titulo in sugerencias.items():
        if titulo:
            asignadas.setdefault(titulo, []).append(rol)
    for roles in asignadas.values():
        if len(roles) > 1:
            for rol in roles:
                sugerencias[rol] = ""

    return {
        "hojas": hojas,
        "compatibles": compatibles,
        "errores": errores,
        "sugerencias": sugerencias,
    }


def inspeccionar_hojas(ruta):
    """Lista las hojas y ofrece sugerencias sin exigir nombres fijos."""
    wb = load_workbook(ruta, read_only=True, data_only=True)
    try:
        return _inspeccionar_hojas(wb)
    finally:
        wb.close()


def _fecha(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        from openpyxl.utils.datetime import from_excel
        v = from_excel(v)
        return v.date() if isinstance(v, datetime) else v
    if isinstance(v, str):
        for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%m/%d/%Y"):
            try:
                return datetime.strptime(v.strip(), fmt).date()
            except ValueError:
                pass
    return None


def _hora(v):
    if isinstance(v, datetime):
        # Excel may decode an out-of-range time serial as a datetime in 1900.
        # Do not silently keep only its clock component.
        if v.year <= 1900:
            return None
        return v.time().replace(tzinfo=None)
    if isinstance(v, time):
        return v.replace(tzinfo=None)
    if isinstance(v, timedelta):
        if v.total_seconds() < 0 or v.total_seconds() >= 86400:
            return None
        sec = int(v.total_seconds())
        return time(sec // 3600, sec % 3600 // 60, sec % 60)
    if isinstance(v, (int, float)) and 0 <= v < 1:
        sec = round(v * 86400)
        return time(sec // 3600, sec % 3600 // 60, sec % 60)
    if isinstance(v, str):
        for fmt in ("%H:%M:%S", "%H:%M"):
            try:
                return datetime.strptime(v.strip(), fmt).time()
            except ValueError:
                pass
    return None


def _leer_marcacion(celda, fecha_fila):
    """Return (clock time, diagnostic). Keep bad serials out of totals."""
    valor = celda.value
    if valor in (None, ""):
        return None, ""
    if isinstance(valor, datetime):
        if valor.year <= 1900:
            return None, "valor serial fuera del rango de hora"
        if valor.date() != fecha_fila:
            return None, "fecha completa distinta a la fecha del registro"
        return valor.time().replace(tzinfo=None), ""
    if isinstance(valor, timedelta):
        if valor.total_seconds() < 0 or valor.total_seconds() >= 86400:
            return None, "duración de Excel fuera del rango de hora"
        # A duration format is not proof that the value is a clock time.
        if "[h]" in celda.number_format.lower():
            return None, "duración de Excel en columna de marcación"
        sec = int(valor.total_seconds())
        return time(sec // 3600, sec % 3600 // 60, sec % 60), ""
    if isinstance(valor, time):
        return valor.replace(tzinfo=None), ""
    if isinstance(valor, (int, float)):
        if 0 <= valor < 1:
            sec = round(valor * 86400)
            sec %= 86400
            return time(sec // 3600, sec % 3600 // 60, sec % 60), ""
        return None, "valor serial fuera del rango de hora"
    hora = _hora(valor)
    return (hora, "") if hora is not None else (None, "formato de hora inválido")


def _minutos(v):
    if hasattr(v, "value"):
        v = v.value
    if isinstance(v, timedelta):
        return round(v.total_seconds() / 60)
    if isinstance(v, datetime):
        if v.year <= 1900:
            return round((v - datetime(1899, 12, 30)).total_seconds() / 60)
        return v.hour * 60 + v.minute + round(v.second / 60)
    if isinstance(v, time):
        return v.hour * 60 + v.minute + round(v.second / 60)
    if isinstance(v, (int, float)):
        return round(v * 1440)
    if isinstance(v, str):
        h = re.fullmatch(r"\s*(\d+):(\d{1,2})(?::(\d{1,2}))?\s*", v)
        if h:
            return int(h[1]) * 60 + int(h[2]) + round(int(h[3] or 0) / 60)
    return None


def _semanas(mes, anio):
    ultimo = calendar.monthrange(anio, mes)[1]
    inicio = date(anio, mes, 1)
    resultado = []
    while inicio.month == mes:
        fin = min(date(anio, mes, ultimo), inicio + timedelta(days=6 - inicio.weekday()))
        resultado.append((inicio, fin))
        inicio = fin + timedelta(days=1)
    return resultado


def resumen_cumplimiento(rangos, trabajadas, esperadas, identificacion_valida=True,
                         dedicacion_valida=True):
    if not identificacion_valida:
        return "No evaluable: identificación no inequívoca."
    if not dedicacion_valida:
        return "No evaluable: dedicación no encontrada."
    deficit = []
    for i, (real, esperado) in enumerate(zip(trabajadas, esperadas), 1):
        if esperado > real:
            inicio, fin = rangos[i - 1]
            deficit.append(
                f"Semana {i} ({inicio:%d/%m}–{fin:%d/%m}): Trabajó "
                f"{formato(real)} de {formato(esperado)} horas."
            )
    return "\n".join(deficit)


def analizar(ruta, periodo, fechas_no_laborables=(), hoja_biometrico=None,
             hoja_docentes=None, hoja_devengar=None):
    if not re.fullmatch(r"(?:0[1-9]|1[0-2])/\d{4}", periodo):
        raise ValueError("El período debe tener formato MM/AAAA.")
    mes, anio = map(int, periodo.split("/"))
    fechas_no_laborables = set(fechas_no_laborables)
    if any(not isinstance(d, date) or d.month != mes or d.year != anio for d in fechas_no_laborables):
        raise ValueError("Todas las fechas no laborables deben pertenecer al período seleccionado.")
    wb = load_workbook(ruta, read_only=True, data_only=True)
    try:
        seleccionadas = {
            "biometrico": hoja_biometrico,
            "docentes": hoja_docentes,
            "devengar": hoja_devengar,
        }
        sugerencias = _inspeccionar_hojas(wb)["sugerencias"]
        for rol, especificacion in _ROLES_HOJAS.items():
            if seleccionadas[rol] is None:
                seleccionadas[rol] = sugerencias[rol]
            if not seleccionadas[rol]:
                raise ValueError(
                    f"No se identificó automáticamente la hoja para "
                    f"«{especificacion['nombre']}»; selecciónala manualmente."
                )
            if seleccionadas[rol] not in wb.sheetnames:
                raise ValueError(
                    f"La hoja seleccionada «{seleccionadas[rol]}» para "
                    f"«{especificacion['nombre']}» no existe en el archivo."
                )
        usadas = {}
        for rol, titulo in seleccionadas.items():
            if titulo in usadas:
                anterior = _ROLES_HOJAS[usadas[titulo]]["nombre"]
                actual = _ROLES_HOJAS[rol]["nombre"]
                raise ValueError(
                    f"La hoja «{titulo}» no puede usarse para «{anterior}» y «{actual}»."
                )
            usadas[titulo] = rol
        ws_d = wb[seleccionadas["docentes"]]
        hd, cd = _buscar_encabezado(ws_d, {"id", "nombre"}, ALIAS)
        ws_v = wb[seleccionadas["devengar"]]
        hv, cv = _buscar_encabezado(ws_v, {"nombre", "devengar"}, ALIAS)
        ws_b = wb[seleccionadas["biometrico"]]
        hb, cb = _buscar_encabezado(ws_b, {"fecha", "entrada", "salida"}, ALIAS)
    except Exception:
        wb.close()
        raise

    docentes = []
    vistos = set()
    for fila in ws_d.iter_rows(min_row=hd + 1, values_only=True):
        ident, nombre = fila[cd["id"]], fila[cd["nombre"]]
        if not nombre or not normalizar(nombre):
            continue
        key = (_id(ident), normalizar(nombre))
        if key not in vistos:
            docentes.append({"id": str(ident).strip() if ident is not None else "", "nombre": str(nombre).strip(), "key": key})
            vistos.add(key)
    nombres_por_id = defaultdict(set)
    for docente in docentes:
        if docente["key"][0]:
            nombres_por_id[docente["key"][0]].add(docente["key"][1])
    dedicacion = defaultdict(list)
    for fila in ws_v.iter_rows(min_row=hv + 1, values_only=True):
        nombre = fila[cv["nombre"]]
        if nombre:
            valor = fila[cv["devengar"]]
            devengar = round(float(valor) * 60) if isinstance(valor, (int, float)) else _minutos(valor)
            dedicacion[normalizar(nombre)].append((fila[cv["descripcion"]] if "descripcion" in cv else "", devengar))

    registros, pendientes = [], defaultdict(list)
    for numero, fila_celdas, nombre_actual, cedula_actual in iterar_registros_biometricos(
        enumerate(ws_b.iter_rows(min_row=hb + 1), hb + 1),
        cb.get("nombre"),
        cb.get("id"),
        _id_celda,
    ):
        fila = tuple(c.value for c in fila_celdas)
        actual_id = _id_celda(cedula_actual)
        actual_nombre = str(nombre_actual).strip() if nombre_actual else ""
        fecha = _fecha(fila[cb["fecha"]])
        if not fecha:
            continue
        if fecha.month != mes or fecha.year != anio:
            if fecha.month == mes:
                pendientes[(actual_id, normalizar(actual_nombre))].append(f"Año de fecha inesperado en fila {numero}: {fecha:%d/%m/%Y}")
            continue
        entrada, error_entrada = _leer_marcacion(fila_celdas[cb["entrada"]], fecha)
        salida, error_salida = _leer_marcacion(fila_celdas[cb["salida"]], fecha)
        registros.append({"id": actual_id, "nombre": actual_nombre, "fecha": fecha, "entrada": entrada, "salida": salida,
                          "error_entrada": error_entrada, "error_salida": error_salida,
                          "presente_entrada": fila[cb["entrada"]] not in (None, ""),
                          "presente_salida": fila[cb["salida"]] not in (None, ""),
                          "horas": _minutos(fila_celdas[cb["horas"]]) if "horas" in cb else None, "fila": numero})
    wb.close()

    # ID first. Name fallback is allowed only when one unique normalized name exists.
    bio_ids = defaultdict(set); bio_names = defaultdict(set)
    for r in registros:
        if r["id"]: bio_ids[r["id"]].add(normalizar(r["nombre"]))
        if normalizar(r["nombre"]): bio_names[normalizar(r["nombre"])].add(r["id"])
    rangos = _semanas(mes, anio)
    salida_filas = []
    for d in docentes:
        ident, nombre, nk = d["key"][0], d["nombre"], normalizar(d["nombre"])
        obs = []
        identidad_inequivoca = bool(ident) and len(nombres_por_id.get(ident, ())) <= 1
        candidates = [r for r in registros if ident and r["id"] == ident]
        found = bool(candidates)
        if ident and len(nombres_por_id.get(ident, ())) > 1:
            candidates = []
            found = False
            identidad_inequivoca = False
            obs.append("Identificación ambigua en DOCENTES")
        elif ident and len(bio_ids.get(ident, ())) > 1:
            candidates = []
            found = False
            identidad_inequivoca = False
            obs.append("Identificación ambigua en biométrico")
        if not candidates:
            ids = bio_names.get(nombre and normalizar(nombre), set())
            if not obs and len(ids) == 1 and (not ident or not ids - {ident}):
                candidates = [r for r in registros if normalizar(r["nombre"]) == nk and r["id"] in ids]
                found = bool(candidates)
                identidad_inequivoca = bool(candidates)
            elif not obs and len(ids) > 1:
                obs.append("Identificación ambigua")
        if not found and not any("ambigua" in x.lower() for x in obs):
            obs.append("Docente no encontrado en biométrico")
        dev = list(dict.fromkeys(dedicacion.get(nk, [])))
        descripcion = dev[0][0] if len(dev) == 1 else ""
        dev_min = dev[0][1] if len(dev) == 1 else None
        if len(dev) != 1 or dev_min is None:
            obs.append("Dedicación no encontrada" if not dev else "Dedicación ambigua o inválida")
        minutos = [0] * len(rangos)
        intervals = defaultdict(list)
        vistos_reg = set()
        incompletas = []
        invalidas = []
        diferencias = []
        for r in candidates:
            key = (r["fecha"], r["entrada"], r["salida"])
            if key in vistos_reg:
                continue
            vistos_reg.add(key)
            if not r["presente_entrada"] and not r["presente_salida"]:
                continue
            if r["error_entrada"] or r["error_salida"]:
                fallas = []
                if r["error_entrada"]:
                    fallas.append("entrada: " + r["error_entrada"])
                if r["error_salida"]:
                    fallas.append("salida: " + r["error_salida"])
                detalle = ", ".join(fallas)
                invalidas.append((r["fecha"], detalle))
                continue
            if r["entrada"] is None or r["salida"] is None:
                incompletas.append(r["fecha"])
                continue
            start = datetime.combine(r["fecha"], r["entrada"])
            end = datetime.combine(r["fecha"], r["salida"])
            if end < start:
                obs.append(f"Intervalo inválido {r['fecha']:%d/%m/%Y}: salida anterior a entrada")
                continue
            sec_start = start.toordinal() * 86400 + start.hour * 3600 + start.minute * 60 + start.second
            sec_end = end.toordinal() * 86400 + end.hour * 3600 + end.minute * 60 + end.second
            if r["horas"] is not None and abs(r["horas"] - round((sec_end-sec_start)/60)) > 1:
                diferencias.append(r["fecha"])
            intervals[r["fecha"]].append((sec_start, sec_end))
        for dia, items in intervals.items():
            union = []
            for a, b in sorted(items):
                if union and a <= union[-1][1]: union[-1] = (union[-1][0], max(union[-1][1], b))
                else: union.append((a, b))
            mins = sum(b-a for a,b in union) // 60
            idx = next(i for i,(a,b) in enumerate(rangos) if a <= dia <= b)
            minutos[idx] += mins
        if incompletas: obs.append("Marcaciones incompletas: " + ", ".join(sorted({f"{f:%d/%m}" for f in incompletas})))
        if invalidas:
            detalle = ", ".join(sorted({f"{f:%d/%m} ({motivo})" for f,motivo in invalidas}))
            obs.append("Marcaciones inválidas: " + detalle)
        if not minutos or sum(minutos) == 0:
            if found and not incompletas and not invalidas:
                obs.append("Sin horas registradas")
        if diferencias: obs.append("Diferencia con HORAS: " + ", ".join(sorted({f"{f:%d/%m}" for f in diferencias})))
        for (bid, bname), msgs in pendientes.items():
            if (ident and bid == ident) or (not ident and bname == nombre): obs.extend(msgs)
        esperadas = []
        if identidad_inequivoca and dev_min is not None:
            for inicio, fin in rangos:
                exigibles = sum(
                    1 for offset in range((fin - inicio).days + 1)
                    if (dia := inicio + timedelta(days=offset)).weekday() < 5
                    and dia not in fechas_no_laborables
                )
                # Round each weekly result once, half up, using integer minutes.
                esperadas.append((dev_min * exigibles + 2) // 5)
        resumen = resumen_cumplimiento(
            rangos, minutos, esperadas, identidad_inequivoca, dev_min is not None
        )
        salida_filas.append({"id": d["id"], "nombre": nombre, "descripcion": descripcion or "", "devengar": dev_min,
                             "semanas": minutos, "total": sum(minutos), "observaciones": "; ".join(dict.fromkeys(obs)), "encontrado": found,
                             "incompleta": bool(incompletas), "dias_incompletos": len(set(incompletas)),
                             "dias_invalidos": len({f for f, _ in invalidas}),
                             "identidad_inequivoca": identidad_inequivoca,
                             "esperadas": esperadas, "resumen_cumplimiento": resumen})
    return {"periodo": periodo, "rangos": rangos, "docentes": salida_filas,
            "totales": [sum(d["semanas"][i] for d in salida_filas) for i in range(len(rangos))],
            "dias_no_laborables": tuple(sorted(fechas_no_laborables))}


def exportar(ruta, resultado):
    wb = Workbook(); ws = wb.active; ws.title = "Horas trabajadas semanales"
    encabezados = ["Identificación", "Apellidos y nombres", "Descripción", "Horas devengar"]
    encabezados += [f"Semana {i}: {a:%d/%m} al {b:%d/%m}" for i,(a,b) in enumerate(resultado["rangos"],1)]
    encabezados += ["Total horas trabajadas", "Resumen de cumplimiento semanal", "Observaciones de marcaciones"]
    ws.append(encabezados)
    for d in resultado["docentes"]:
        ws.append([d["id"], d["nombre"], d["descripcion"], d["devengar"] / 1440 if d["devengar"] is not None else None,
                   *[m/1440 for m in d["semanas"]], d["total"]/1440,
                   d.get("resumen_cumplimiento", ""), d["observaciones"]])
    total_row = ["", "TOTAL GENERAL", "", None, *[m/1440 for m in resultado["totales"]], sum(resultado["totales"])/1440, "", ""]
    ws.append(total_row)
    for c in ws[1]: c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="176B6B"); c.alignment=Alignment(wrap_text=True,vertical="center")
    for row in ws.iter_rows(min_row=2):
        for c in row: c.alignment=Alignment(vertical="top",wrap_text=True)
        for c in row[3:4+len(resultado["rangos"])+1]: c.number_format="[h]:mm"
    for row_number in range(2, ws.max_row + 1):
        summary = ws.cell(row_number, 6 + len(resultado["rangos"])).value or ""
        observations = ws.cell(row_number, 7 + len(resultado["rangos"])).value or ""
        lines = max(str(summary).count("\n") + 1 if summary else 1,
                    str(observations).count("\n") + 1 if observations else 1)
        ws.row_dimensions[row_number].height = max(30, min(400, 18 * lines))
    for cell in ws[ws.max_row]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="344054")
    for col in ws.columns:
        letter=col[0].column_letter
        default = 52 if col[0].value == "Resumen de cumplimiento semanal" else 42 if col[0].value == "Observaciones de marcaciones" else 14
        ws.column_dimensions[letter].width=min(default,max(14,max((len(str(c.value or "")) for c in col),default=10)+2))
    ws.freeze_panes="A2"; ws.auto_filter.ref=f"A1:{ws.cell(ws.max_row-1,ws.max_column).coordinate}"
    wb.save(ruta); return Path(ruta)


def metricas(resultado):
    ds=resultado["docentes"]; total=sum(resultado["totales"])
    return {"seleccionados":len(ds),"encontrados":sum(d["encontrado"] for d in ds),
            "con_horas":sum(d["total"]>0 for d in ds),"total":total,
            "promedio":round(total/len(ds)) if ds else 0,
            "incompletos":sum(d["incompleta"] for d in ds),
            "dias_incompletos":sum(d.get("dias_incompletos", 0) for d in ds),
            "invalidos":sum(d.get("dias_invalidos", 0) for d in ds),"semanas":list(zip(
                [f"{a:%d/%m}–{b:%d/%m}" for a,b in resultado["rangos"]],resultado["totales"])),
            "dedicaciones":dict((label,sum(1 for d in ds if d["descripcion"]==label)) for label in {d["descripcion"] or "Sin dedicación" for d in ds}),
            "top":sorted(((d["nombre"],d["total"]) for d in ds),key=lambda x:(-x[1],x[0]))[:5],
            "novedades":[d["observaciones"] for d in ds if d["observaciones"]]}


def formato(minutos):
    return f"{minutos // 60}:{minutos % 60:02d}"
