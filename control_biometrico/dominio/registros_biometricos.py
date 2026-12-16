from control_biometrico.dominio.nombres import clave


def _valor(celda):
    return getattr(celda, "value", celda)


def _vacio(valor):
    return valor is None or (isinstance(valor, str) and not valor.strip())


def es_fila_total_horas(fila):
    marcador = "TOTAL HORAS MES"
    return any(marcador in clave(_valor(celda)) for celda in fila)


def iterar_registros_biometricos(filas, indice_nombre, indice_cedula, normalizar_cedula):
    nombre_actual = ""
    nombre_clave_actual = ""
    cedula_actual = None
    cedula_clave_actual = ""

    for numero, fila in filas:
        if es_fila_total_horas(fila):
            nombre_actual = ""
            nombre_clave_actual = ""
            cedula_actual = None
            cedula_clave_actual = ""
            continue

        nombre = _valor(fila[indice_nombre]) if indice_nombre is not None else None
        cedula = fila[indice_cedula] if indice_cedula is not None else None
        nombre_nuevo = not _vacio(nombre)
        cedula_nueva = not _vacio(_valor(cedula))
        nombre_clave = clave(nombre) if nombre_nuevo else ""
        cedula_clave = normalizar_cedula(cedula) if cedula_nueva else ""

        if nombre_nuevo and cedula_nueva:
            if (
                nombre_clave_actual
                and cedula_clave_actual
                and nombre_clave != nombre_clave_actual
                and cedula_clave != cedula_clave_actual
            ):
                nombre_actual = ""
                nombre_clave_actual = ""
                cedula_actual = None
                cedula_clave_actual = ""
        elif nombre_nuevo and nombre_clave_actual and nombre_clave != nombre_clave_actual:
            cedula_actual = None
            cedula_clave_actual = ""
        elif cedula_nueva and cedula_clave_actual and cedula_clave != cedula_clave_actual:
            nombre_actual = ""
            nombre_clave_actual = ""

        if nombre_nuevo:
            nombre_actual = str(nombre).strip()
            nombre_clave_actual = nombre_clave
        if cedula_nueva:
            cedula_actual = cedula
            cedula_clave_actual = cedula_clave

        yield numero, fila, nombre_actual, cedula_actual
