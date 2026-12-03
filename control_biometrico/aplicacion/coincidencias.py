from collections import Counter

from control_biometrico.dominio.nombres import clave, nombre_para_confirmacion


def _un_cambio(palabra, otra):
    if abs(len(palabra) - len(otra)) > 1:
        return False
    if len(palabra) == len(otra):
        return sum(a != b for a, b in zip(palabra, otra)) == 1
    corta, larga = sorted((palabra, otra), key=len)
    return any(larga[:i] + larga[i + 1:] == corta for i in range(len(larga)))


def _variante(nombre, otro):
    palabras = nombre.split()
    otras = clave(otro).split()
    if len(palabras) < 2 or len(palabras) != len(otras):
        return False
    restantes = Counter(palabras)
    restantes.subtract(otras)
    faltan = []
    sobran = []
    for palabra, cantidad in restantes.items():
        if cantidad < 0:
            faltan.extend([palabra] * -cantidad)
        elif cantidad > 0:
            sobran.extend([palabra] * cantidad)
    if not faltan and not sobran:
        return True
    return len(faltan) == len(sobran) == 1 and _un_cambio(faltan[0], sobran[0])


def resolver_variantes(
    candidatos, nombres_horario, nombres_por_cedula, equivalencias, confirmar=None,
    seleccionar=None, nombres_por_identidad=None,
):
    if seleccionar is not None:
        return _resolver_selecciones(
            candidatos, nombres_horario, nombres_por_cedula, equivalencias,
            seleccionar, nombres_por_identidad or {},
        )

    avisos = {}
    pendientes = [
        identidad for identidad, opciones in candidatos.items()
        if not opciones and identidad[0] and not identidad[1]
    ]
    reservadas = {
        valor for opciones in candidatos.values()
        for tipo, valor in opciones if tipo == "cedula"
    }
    guardadas = Counter(
        equivalencias[nombre] for nombre, _ in pendientes if nombre in equivalencias
    )
    sugerencias = {}
    for identidad in pendientes:
        nombre, _ = identidad
        if nombre in equivalencias:
            cedula = equivalencias[nombre]
            if cedula in nombres_por_cedula and cedula not in reservadas and guardadas[cedula] == 1:
                candidatos[identidad] = {("cedula", cedula)}
                reservadas.add(cedula)
            else:
                avisos[identidad] = (
                    "Revisa la equivalencia guardada: su cédula no está disponible "
                    "para este docente en el período o coincide con otro horario."
                )
            continue
        sugerencias[identidad] = {
            cedula: sorted(variantes)[0]
            for cedula, nombres in nombres_por_cedula.items()
            if (variantes := [otro for otro in nombres if _variante(nombre, otro)])
        }

    solicitudes = Counter(
        cedula for opciones in sugerencias.values() for cedula in opciones
    )
    for identidad, opciones in sugerencias.items():
        if not opciones:
            continue
        if len(opciones) == 1:
            cedula, nombre_bio = next(iter(opciones.items()))
            if solicitudes[cedula] == 1 and cedula not in reservadas:
                if confirmar is not None and confirmar(nombres_horario[identidad], nombre_bio, cedula):
                    equivalencias[identidad[0]] = cedula
                    candidatos[identidad] = {("cedula", cedula)}
                    reservadas.add(cedula)
                    continue
                avisos[identidad] = f"Coincidencia sin confirmar en BIOMETRICO: {nombre_bio}"
                continue
        nombres = ", ".join(sorted(set(opciones.values())))
        avisos[identidad] = f"Coincidencia ambigua en BIOMETRICO. Candidatos: {nombres}"
    return avisos


def _resolver_selecciones(
    candidatos, nombres_horario, nombres_por_cedula, equivalencias,
    seleccionar, nombres_por_identidad,
):
    avisos = {}
    horarios_pendientes = [
        identidad for identidad, opciones in candidatos.items()
        if len(opciones) != 1 or not _nombre_coincide_claro(
            nombres_horario[identidad], next(iter(opciones)), nombres_por_identidad
        )
    ]
    reservadas = set()
    pendientes = set(horarios_pendientes)
    for identidad, opciones in candidatos.items():
        if len(opciones) == 1 and identidad not in pendientes:
            reservadas.add(next(iter(opciones)))

    for identidad in horarios_pendientes:
        if len(candidatos[identidad]) == 1:
            continue
        nombre = nombres_horario[identidad]
        nombre_clave = clave(nombre)
        opciones = {}
        for candidato, nombres in nombres_por_identidad.items():
            coincidencias = [
                biometrico for biometrico in nombres
                if _variante(nombre_clave, biometrico)
            ]
            if coincidencias:
                opciones[candidato] = sorted(coincidencias, key=clave)[0]
        for candidato in candidatos[identidad]:
            nombres = nombres_por_identidad.get(candidato, ())
            if nombres:
                opciones[candidato] = sorted(nombres, key=clave)[0]
        opciones_disponibles = {
            candidato: nombre_bio
            for candidato, nombre_bio in opciones.items()
            if candidato not in reservadas
        }
        if not opciones_disponibles:
            if opciones or candidatos[identidad]:
                avisos[identidad] = (
                    "Hay posibles coincidencias, pero sus identidades ya están "
                    "asignadas a otro horario. No se relacionaron automáticamente."
                )
                candidatos[identidad] = set()
            continue

        alternativas = tuple(
            {
                "identidad": candidato,
                "nombre": nombre_bio,
                "cedula": candidato[1] if candidato[0] == "cedula" else "",
            }
            for candidato, nombre_bio in sorted(
                opciones_disponibles.items(),
                key=lambda item: (clave(item[1]), item[0][1]),
            )
        )
        elegida = seleccionar(nombres_horario[identidad], alternativas)
        identidad_elegida = (
            elegida.get("identidad") if isinstance(elegida, dict) else elegida
        )
        ids_disponibles = {opcion["identidad"] for opcion in alternativas}
        if identidad_elegida in ids_disponibles:
            candidatos[identidad] = {identidad_elegida}
            reservadas.add(identidad_elegida)
        else:
            candidatos[identidad] = set()
            nombres_opciones = ", ".join(opcion["nombre"] for opcion in alternativas)
            avisos[identidad] = (
                "Coincidencia sin confirmar en BIOMETRICO: "
                f"{nombres_opciones}. No se relacionaron estos registros."
            )
    return avisos


def _nombre_coincide_claro(nombre_horario, identidad_biometrica, nombres_por_identidad):
    nombres = nombres_por_identidad.get(identidad_biometrica, ())
    if not nombres:
        return True
    nombre_normalizado = nombre_para_confirmacion(nombre_horario)
    return all(
        nombre_para_confirmacion(nombre_biometrico) == nombre_normalizado
        for nombre_biometrico in nombres
    )
