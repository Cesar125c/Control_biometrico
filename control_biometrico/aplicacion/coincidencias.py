from collections import Counter

from control_biometrico.dominio.nombres import clave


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
    if sorted(palabras) == sorted(otras):
        return True
    distintas = [(a, b) for a, b in zip(palabras, otras) if a != b]
    return len(distintas) == 1 and _un_cambio(*distintas[0])


def resolver_variantes(
    candidatos, nombres_horario, nombres_por_cedula, equivalencias, confirmar=None
):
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
