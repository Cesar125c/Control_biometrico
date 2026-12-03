from dataclasses import dataclass
from datetime import date, time


@dataclass
class Jornada:
    cedula: str
    nombre: str
    fecha: date
    entrada_programada: time | None
    salida_programada: time | None
    entrada_real: time | None
    salida_real: time | None
    observacion: str = ""
    entrada_invalida: bool = False
    salida_invalida: bool = False
    duplicada: bool = False
    registro_biometrico: bool = True
    observacion_biometrica: str = ""
    justificacion_biometrica: str = ""
    revision_sin_fecha: bool = False
    hoja_biometrico: str = ""
    filas_biometricas: tuple = ()
    hoja_horarios: str = ""
    fila_horario: int | None = None
    filas_horario: tuple = ()
    celda_entrada_horario: str = ""
    celda_salida_horario: str = ""
    entrada_original: str = ""
    salida_original: str = ""
    marcas_fuente: tuple = ()
