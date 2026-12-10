from datetime import datetime


def analizar(jornada, estado_jornada=None):
    if estado_jornada is not None and estado_jornada.estado in ("excluida", "suspendida"):
        return 0
    if (
        jornada.duplicada
        or jornada.entrada_invalida
        or jornada.entrada_programada is None
        or jornada.entrada_real is None
    ):
        return 0
    diferencia = datetime.combine(jornada.fecha, jornada.entrada_real) - datetime.combine(
        jornada.fecha, jornada.entrada_programada
    )
    return max(0, int(diferencia.total_seconds() // 60))
