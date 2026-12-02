import json
from pathlib import Path
from tempfile import NamedTemporaryFile


def ruta_equivalencias():
    return Path.home() / ".control_biometrico" / "equivalencias.json"


def leer_equivalencias(ruta):
    try:
        datos = json.loads(ruta.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return {}
    except ValueError as error:
        raise ValueError(f"No se pudo leer el archivo de equivalencias: {ruta}") from error
    if not isinstance(datos, dict) or any(
        not nombre or not isinstance(cedula, str) or not cedula.strip()
        for nombre, cedula in datos.items()
    ):
        raise ValueError(f"Formato inválido en el archivo de equivalencias: {ruta}")
    return datos


def guardar_equivalencias(ruta, equivalencias):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    temporal = None
    try:
        with NamedTemporaryFile(
            mode="w", dir=ruta.parent, encoding="utf-8", delete=False
        ) as archivo:
            temporal = Path(archivo.name)
            json.dump(equivalencias, archivo, ensure_ascii=False, indent=2, sort_keys=True)
        temporal.replace(ruta)
    finally:
        if temporal is not None:
            temporal.unlink(missing_ok=True)
