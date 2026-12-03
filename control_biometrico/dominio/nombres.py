import re
from unicodedata import normalize
def clave(v):
    s = normalize("NFKD", str(v or "").strip().upper().replace("Ñ", "N"))
    s = s.encode("ascii", "ignore").decode()
    return " ".join(re.findall(r"[A-Z0-9]+",s))


def nombre_para_confirmacion(v):
    """Ignora solo mayúsculas y espacios al decidir si un nombre es claro."""
    return " ".join(str(v or "").casefold().split())
