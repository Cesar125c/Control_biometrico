import sys

from control_biometrico.presentacion.consola import ejecutar as ejecutar_consola
from control_biometrico.presentacion.ventana import ejecutar_grafica


if __name__ == "__main__":
    if len(sys.argv) == 1:
        ejecutar_grafica()
    elif sys.argv[1:] == ["--console"]:
        ejecutar_consola()
    else:
        print("Uso: py .\\main.py [--console]")
