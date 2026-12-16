import unittest
from types import SimpleNamespace
from unittest.mock import patch
import tkinter as tk
from tkinter import ttk

from control_biometrico.presentacion.desplazamiento import (
    AcumuladorDesplazamiento,
    ControladorDesplazamiento,
    buscar_canvas_desplazable,
    combobox_abierto,
    normalizar_delta,
)


class DesplazamientoTests(unittest.TestCase):
    def test_delta_positivo_y_negativo(self):
        self.assertEqual(normalizar_delta(120, acumulado=0)[0], -1)
        self.assertEqual(normalizar_delta(-120, acumulado=0)[0], 1)

    def test_movimientos_pequenos_se_acumulan(self):
        acumulador = AcumuladorDesplazamiento()
        self.assertEqual(acumulador.consumir(20), 0)
        self.assertEqual(acumulador.consumir(20), -1)

    def test_movimiento_pequeno_negativo_se_acumula(self):
        acumulador = AcumuladorDesplazamiento()
        self.assertEqual(acumulador.consumir(-20), 0)
        self.assertEqual(acumulador.consumir(-20), 1)

    def test_rueda_grande_no_depende_del_acumulado(self):
        acumulador = AcumuladorDesplazamiento()
        acumulador.consumir(20)
        self.assertEqual(acumulador.consumir(240), -2)
        self.assertEqual(acumulador.consumir(-240), 2)

    def test_delta_cero_no_desplaza(self):
        self.assertEqual(normalizar_delta(0, acumulado=0)[0], 0)

    def test_button4_y_button5(self):
        acumulador = AcumuladorDesplazamiento()
        self.assertEqual(acumulador.consumir(direccion=-1), -1)
        self.assertEqual(acumulador.consumir(direccion=1), 1)

    def test_bind_all_se_realiza_una_sola_vez(self):
        controlador = ControladorDesplazamiento()

        class ToplevelPrueba:
            def __str__(self):
                return ".prueba"

            def bind_all(self, _secuencia, _callback, add="+"):
                return None

        toplevel = ToplevelPrueba()
        with patch.object(ToplevelPrueba, "bind_all", autospec=True) as bind_all:
            controlador.enlazar_toplevel(toplevel)
            controlador.enlazar_toplevel(toplevel)
            controlador.enlazar_toplevel(type("OtroToplevel", (), {
                "__str__": lambda self: ".otro",
                "bind_all": lambda self, *_args, **_kwargs: None,
            })())

        self.assertEqual(bind_all.call_count, 4)

    def test_eventos_reales_en_toda_la_superficie(self):
        try:
            root = tk.Tk()
        except tk.TclError:
            self.skipTest("Tkinter no dispone de una ventana gráfica en este entorno")

        root.geometry("300x220")
        canvas = tk.Canvas(root, width=300, height=180)
        canvas.pack(fill="both", expand=True)
        frame = tk.Frame(canvas)
        canvas.create_window((0, 0), window=frame, anchor="nw")
        canvas.configure(scrollregion=(0, 0, 300, 900))

        etiqueta = tk.Label(frame, text="Etiqueta")
        boton = tk.Button(frame, text="Botón")
        frame_secundario = tk.Frame(frame)
        marco = tk.LabelFrame(frame, text="Marco")
        grafico = tk.Canvas(frame, width=220, height=80)
        etiqueta.pack()
        boton.pack()
        frame_secundario.pack()
        marco.pack()
        grafico.pack()

        controlador = ControladorDesplazamiento()
        controlador.registrar_canvas(canvas, contenido=frame)

        dinamico = tk.Button(frame, text="Dinámico")
        dinamico.pack()
        frame.update_idletasks()
        root.update()

        try:
            widgets = (
                etiqueta,
                boton,
                frame_secundario,
                marco,
                grafico,
                dinamico,
            )
            for widget in widgets:
                with self.subTest(widget=str(widget)):
                    canvas.yview_moveto(0)
                    root.update()
                    antes = tuple(canvas.yview())
                    widget.event_generate("<MouseWheel>", delta=-120)
                    root.update()
                    despues = tuple(canvas.yview())
                    self.assertGreater(despues[0], antes[0])

            canvas.yview_moveto(0)
            root.update()
            antes = tuple(canvas.yview())
            etiqueta.event_generate("<TouchpadScroll>", delta=-120)
            root.update()
            despues = tuple(canvas.yview())
            self.assertGreater(despues[0], antes[0])
        finally:
            root.destroy()

    def test_entry_y_combobox_cerrado_desplazan_sin_cambiar_valores(self):
        try:
            root = tk.Tk()
        except tk.TclError:
            self.skipTest("Tkinter no dispone de una ventana gráfica en este entorno")

        root.geometry("300x220")
        canvas = tk.Canvas(root, width=300, height=180)
        canvas.pack(fill="both", expand=True)
        frame = tk.Frame(canvas)
        canvas.create_window((0, 0), window=frame, anchor="nw")
        canvas.configure(scrollregion=(0, 0, 300, 900))

        entry = tk.Entry(frame)
        entry.insert(0, "Valor conservado")
        entry.pack()
        combobox = ttk.Combobox(frame, values=("A", "B", "C"))
        combobox.set("B")
        combobox.pack()

        controlador = ControladorDesplazamiento()
        controlador.registrar_canvas(canvas, contenido=frame)
        root.update()

        try:
            canvas.yview_moveto(0)
            root.update()
            antes = tuple(canvas.yview())
            entry.event_generate("<MouseWheel>", delta=-120)
            root.update()
            despues = tuple(canvas.yview())
            self.assertGreater(despues[0], antes[0])
            self.assertEqual(entry.get(), "Valor conservado")

            canvas.yview_moveto(0)
            root.update()
            antes = tuple(canvas.yview())
            seleccion = combobox.get()
            combobox.event_generate("<MouseWheel>", delta=-120)
            root.update()
            despues = tuple(canvas.yview())
            self.assertGreater(despues[0], antes[0])
            self.assertEqual(combobox.get(), seleccion)

            canvas.yview_moveto(0)
            root.update()
            antes = tuple(canvas.yview())
            entry.event_generate("<TouchpadScroll>", delta=-120)
            root.update()
            despues = tuple(canvas.yview())
            self.assertGreater(despues[0], antes[0])
            self.assertEqual(entry.get(), "Valor conservado")
        finally:
            root.destroy()

    def test_combobox_abierto_no_desplaza_el_canvas(self):
        try:
            root = tk.Tk()
        except tk.TclError:
            self.skipTest("Tkinter no dispone de una ventana gráfica en este entorno")

        root.geometry("300x220")
        canvas = tk.Canvas(root, width=300, height=180)
        canvas.pack(fill="both", expand=True)
        frame = tk.Frame(canvas)
        canvas.create_window((0, 0), window=frame, anchor="nw")
        canvas.configure(scrollregion=(0, 0, 300, 900))

        combobox = ttk.Combobox(frame, values=("A", "B", "C"))
        combobox.set("B")
        combobox.pack()

        controlador = ControladorDesplazamiento()
        controlador.registrar_canvas(canvas, contenido=frame)
        root.update()

        try:
            root.tk.call("ttk::combobox::Post", combobox._w)
            root.update()
            self.assertTrue(combobox_abierto(combobox))
            canvas.yview_moveto(0)
            root.update()
            antes = tuple(canvas.yview())
            combobox.event_generate("<MouseWheel>", delta=-120)
            root.update()
            despues = tuple(canvas.yview())
            self.assertEqual(despues, antes)
            root.tk.call("ttk::combobox::Unpost", combobox._w)
        finally:
            root.destroy()

    def test_busca_canvas_por_scrollregion_y_lo_desplaza(self):
        try:
            root = tk.Tk()
        except tk.TclError:
            self.skipTest("Tkinter no dispone de una ventana gráfica en este entorno")

        root.geometry("300x200")
        canvas = tk.Canvas(root)
        canvas.pack(fill="both", expand=True)
        frame = tk.Frame(canvas)
        etiqueta = tk.Label(frame, text="Contenido")
        canvas.create_window((0, 0), window=frame, anchor="nw")
        canvas.configure(scrollregion=(0, 0, 300, 900))
        etiqueta.pack()
        root.update()

        try:
            self.assertIs(buscar_canvas_desplazable(etiqueta), canvas)
            controlador = ControladorDesplazamiento()
            controlador.enlazar_toplevel(root)
            antes = tuple(canvas.yview())
            resultado = controlador._procesar(
                SimpleNamespace(widget=etiqueta, delta=-120)
            )
            despues = tuple(canvas.yview())
            self.assertEqual(resultado, "break")
            self.assertLess(antes[0], despues[0])
        finally:
            root.destroy()


if __name__ == "__main__":
    unittest.main()
