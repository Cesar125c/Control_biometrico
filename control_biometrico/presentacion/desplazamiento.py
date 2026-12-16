import os
import tkinter as tk


DELTA_PEQUENO = 40
DELTA_RUEDA = 120


def normalizar_delta(delta, direccion=None, acumulado=0):
    if direccion is not None:
        sentido = -1 if direccion < 0 else 1
        return sentido, 0

    delta = int(delta or 0)
    if not delta:
        return 0, acumulado

    if abs(delta) >= DELTA_RUEDA:
        unidades = max(1, abs(delta) // DELTA_RUEDA)
        sentido = -1 if delta > 0 else 1
        acumulado = 0
        return sentido * unidades, acumulado

    acumulado += delta
    if abs(acumulado) < DELTA_PEQUENO:
        return 0, acumulado

    unidades = max(1, abs(acumulado) // DELTA_PEQUENO)
    sentido = -1 if acumulado > 0 else 1
    residuo = abs(acumulado) % DELTA_PEQUENO
    acumulado = residuo if acumulado > 0 else -residuo
    return sentido * unidades, acumulado


class AcumuladorDesplazamiento:
    def __init__(self):
        self._acumulado = 0

    def consumir(self, delta=0, direccion=None):
        unidades, self._acumulado = normalizar_delta(
            delta,
            direccion=direccion,
            acumulado=self._acumulado,
        )
        return unidades


CONTROLES_PROPIOS = {
    "Text", "Listbox", "Treeview", "Spinbox", "TSpinbox",
    "Scrollbar", "TScrollbar",
}


def control_tiene_desplazamiento_propio(widget):
    try:
        return widget.winfo_class() in CONTROLES_PROPIOS
    except (tk.TclError, AttributeError):
        return False


def combobox_abierto(widget):
    try:
        ruta = str(widget)
        partes = ruta.split(".", 1)
        if len(partes) == 2:
            ruta = partes[1]
        ruta_normalizada = "." + ruta
        while ruta_normalizada:
            popdown = ruta_normalizada + ".popdown"
            if widget.tk.call("winfo", "exists", popdown):
                return bool(widget.tk.call("winfo", "viewable", popdown))
            indice = ruta_normalizada.rfind(".")
            if indice <= 0:
                break
            ruta_normalizada = ruta_normalizada[:indice]
    except (tk.TclError, AttributeError, TypeError):
        pass
    return False


def buscar_canvas_desplazable(widget):
    actual = widget
    while actual is not None:
        try:
            if isinstance(actual, tk.Canvas):
                region = str(actual.cget("scrollregion") or "").strip()
                if region:
                    return actual
            actual = actual.master
        except (tk.TclError, AttributeError):
            break
    return None


class ControladorDesplazamiento:
    def __init__(self):
        self.acumuladores = {}
        self._toplevels = set()
        self._bind_global_realizado = False
        self._canvases = {}
        self._widgets_asociados = {}
        self._eventos_recientes = set()
        self._touchpad_reciente = False
        self._touchpad_time = 0.0

    def enlazar_toplevel(self, toplevel):
        clave = str(toplevel)
        if clave in self._toplevels:
            return
        self._toplevels.add(clave)
        self.acumuladores[clave] = AcumuladorDesplazamiento()
        if not self._bind_global_realizado:
            toplevel.bind_all(
                "<MouseWheel>",
                self._procesar_mousewheel,
                add="+",
            )
            toplevel.bind_all(
                "<TouchpadScroll>",
                self._procesar_touchpad,
                add="+",
            )
            toplevel.bind_all(
                "<Button-4>",
                lambda evento: self._procesar(evento, -1),
                add="+",
            )
            toplevel.bind_all(
                "<Button-5>",
                lambda evento: self._procesar(evento, 1),
                add="+",
            )
            self._bind_global_realizado = True

    def registrar_canvas(self, canvas, scrollbar=None, contenido=None):
        clave = str(canvas)
        self._canvases[clave] = {
            "canvas": canvas,
            "scrollbar": scrollbar,
            "contenido": contenido,
        }
        tag = f"CB_SCROLL_{abs(id(canvas))}"

        def refrescar(_evento=None):
            raiz = contenido if contenido is not None else canvas
            self._vincular_arbol(raiz, tag, canvas)

        refrescar()
        try:
            canvas.bind("<Configure>", refrescar, add="+")
        except (tk.TclError, AttributeError):
            pass
        if contenido is not None:
            try:
                contenido.bind("<Configure>", refrescar, add="+")
                contenido.bind("<Map>", refrescar, add="+")
            except (tk.TclError, AttributeError):
                pass

        try:
            toplevel = canvas.winfo_toplevel()
        except (tk.TclError, AttributeError):
            toplevel = None
        if toplevel is not None:
            self.enlazar_toplevel(toplevel)
            callback_mouse = lambda evento: self._procesar(evento)
            callback_touchpad = lambda evento: self._procesar_touchpad(evento)
            callback_up = lambda evento: self._procesar(evento, -1)
            callback_down = lambda evento: self._procesar(evento, 1)
            canvas.bind_class(tag, "<MouseWheel>", callback_mouse, add="+")
            canvas.bind_class(
                tag,
                "<TouchpadScroll>",
                callback_touchpad,
                add="+",
            )
            canvas.bind_class(tag, "<Button-4>", callback_up, add="+")
            canvas.bind_class(tag, "<Button-5>", callback_down, add="+")

    def _vincular_arbol(self, raiz, tag, canvas):
        pendientes = [raiz]
        while pendientes:
            widget = pendientes.pop(0)
            try:
                tags = tuple(widget.bindtags())
                if tag not in tags:
                    widget.bindtags((tag,) + tags)
                self._widgets_asociados[str(widget)] = canvas
                pendientes.extend(widget.winfo_children())
            except (tk.TclError, AttributeError):
                continue

    def _buscar_canvas_registrado(self, widget):
        actual = widget
        while actual is not None:
            try:
                canvas = self._widgets_asociados.get(str(actual))
                if canvas is not None:
                    return canvas
                actual = actual.master
            except (tk.TclError, AttributeError):
                break
        return None

    def _clave_evento(self, evento):
        return (
            getattr(evento, "serial", 0),
            getattr(evento, "time", 0),
            getattr(evento, "widget", None),
        )

    def _descomponer_touchpad(self, evento):
        try:
            widget = getattr(evento, "widget", None)
            if widget is not None:
                valores = widget.tk.call(
                    "tk::PreciseScrollDeltas",
                    int(getattr(evento, "delta", 0)),
                )
                if len(valores) >= 2:
                    return int(valores[0]), int(valores[1])
        except (tk.TclError, AttributeError, TypeError, ValueError):
            pass

        packed = int(getattr(evento, "delta", 0)) & 0xFFFFFFFF
        delta_x = packed >> 16
        delta_y = packed & 0xFFFF
        if delta_x >= 0x8000:
            delta_x -= 0x10000
        if delta_y >= 0x8000:
            delta_y -= 0x10000
        return delta_x, delta_y

    def _procesar_touchpad(self, evento):
        import time

        self._touchpad_reciente = True
        self._touchpad_time = time.monotonic()
        try:
            _, delta_y = self._descomponer_touchpad(evento)
        except (TypeError, ValueError):
            delta_y = 0
        return self._procesar(evento, delta=delta_y)

    def _procesar_mousewheel(self, evento):
        import time

        if self._touchpad_reciente and time.monotonic() - self._touchpad_time < 0.08:
            return "break"
        return self._procesar(evento)

    def _control_debe_transferir(self, widget, direccion=None, delta=None):
        try:
            clase = widget.winfo_class()
        except (tk.TclError, AttributeError):
            return False

        if clase not in {"Text", "Listbox", "Treeview"}:
            return False

        if direccion is not None:
            unidades = -1 if direccion < 0 else 1
        else:
            valor = delta if delta is not None else 0
            if not valor:
                return False
            unidades = -1 if int(valor) > 0 else 1

        try:
            visible = tuple(widget.yview())
        except (tk.TclError, AttributeError):
            return False
        if len(visible) != 2:
            return False
        if unidades > 0:
            return visible[1] >= 0.999
        return visible[0] <= 0.001

    def _diagnostico_activo(self):
        valor = os.environ.get("CB_DIAGNOSTICO_DESPLAZAMIENTO", "")
        return valor.strip().lower() in {"1", "true", "si", "sí", "on"}

    def _registrar_diagnostico(
        self,
        evento,
        widget,
        canvas,
        antes,
        despues,
        unidades,
    ):
        if not self._diagnostico_activo():
            return
        try:
            bindtags = tuple(widget.bindtags())
        except (tk.TclError, AttributeError):
            bindtags = ()
        try:
            widget_texto = str(widget)
            clase = widget.winfo_class()
        except (tk.TclError, AttributeError):
            widget_texto = repr(widget)
            clase = ""
        print(
            "[DESPLAZAMIENTO]"
            f" delta={getattr(evento, 'delta', None)!r}"
            f" widget={widget_texto}"
            f" clase={clase}"
            f" bindtags={bindtags}"
            f" canvas={str(canvas) if canvas is not None else None}"
            f" yview_antes={antes}"
            f" yview_despues={despues}"
            f" unidades={unidades}",
            flush=True,
        )

    def _procesar(self, evento, direccion=None, delta=None):
        clave_evento = self._clave_evento(evento)
        if clave_evento in self._eventos_recientes:
            return None
        self._eventos_recientes.add(clave_evento)
        if len(self._eventos_recientes) > 100:
            self._eventos_recientes.clear()

        try:
            widget = evento.widget
        except AttributeError:
            return "break"

        if combobox_abierto(widget):
            return None

        if control_tiene_desplazamiento_propio(widget):
            valor_delta = delta
            if valor_delta is None:
                valor_delta = getattr(evento, "delta", 0)
            if not self._control_debe_transferir(
                widget,
                direccion=direccion,
                delta=valor_delta,
            ):
                return None

        canvas = self._buscar_canvas_registrado(widget)
        if canvas is None:
            canvas = buscar_canvas_desplazable(widget)
        if canvas is None:
            try:
                toplevel = widget.winfo_toplevel()
                pendientes = list(toplevel.winfo_children())
                while pendientes:
                    candidato = pendientes.pop(0)
                    if isinstance(candidato, tk.Canvas):
                        region = str(candidato.cget("scrollregion") or "").strip()
                        if region:
                            canvas = candidato
                            break
                    pendientes[0:0] = list(candidato.winfo_children())
            except (tk.TclError, AttributeError):
                pass
        if canvas is None:
            self._registrar_diagnostico(
                evento,
                widget,
                None,
                None,
                None,
                0,
            )
            return "break"

        try:
            clave = str(widget.winfo_toplevel())
        except (tk.TclError, AttributeError):
            clave = ""
        acumulador = self.acumuladores.setdefault(
            clave,
            AcumuladorDesplazamiento(),
        )
        unidades = acumulador.consumir(
            delta if delta is not None else getattr(evento, "delta", 0),
            direccion=direccion,
        )
        try:
            antes = tuple(canvas.yview())
        except (tk.TclError, AttributeError):
            antes = None
        if unidades:
            canvas.yview_scroll(unidades, "units")
        try:
            despues = tuple(canvas.yview())
        except (tk.TclError, AttributeError):
            despues = None
        self._registrar_diagnostico(
            evento,
            widget,
            canvas,
            antes,
            despues,
            unidades,
        )
        return "break"


def crear_contenedor_scrollable(parent, row=0, controlador=None):
    try:
        fondo = parent.cget("background")
    except tk.TclError:
        fondo = "#F2F4F7"
    canvas = tk.Canvas(
        parent,
        background=fondo or "#F2F4F7",
        highlightthickness=0,
        borderwidth=0,
    )
    scrollbar = tk.Scrollbar(parent, orient="vertical", command=canvas.yview)
    canvas.configure(yscrollcommand=scrollbar.set, yscrollincrement=12)
    canvas.grid(row=row, column=0, sticky="nsew")
    scrollbar.grid(row=row, column=1, sticky="ns")

    contenido = tk.Frame(canvas, background=canvas.cget("background"))
    contenido_id = canvas.create_window((0, 0), window=contenido, anchor="nw")

    def ajustar_region(_evento=None):
        canvas.configure(scrollregion=canvas.bbox("all"))

    def ajustar_ancho(evento):
        canvas.itemconfigure(contenido_id, width=evento.width)

    contenido.bind("<Configure>", ajustar_region)
    canvas.bind("<Configure>", ajustar_ancho)
    if controlador is not None:
        controlador.registrar_canvas(
            canvas,
            scrollbar=scrollbar,
            contenido=contenido,
        )
    return canvas, scrollbar, contenido
