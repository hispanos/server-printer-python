import json
import os
import queue
import threading
import time
import traceback
import tkinter as tk
from datetime import datetime
from tkinter import messagebox, scrolledtext, ttk

import requests
import win32print
import win32ui

CONFIG_FILE = "configuracion.json"

LOG_FILE = "errores.log"

def guardar_error(error):
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write("\n" + "=" * 60 + "\n")
        f.write(f"FECHA: {datetime.now()}\n")
        f.write(traceback.format_exc())
        f.write("\n")

# Cliente SSE hacia printer-socket-server (Node) con interfaz gráfica.
# pip install requests pywin32
#
# URL del Node: PRINTER_SERVER_URL o "url_servidor" / "url_socket_node" en configuracion.json
# Empresa: PRINTER_NOMBRE_EMPRESA o "nombre_empresa" en JSON — debe coincidir con nombre_empresa en el POST al Node


def obtener_fecha_actual():
    return datetime.now().strftime("%Y-%m-%d")


def listar_impresoras_disponibles():
    impresoras_sistema = win32print.EnumPrinters(
        win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
    )
    return [item[2] for item in impresoras_sistema]


def crear_configuracion_por_defecto():
    impresoras_sistema = listar_impresoras_disponibles()
    impresora_facturas = impresoras_sistema[0] if impresoras_sistema else ""

    return {
        "nombre_pagina": "",
        "nombre_empresa": "",
        "url_servidor": "http://127.0.0.1:3000",
        "impresoras_por_area": {"facturas": impresora_facturas},
        "totalizar_comanda": False,
        "tamano_letra": 34,
        "copias_comanda": 1,
        "fecha": obtener_fecha_actual(),
    }


def guardar_configuracion_a_disco(config):
    config["fecha"] = obtener_fecha_actual()
    with open(CONFIG_FILE, "w", encoding="utf-8") as archivo:
        json.dump(config, archivo, indent=4, ensure_ascii=False)


def validar_configuracion(config):
    errores = []

    if not str(config.get("nombre_empresa", "")).strip():
        errores.append("El nombre de empresa es obligatorio.")

    url = str(
        config.get("url_servidor")
        or config.get("url_socket_node")
        or ""
    ).strip()
    if not url:
        errores.append("La URL del servidor es obligatoria.")
    elif not url.startswith(("http://", "https://")):
        errores.append("La URL del servidor debe comenzar con http:// o https://.")

    impresoras_config = config.get("impresoras_por_area", {})
    if "facturas" not in impresoras_config:
        errores.append('Debe configurar el área "facturas".')
    elif not str(impresoras_config.get("facturas", "")).strip():
        errores.append("Debe seleccionar una impresora para facturas.")

    for area, impresora in impresoras_config.items():
        if area != "facturas" and not str(impresora).strip():
            errores.append(f'El área "{area}" no tiene impresora asignada.')

    try:
        tamano = int(config.get("tamano_letra", 34))
        if tamano < 8 or tamano > 72:
            errores.append("El tamaño de letra debe estar entre 8 y 72.")
    except (TypeError, ValueError):
        errores.append("El tamaño de letra debe ser un número entero.")

    try:
        copias = int(config.get("copias_comanda", 1))
        if copias < 1 or copias > 10:
            errores.append("Las copias de comanda deben estar entre 1 y 10.")
    except (TypeError, ValueError):
        errores.append("Las copias de comanda deben ser un número entero.")

    return errores


def cargar_configuracion():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)

    print("=== CONFIGURACIÓN INICIAL ===")

    nombre_pagina = input("Nombre de la página: ").strip().lower().replace(" ", "")
    nombre_empresa = input(
        "Nombre empresa (debe ser el mismo que envíen en JSON al Node, campo nombre_empresa): "
    ).strip()
    while not nombre_empresa:
        nombre_empresa = input("Nombre empresa (obligatorio): ").strip()
    impresoras_por_area = {}

    totalizar_comanda = input("¿Totalizar valor en comanda? (si/no): ").strip().lower() == "si"
    tamano_letra = int(input("Tamaño de letra (ej: 34): ") or "34")
    copias_comanda = int(input("Copias de comanda: ") or "1")

    impresoras = win32print.EnumPrinters(
        win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
    )
    lista = [i[2] for i in impresoras]

    print("\n=== IMPRESORAS DISPONIBLES ===")
    for i, n in enumerate(lista, 1):
        print(f"{i}. {n}")

    idx = int(input("Impresora FACTURAS #: "))
    impresoras_por_area["facturas"] = lista[idx - 1]

    print("\n=== IMPRESORAS POR ÁREA ===")
    while True:
        area = input("Área (vacío para terminar): ").strip().lower()
        if not area:
            break
        idx = int(input("Número impresora: "))
        impresoras_por_area[area] = lista[idx - 1]

    config = {
        "nombre_pagina": nombre_pagina,
        "nombre_empresa": nombre_empresa,
        "impresoras_por_area": impresoras_por_area,
        "totalizar_comanda": totalizar_comanda,
        "tamano_letra": tamano_letra,
        "copias_comanda": copias_comanda,
        "fecha": obtener_fecha_actual(),
    }

    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=4)

    return config


def asegurar_nombre_empresa(config):
    actual = str(config.get("nombre_empresa", "")).strip()
    if actual:
        return config
    print("\n=== NOMBRE DE EMPRESA ===")
    print("Falta nombre_empresa en configuracion.json (necesario para enlazar con el Node).")
    nombre = input("Nombre empresa (mismo valor que en el JSON del POST /printer): ").strip()
    while not nombre:
        nombre = input("Nombre empresa (obligatorio): ").strip()
    config["nombre_empresa"] = nombre
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=4, ensure_ascii=False)
    return config


config = {}
impresoras = {}
totalizar = False
tamano_letra = 34
copias_comanda = 1
server_url = "http://127.0.0.1:3000"
nombre_empresa = ""

SSE_RECONNECT_DELAY = 5
SSE_RECONNECT_DELAY_MAX = 60

STATUS_CONNECTING = "connecting"
STATUS_CONNECTED = "connected"
STATUS_DISCONNECTED = "disconnected"
STATUS_ERROR = "error"

print_queue = queue.Queue()
log_queue = queue.Queue()
stop_event = threading.Event()
reconnect_requested = threading.Event()
active_connection = {"response": None}

connection_state = {
    "status": STATUS_DISCONNECTED,
    "detail": "Sin conexión",
    "updated_at": None,
}


def app_log(mensaje):
    timestamp = datetime.now().strftime("%H:%M:%S")
    linea = f"[{timestamp}] {mensaje}"
    print(linea)
    log_queue.put(linea)


def actualizar_estado(estado, detalle=""):
    connection_state["status"] = estado
    connection_state["detail"] = detalle
    connection_state["updated_at"] = datetime.now()


def obtener_server_url(config):
    return (
        os.environ.get("PRINTER_SERVER_URL")
        or os.environ.get("PRINTER_SOCKET_URL")
        or config.get("url_servidor")
        or config.get("url_socket_node")
        or "http://127.0.0.1:3000"
    ).rstrip("/")


def obtener_nombre_empresa(config):
    return (
        os.environ.get("PRINTER_NOMBRE_EMPRESA", "").strip()
        or str(config.get("nombre_empresa", "")).strip()
    )


def recargar_variables_globales(config):
    global impresoras, totalizar, tamano_letra, copias_comanda, server_url, nombre_empresa

    impresoras = config.get("impresoras_por_area", {})
    totalizar = config.get("totalizar_comanda", False)
    tamano_letra = config.get("tamano_letra", 34)
    copias_comanda = config.get("copias_comanda", 1)
    server_url = obtener_server_url(config)
    nombre_empresa = obtener_nombre_empresa(config)

# =========================
# FORMATEO
# =========================


def formatear_comanda_remota(doc):
    datos = doc["datos"]
    pedido = datos["pedido"]
    productos = datos.get("productos", [])
    mesas = datos.get("mesas", [])

    texto = "\n"
    texto += f"PEDIDO #{pedido.get('id','')}\n"

    if mesas:
        m = mesas[0]
        texto += f"{m.get('zona','')} {m.get('numero_mesa','')}\n"

    texto += f"MESERO: {pedido.get('mesero_pedido','')}\n"

    nombre_cliente = pedido.get("nombre", "").strip()
    if nombre_cliente:
        texto += f"CLIENTE: {nombre_cliente}\n"
        
    telefono = str(doc.get("telefono") or datos.get("telefono") or pedido.get("telefono") or "").strip()
    if telefono:
        texto += f"TELEFONO: {telefono}\n"    

    direccion = pedido.get("direccion", "").strip()
    if direccion:
        texto += f"DIRECCION: {direccion}\n"

    area = productos[0].get("area_preparacion", "general").upper() if productos else "GENERAL"
    texto += f"AREA: {area}\n"

    texto += "-" * 24 + "\n"

    for p in productos:
        texto += f"{p['cantidad']}x {p['nombre_producto']}\n"
        if p.get("observacion"):
            for linea in p["observacion"].split("\n"):
                texto += f"  {linea}\n"

    texto += "-" * 24 + "\n"

    if totalizar:
        total = sum(p["cantidad"] * p.get("precio_raw", 0) for p in productos)
        texto += f"TOTAL: {int(total)}\n"
        texto += "-" * 24 + "\n"

    texto += pedido.get("fecha_pedido", "") + "\n\n"

    return texto


def linea_total(label, valor, ancho=32):
    valor_str = f"{valor:,.0f}".replace(",", ".")
    espacio = ancho - len(label) - len(valor_str)
    return f"{label}{' ' * max(1, espacio)}{valor_str}\n"


def formatear_factura(doc):
    datos = doc["datos"]
    emp = datos["empresa"]
    ped = datos["pedido"]
    prods = datos["productos"]
    tot = datos["totales"]
    mesas = datos.get("mesas", [])

    texto = "\n"
    texto += emp.get("nombre_establecimiento", "").upper() + "\n"
    texto += emp.get("direccion", "") + "\n"
    texto += "-" * 32 + "\n"

    texto += f"FECHA: {ped.get('fecha_pedido','')}\n"
    texto += f"PEDIDO: #{ped.get('id','')}\n"

    if mesas:
        m = mesas[0]
        texto += f"MESA: {m.get('zona','')} #{m.get('numero_mesa','')}\n"

        texto += f"MESERO: {ped.get('mesero_pedido','')}\n"
        
        # FACTURA
        factura = ped.get("estatus_orden", "").strip()
        if factura:
            texto += f"FACTURA: {factura}\n"
        
        # DOMICILIARIO
        domiciliario = str(ped.get("domiciliario") or "").strip()
        if domiciliario:
            texto += f"DOMICILIARIO: {domiciliario}\n"
        
        texto += "-" * 32 + "\n"
        
        # CLIENTE
        cliente = str(ped.get("nombre") or "").strip()
        if cliente:
            texto += f"CLIENTE: {cliente}\n"
        
        # TELÉFONO
        telefono = str(doc.get("telefono") or datos.get("telefono") or ped.get("telefono") or "").strip()
        if telefono:
            texto += f"TELEFONO: {telefono}\n"
        
        # DIRECCIÓN
        direccion = str(ped.get("direccion") or "").strip()
        if direccion:
            texto += f"DIRECCION: {direccion}\n"
        
        texto += "-" * 32 + "\n"

    for p in prods:
        nombre = p["nombre_producto"][:18]
        total_linea = p["cantidad"] * p["precio_raw"]
        texto += f"{p['cantidad']:>3}  {nombre:<18} {total_linea:>6}\n"

    texto += "-" * 32 + "\n"

    texto += linea_total("SUBTOTAL", tot.get("subtotal", 0))
    texto += linea_total("DESCUENTOS", tot.get("descuentos", 0))

    if tot.get("propina", 0) > 0:
        texto += linea_total("PROPINA", tot.get("propina"))

    if tot.get("domicilio", 0) > 0:
        texto += linea_total("DOMICILIO", tot.get("domicilio"))

    texto += "-" * 32 + "\n"
    texto += linea_total("TOTAL", tot.get("total", 0))
    texto += "\n"

    return texto


def formatear_prefactura(doc):

    datos = doc["datos"]
    emp = datos["empresa"]
    ped = datos["pedido"]
    prods = datos["productos"]
    tot = datos["totales"]
    mesas = datos.get("mesas", [])

    texto = "\n"
    texto += "*** PREFACTURA ***\n"

    texto += emp.get("nombre_establecimiento", "").upper() + "\n"

    texto += f"FECHA: {ped.get('fecha_pedido','')}\n"
    texto += f"PEDIDO: #{ped.get('id','')}\n"

    texto += f"MESERO: {ped.get('mesero_pedido','')}\n"

    # MESA
    if mesas:
        m = mesas[0]
        texto += f"MESA: {m.get('numero_mesa','')} {m.get('zona','')}\n"

    # DOMICILIARIO
    domiciliario = str(ped.get("domiciliario") or "").strip()
    if domiciliario:
        texto += f"DOMICILIARIO: {domiciliario}\n"

    texto += "-" * 32 + "\n"

    # CLIENTE
    cliente = str(ped.get("nombre") or "").strip()
    if cliente:
        texto += f"CLIENTE: {cliente}\n"

    # TELEFONO
    telefono = str(doc.get("telefono") or datos.get("telefono") or ped.get("telefono") or "").strip()
    if telefono:
        texto += f"TELEFONO: {telefono}\n"

    # DIRECCION
    direccion = str(ped.get("direccion") or "").strip()
    if direccion:
        texto += f"DIRECCION: {direccion}\n"

    texto += "-" * 32 + "\n"

    # PRODUCTOS
    for p in prods:

        nombre = p["nombre_producto"][:18]
        total_linea = p["cantidad"] * p["precio_raw"]

        texto += f"{p['cantidad']:>3}  {nombre:<18} {total_linea:>6}\n"

    texto += "-" * 32 + "\n"

    # SUBTOTAL
    subtotal = (
        tot.get("subtotal", 0)
        + tot.get("descuentos", 0)
    )

    texto += linea_total("SUBTOTAL", subtotal)

    # DESCUENTOS
    if tot.get("descuentos", 0) > 0:
        texto += linea_total("DESCUENTOS", tot.get("descuentos", 0))

    # PROPINA
    if tot.get("valor_propina", 0) > 0:

        porcentaje = tot.get("porcentaje_propina", 0)

        texto += linea_total(
            f"PROPINA ({int(porcentaje)}%)",
            tot.get("valor_propina", 0)
        )

    texto += "-" * 32 + "\n"

    # TOTAL FINAL
    texto += linea_total(
        "TOTAL",
        tot.get("total_con_propina", 0)
    )

    texto += "\nDOCUMENTO NO VALIDO COMO FACTURA\n"
    texto += "EXIJA SU FACTURA\n\n"

    return texto


# =========================
# IMPRESIÓN
# =========================


def imprimir_thermal(texto, printer_name):
    try:
        hDC = win32ui.CreateDC()
        hDC.CreatePrinterDC(printer_name)

        hDC.StartDoc("Documento")
        hDC.StartPage()

        font_producto = win32ui.CreateFont({
            "name": "Lucida Console",
            "height": -tamano_letra,
            "weight": 700,
        })

        font_obs = win32ui.CreateFont({
            "name": "Consolas",
            "height": -tamano_letra,
            "weight": 400,
        })

        hDC.SelectObject(font_obs)

        width = hDC.GetDeviceCaps(8)  # HORZRES

        def wrap(line):
            words = line.split()
            out = []
            current = ""

            for w in words:
                prueba = f"{current} {w}".strip()

                ancho = hDC.GetTextExtent(prueba)[0]

                if ancho <= width - 100:
                    current = prueba
                else:
                    if current:
                        out.append(current)
                    current = w

            if current:
                out.append(current)

            return out

        y = 100

        for line in texto.upper().split("\n"):

            if line.startswith("  "):
                hDC.SelectObject(font_obs)

            elif line.strip()[:1].isdigit() and "X" in line:
                hDC.SelectObject(font_producto)

            else:
                hDC.SelectObject(font_obs)

            text_height = hDC.GetTextExtent("Ay")[1]
            line_height = text_height + 6

            for wline in wrap(line):
                hDC.TextOut(20, y, wline)
                y += line_height

        hDC.EndPage()
        hDC.EndDoc()
        hDC.DeleteDC()

    except Exception as e:
        print(f"ERROR IMPRESIÓN: {e}")
        guardar_error(e)

def procesar_documento(doc):
    if not isinstance(doc, dict):
        print("SSE: payload ignorado (no es un objeto JSON).")
        return

    tipo = doc.get("tipo_documento")

    if tipo == "comanda_remota":

        productos = doc.get("datos", {}).get("productos", [])

        grupos = {}

        for p in productos:

            area = str(
                p.get("area_preparacion", "general")
            ).lower()

            # ❌ si no existe el área y tampoco "todas"
            if area not in impresoras and "todas" not in impresoras:
                continue

            # ✅ modo TODAS
            if "todas" in impresoras:

                for a in impresoras:

                    if a == "facturas":
                        continue

                    if a not in grupos:
                        grupos[a] = []

                    grupos[a].append(p)

            # ✅ modo normal por áreas
            else:

                if area not in grupos:
                    grupos[area] = []

                grupos[area].append(p)

        # imprimir grupos
        for area, lista_productos in grupos.items():

            printer = impresoras.get(area)

            if not printer:
                continue

            nuevo_doc = {
                **doc,
                "datos": {
                    **doc["datos"],
                    "productos": lista_productos
                }
            }

            texto = formatear_comanda_remota(nuevo_doc)

            for _ in range(copias_comanda):
                imprimir_thermal(texto, printer)

    elif tipo == "factura_remota":
        texto = formatear_factura(doc)
        printer = impresoras.get("facturas")
        imprimir_thermal(texto, printer)

    elif tipo == "prefactura_remota":
        texto = formatear_prefactura(doc)
        printer = impresoras.get("facturas")
        imprimir_thermal(texto, printer)

    else:
        print(f"SSE: tipo_documento no válido o ausente: {tipo!r}")


# =========================
# COLA DE IMPRESIÓN (HILO)
# =========================


def worker_impresion():
    while not stop_event.is_set():
        try:
            doc = print_queue.get(timeout=1)
        except queue.Empty:
            continue

        try:
            app_log("Procesando trabajo de impresión en segundo plano")
            procesar_documento(doc)
            app_log("Impresión completada")
        except Exception as error:
            app_log(f"ERROR al procesar job de impresión: {error}")
            guardar_error(error)
        finally:
            print_queue.task_done()


def encolar_impresion(doc):
    print_queue.put(doc)
    app_log(f"Trabajo encolado ({print_queue.qsize()} en cola)")


def solicitar_reconexion():
    reconnect_requested.set()
    response = active_connection.get("response")
    if response is not None:
        try:
            response.close()
        except Exception:
            pass
    app_log("Reconexión solicitada manualmente")


def conectar_sse(nombre_empresa_registro, url_servidor):
    sse_url = f"{url_servidor}/events"
    params = {"nombre_empresa": nombre_empresa_registro}
    headers = {
        "Accept": "text/event-stream",
        "Cache-Control": "no-cache",
    }

    reconnect_delay = SSE_RECONNECT_DELAY

    while not stop_event.is_set():
        try:
            actualizar_estado(STATUS_CONNECTING, f"Conectando a {url_servidor}")
            app_log(f"Conectando SSE a {sse_url}")
            app_log(f"Empresa: {nombre_empresa_registro}")

            with requests.get(
                sse_url,
                params=params,
                headers=headers,
                stream=True,
                timeout=(10, None),
            ) as response:
                active_connection["response"] = response
                response.raise_for_status()
                reconnect_delay = SSE_RECONNECT_DELAY
                reconnect_requested.clear()

                actualizar_estado(STATUS_CONNECTED, f"En línea — {nombre_empresa_registro}")
                app_log("SSE conectado correctamente")

                for event_name, data in iter_sse_events(response):
                    if stop_event.is_set() or reconnect_requested.is_set():
                        break

                    if event_name == "connected":
                        try:
                            info = json.loads(data)
                            mensaje = info.get("message", data)
                        except json.JSONDecodeError:
                            mensaje = data
                        app_log(f"Sesión Node: {mensaje}")
                        continue

                    if event_name == "print":
                        try:
                            doc = json.loads(data)
                        except json.JSONDecodeError as error:
                            app_log(f"SSE: JSON inválido: {error}")
                            guardar_error(error)
                            continue

                        app_log("Nuevo trabajo de impresión recibido")
                        encolar_impresion(doc)

        except requests.RequestException as error:
            actualizar_estado(STATUS_ERROR, str(error))
            app_log(f"SSE desconectado: {error}")
            guardar_error(error)
        except Exception as error:
            actualizar_estado(STATUS_ERROR, str(error))
            app_log(f"ERROR en cliente SSE: {error}")
            guardar_error(error)
        finally:
            active_connection["response"] = None

        if stop_event.is_set():
            break

        if reconnect_requested.is_set():
            reconnect_requested.clear()
            reconnect_delay = SSE_RECONNECT_DELAY
            actualizar_estado(STATUS_CONNECTING, "Reconectando...")
            continue

        actualizar_estado(STATUS_DISCONNECTED, f"Reintento en {reconnect_delay}s")
        app_log(f"Reintentando SSE en {reconnect_delay}s...")
        time.sleep(reconnect_delay)
        reconnect_delay = min(reconnect_delay * 2, SSE_RECONNECT_DELAY_MAX)

    actualizar_estado(STATUS_DISCONNECTED, "Cliente detenido")


def iter_sse_events(response):
    event_name = "message"
    data_lines = []

    for raw_line in response.iter_lines(decode_unicode=True):
        if stop_event.is_set() or reconnect_requested.is_set():
            break

        if raw_line is None:
            continue

        if raw_line == "":
            if data_lines:
                yield event_name, "\n".join(data_lines)
            event_name = "message"
            data_lines = []
            continue

        if raw_line.startswith(":"):
            continue

        if raw_line.startswith("event:"):
            event_name = raw_line[6:].strip()
        elif raw_line.startswith("data:"):
            data_lines.append(raw_line[5:].lstrip())

    if data_lines:
        yield event_name, "\n".join(data_lines)


# =========================
# INTERFAZ GRÁFICA
# =========================


class PrinterGuiApp:
    STATUS_LABELS = {
        STATUS_CONNECTING: ("Conectando...", "#b8860b"),
        STATUS_CONNECTED: ("Conectado", "#228b22"),
        STATUS_DISCONNECTED: ("Desconectado", "#666666"),
        STATUS_ERROR: ("Error de conexión", "#c0392b"),
    }

    def __init__(self, root, config_inicial):
        self.root = root
        self.config = config_inicial
        self.sse_thread = None

        self.root.title("Cliente de impresión remota")
        self.root.geometry("820x680")
        self.root.minsize(680, 560)

        self.impresoras_sistema = listar_impresoras_disponibles()
        self.servicios_iniciados = False
        self.area_seleccionada = None

        self._crear_interfaz()
        self._cargar_formulario_desde_config()
        self._actualizar_configuracion_vista()
        self._iniciar_servicios()

        if not nombre_empresa:
            self.root.after(
                300,
                lambda: messagebox.showinfo(
                    "Configuración requerida",
                    "Complete la configuración en la pestaña Editor y pulse "
                    '"Guardar configuración" para conectar al servidor.',
                ),
            )

        self.root.protocol("WM_DELETE_WINDOW", self._al_cerrar)
        self.root.after(200, self._actualizar_log)
        self.root.after(500, self._actualizar_estado_ui)

    def _crear_interfaz(self):
        contenedor = ttk.Frame(self.root, padding=12)
        contenedor.pack(fill=tk.BOTH, expand=True)

        estado_frame = ttk.LabelFrame(contenedor, text="Estado de conexión", padding=10)
        estado_frame.pack(fill=tk.X, pady=(0, 10))

        fila_estado = ttk.Frame(estado_frame)
        fila_estado.pack(fill=tk.X)

        self.indicador = tk.Canvas(fila_estado, width=18, height=18, highlightthickness=0)
        self.indicador.pack(side=tk.LEFT, padx=(0, 8))
        self.circulo_estado = self.indicador.create_oval(2, 2, 16, 16, fill="#666666", outline="")

        self.lbl_estado = ttk.Label(fila_estado, text="Desconectado", font=("Segoe UI", 11, "bold"))
        self.lbl_estado.pack(side=tk.LEFT)

        self.lbl_detalle = ttk.Label(estado_frame, text="Sin conexión", wraplength=700)
        self.lbl_detalle.pack(anchor=tk.W, pady=(6, 0))

        botones_frame = ttk.Frame(estado_frame)
        botones_frame.pack(fill=tk.X, pady=(10, 0))

        self.btn_reconectar = ttk.Button(
            botones_frame,
            text="Reconectar",
            command=self._reconectar,
        )
        self.btn_reconectar.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Button(
            botones_frame,
            text="Recargar desde disco",
            command=self._recargar_configuracion,
        ).pack(side=tk.LEFT)

        self.lbl_cola = ttk.Label(botones_frame, text="Cola de impresión: 0")
        self.lbl_cola.pack(side=tk.RIGHT)

        notebook = ttk.Notebook(contenedor)
        notebook.pack(fill=tk.BOTH, expand=True)

        tab_editor = ttk.Frame(notebook, padding=8)
        tab_vista = ttk.Frame(notebook, padding=8)
        tab_log = ttk.Frame(notebook, padding=8)
        notebook.add(tab_editor, text="Editor")
        notebook.add(tab_vista, text="Vista JSON")
        notebook.add(tab_log, text="Actividad")

        self._crear_tab_editor(tab_editor)

        self.txt_config = scrolledtext.ScrolledText(
            tab_vista,
            wrap=tk.WORD,
            font=("Consolas", 10),
            height=16,
        )
        self.txt_config.pack(fill=tk.BOTH, expand=True)
        self.txt_config.configure(state=tk.DISABLED)

        self.txt_log = scrolledtext.ScrolledText(
            tab_log,
            wrap=tk.WORD,
            font=("Consolas", 10),
            height=16,
        )
        self.txt_log.pack(fill=tk.BOTH, expand=True)
        self.txt_log.configure(state=tk.DISABLED)

        acciones_log = ttk.Frame(tab_log)
        acciones_log.pack(fill=tk.X, pady=(8, 0))
        ttk.Button(acciones_log, text="Limpiar log", command=self._limpiar_log).pack(side=tk.LEFT)

    def _crear_tab_editor(self, parent):
        canvas = tk.Canvas(parent, highlightthickness=0)
        scrollbar = ttk.Scrollbar(parent, orient=tk.VERTICAL, command=canvas.yview)
        contenedor = ttk.Frame(canvas)

        contenedor.bind(
            "<Configure>",
            lambda event: canvas.configure(scrollregion=canvas.bbox("all")),
        )

        canvas.create_window((0, 0), window=contenedor, anchor=tk.NW)
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        conexion_frame = ttk.LabelFrame(contenedor, text="Conexión al servidor", padding=10)
        conexion_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(conexion_frame, text="URL del servidor:").grid(row=0, column=0, sticky=tk.W, pady=4)
        self.var_url_servidor = tk.StringVar()
        ttk.Entry(conexion_frame, textvariable=self.var_url_servidor, width=52).grid(
            row=0, column=1, sticky=tk.EW, padx=(8, 0), pady=4
        )

        ttk.Label(conexion_frame, text="Nombre empresa:").grid(row=1, column=0, sticky=tk.W, pady=4)
        self.var_nombre_empresa = tk.StringVar()
        ttk.Entry(conexion_frame, textvariable=self.var_nombre_empresa, width=52).grid(
            row=1, column=1, sticky=tk.EW, padx=(8, 0), pady=4
        )

        ttk.Label(conexion_frame, text="Nombre página:").grid(row=2, column=0, sticky=tk.W, pady=4)
        self.var_nombre_pagina = tk.StringVar()
        ttk.Entry(conexion_frame, textvariable=self.var_nombre_pagina, width=52).grid(
            row=2, column=1, sticky=tk.EW, padx=(8, 0), pady=4
        )

        ttk.Label(
            conexion_frame,
            text="El nombre empresa debe coincidir con el campo nombre_empresa del POST /printer.",
            wraplength=620,
        ).grid(row=3, column=0, columnspan=2, sticky=tk.W, pady=(6, 0))

        conexion_frame.columnconfigure(1, weight=1)

        impresion_frame = ttk.LabelFrame(contenedor, text="Opciones de impresión", padding=10)
        impresion_frame.pack(fill=tk.X, pady=(0, 10))

        self.var_totalizar = tk.BooleanVar()
        ttk.Checkbutton(
            impresion_frame,
            text="Totalizar valor en comanda",
            variable=self.var_totalizar,
        ).grid(row=0, column=0, columnspan=2, sticky=tk.W, pady=4)

        ttk.Label(impresion_frame, text="Tamaño de letra:").grid(row=1, column=0, sticky=tk.W, pady=4)
        self.var_tamano_letra = tk.IntVar(value=34)
        ttk.Spinbox(
            impresion_frame,
            from_=8,
            to=72,
            textvariable=self.var_tamano_letra,
            width=8,
        ).grid(row=1, column=1, sticky=tk.W, padx=(8, 0), pady=4)

        ttk.Label(impresion_frame, text="Copias de comanda:").grid(row=2, column=0, sticky=tk.W, pady=4)
        self.var_copias_comanda = tk.IntVar(value=1)
        ttk.Spinbox(
            impresion_frame,
            from_=1,
            to=10,
            textvariable=self.var_copias_comanda,
            width=8,
        ).grid(row=2, column=1, sticky=tk.W, padx=(8, 0), pady=4)

        impresoras_frame = ttk.LabelFrame(contenedor, text="Impresoras por área", padding=10)
        impresoras_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        self.tree_impresoras = ttk.Treeview(
            impresoras_frame,
            columns=("area", "impresora"),
            show="headings",
            height=6,
        )
        self.tree_impresoras.heading("area", text="Área")
        self.tree_impresoras.heading("impresora", text="Impresora")
        self.tree_impresoras.column("area", width=140, anchor=tk.W)
        self.tree_impresoras.column("impresora", width=420, anchor=tk.W)
        self.tree_impresoras.pack(fill=tk.BOTH, expand=True)
        self.tree_impresoras.bind("<<TreeviewSelect>>", self._al_seleccionar_area)

        fila_area = ttk.Frame(impresoras_frame)
        fila_area.pack(fill=tk.X, pady=(10, 0))

        ttk.Label(fila_area, text="Área:").pack(side=tk.LEFT)
        self.var_area_nueva = tk.StringVar()
        ttk.Entry(fila_area, textvariable=self.var_area_nueva, width=18).pack(
            side=tk.LEFT, padx=(6, 12)
        )

        ttk.Label(fila_area, text="Impresora:").pack(side=tk.LEFT)
        self.combo_impresora = ttk.Combobox(
            fila_area,
            values=self.impresoras_sistema,
            width=38,
            state="readonly",
        )
        self.combo_impresora.pack(side=tk.LEFT, padx=(6, 0))
        if self.impresoras_sistema:
            self.combo_impresora.current(0)

        fila_botones_area = ttk.Frame(impresoras_frame)
        fila_botones_area.pack(fill=tk.X, pady=(8, 0))

        ttk.Button(
            fila_botones_area,
            text="Agregar / actualizar área",
            command=self._agregar_o_actualizar_area,
        ).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Button(
            fila_botones_area,
            text="Eliminar área",
            command=self._eliminar_area,
        ).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Button(
            fila_botones_area,
            text="Actualizar lista de impresoras",
            command=self._actualizar_impresoras_sistema,
        ).pack(side=tk.LEFT)

        ttk.Label(
            impresoras_frame,
            text='Use "facturas" para facturas/prefacturas. Use "todas" para imprimir comandas en todas las áreas.',
            wraplength=620,
        ).pack(anchor=tk.W, pady=(8, 0))

        acciones_frame = ttk.Frame(contenedor)
        acciones_frame.pack(fill=tk.X)

        ttk.Button(
            acciones_frame,
            text="Guardar configuración",
            command=self._guardar_configuracion,
        ).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Button(
            acciones_frame,
            text="Descartar cambios",
            command=self._descartar_cambios_editor,
        ).pack(side=tk.LEFT)

    def _al_seleccionar_area(self, _event=None):
        seleccion = self.tree_impresoras.selection()
        if not seleccion:
            self.area_seleccionada = None
            return

        valores = self.tree_impresoras.item(seleccion[0], "values")
        self.area_seleccionada = valores[0]
        self.var_area_nueva.set(valores[0])

        impresora = valores[1]
        if impresora in self.impresoras_sistema:
            self.combo_impresora.set(impresora)
        elif self.impresoras_sistema:
            self.combo_impresora.current(0)

    def _obtener_impresoras_desde_tree(self):
        impresoras_por_area = {}
        for item_id in self.tree_impresoras.get_children():
            area, impresora = self.tree_impresoras.item(item_id, "values")
            impresoras_por_area[str(area).strip().lower()] = str(impresora).strip()
        return impresoras_por_area

    def _config_desde_formulario(self):
        return {
            "nombre_pagina": self.var_nombre_pagina.get().strip().lower().replace(" ", ""),
            "nombre_empresa": self.var_nombre_empresa.get().strip(),
            "url_servidor": self.var_url_servidor.get().strip().rstrip("/"),
            "impresoras_por_area": self._obtener_impresoras_desde_tree(),
            "totalizar_comanda": bool(self.var_totalizar.get()),
            "tamano_letra": int(self.var_tamano_letra.get()),
            "copias_comanda": int(self.var_copias_comanda.get()),
            "fecha": self.config.get("fecha", obtener_fecha_actual()),
        }

    def _cargar_formulario_desde_config(self):
        self.var_url_servidor.set(
            self.config.get("url_servidor")
            or self.config.get("url_socket_node")
            or server_url
        )
        self.var_nombre_empresa.set(self.config.get("nombre_empresa", ""))
        self.var_nombre_pagina.set(self.config.get("nombre_pagina", ""))
        self.var_totalizar.set(bool(self.config.get("totalizar_comanda", False)))
        self.var_tamano_letra.set(int(self.config.get("tamano_letra", 34)))
        self.var_copias_comanda.set(int(self.config.get("copias_comanda", 1)))

        self.tree_impresoras.delete(*self.tree_impresoras.get_children())
        impresoras_config = self.config.get("impresoras_por_area", {})

        if "facturas" not in impresoras_config:
            impresoras_config = {"facturas": "", **impresoras_config}

        for area, impresora in impresoras_config.items():
            self.tree_impresoras.insert("", tk.END, values=(area, impresora))

        self.var_area_nueva.set("")
        self.area_seleccionada = None
        if self.impresoras_sistema:
            self.combo_impresora.current(0)

    def _agregar_o_actualizar_area(self):
        area = self.var_area_nueva.get().strip().lower()
        impresora = self.combo_impresora.get().strip()

        if not area:
            messagebox.showwarning("Impresoras", "Ingrese un nombre de área.")
            return

        if not impresora:
            messagebox.showwarning("Impresoras", "Seleccione una impresora.")
            return

        for item_id in self.tree_impresoras.get_children():
            valores = self.tree_impresoras.item(item_id, "values")
            if valores[0] == area:
                self.tree_impresoras.item(item_id, values=(area, impresora))
                app_log(f'Área "{area}" actualizada')
                return

        self.tree_impresoras.insert("", tk.END, values=(area, impresora))
        app_log(f'Área "{area}" agregada')

    def _eliminar_area(self):
        seleccion = self.tree_impresoras.selection()
        if not seleccion:
            messagebox.showinfo("Impresoras", "Seleccione un área para eliminar.")
            return

        area = self.tree_impresoras.item(seleccion[0], "values")[0]
        if area == "facturas":
            messagebox.showwarning(
                "Impresoras",
                'No se puede eliminar el área "facturas".',
            )
            return

        self.tree_impresoras.delete(seleccion[0])
        self.var_area_nueva.set("")
        self.area_seleccionada = None
        app_log(f'Área "{area}" eliminada')

    def _actualizar_impresoras_sistema(self):
        self.impresoras_sistema = listar_impresoras_disponibles()
        self.combo_impresora.configure(values=self.impresoras_sistema)
        if self.impresoras_sistema and not self.combo_impresora.get():
            self.combo_impresora.current(0)
        app_log(f"Lista de impresoras actualizada ({len(self.impresoras_sistema)} detectadas)")

    def _guardar_configuracion(self):
        nueva_config = self._config_desde_formulario()
        errores = validar_configuracion(nueva_config)

        if errores:
            messagebox.showerror(
                "Configuración inválida",
                "Corrija los siguientes campos:\n\n- " + "\n- ".join(errores),
            )
            return

        try:
            guardar_configuracion_a_disco(nueva_config)
            self.config = nueva_config
            recargar_variables_globales(nueva_config)
            self._actualizar_configuracion_vista()
            app_log("Configuración guardada en disco")

            if not self.servicios_iniciados:
                self._iniciar_servicios()
            else:
                solicitar_reconexion()

            messagebox.showinfo(
                "Configuración",
                "Configuración guardada correctamente.",
            )
        except Exception as error:
            messagebox.showerror("Configuración", f"No se pudo guardar: {error}")

    def _descartar_cambios_editor(self):
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as archivo:
                    self.config = json.load(archivo)
            except Exception as error:
                messagebox.showerror("Configuración", f"No se pudo leer el archivo: {error}")
                return
        else:
            self.config = crear_configuracion_por_defecto()

        recargar_variables_globales(self.config)
        self._cargar_formulario_desde_config()
        self._actualizar_configuracion_vista()
        app_log("Cambios del editor descartados")

    def _iniciar_servicios(self):
        if self.servicios_iniciados:
            return

        if not nombre_empresa:
            app_log("Servicios no iniciados: falta nombre_empresa")
            return

        worker = threading.Thread(
            target=worker_impresion,
            name="worker-impresion",
            daemon=True,
        )
        worker.start()

        self.sse_thread = threading.Thread(
            target=self._ejecutar_sse,
            name="cliente-sse",
            daemon=True,
        )
        self.sse_thread.start()
        self.servicios_iniciados = True

        app_log("Cliente de impresión iniciado")
        app_log(f"Servidor: {server_url}")
        app_log(f"Empresa: {nombre_empresa}")

    def _ejecutar_sse(self):
        conectar_sse(nombre_empresa, server_url)

    def _reconectar(self):
        if not self.servicios_iniciados:
            messagebox.showinfo(
                "Conexión",
                "Guarde la configuración primero para habilitar la conexión.",
            )
            return
        solicitar_reconexion()

    def _recargar_configuracion(self):
        if not os.path.exists(CONFIG_FILE):
            messagebox.showwarning(
                "Configuración",
                f"No se encontró {CONFIG_FILE}.",
            )
            return

        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as archivo:
                nueva_config = json.load(archivo)

            recargar_variables_globales(nueva_config)
            self.config = nueva_config
            self._cargar_formulario_desde_config()
            self._actualizar_configuracion_vista()
            app_log("Configuración recargada desde disco")

            if self.servicios_iniciados:
                solicitar_reconexion()

            messagebox.showinfo(
                "Configuración",
                "Configuración recargada. Se intentará reconectar con los nuevos datos.",
            )
        except Exception as error:
            messagebox.showerror("Configuración", f"No se pudo recargar: {error}")

    def _actualizar_configuracion_vista(self):
        vista = {
            "servidor": server_url,
            "nombre_empresa": nombre_empresa,
            "nombre_pagina": self.config.get("nombre_pagina", ""),
            "totalizar_comanda": totalizar,
            "tamano_letra": tamano_letra,
            "copias_comanda": copias_comanda,
            "impresoras_por_area": impresoras,
            "archivo": os.path.abspath(CONFIG_FILE),
        }

        texto = json.dumps(vista, indent=4, ensure_ascii=False)

        self.txt_config.configure(state=tk.NORMAL)
        self.txt_config.delete("1.0", tk.END)
        self.txt_config.insert(tk.END, texto)
        self.txt_config.configure(state=tk.DISABLED)

    def _actualizar_estado_ui(self):
        estado = connection_state["status"]
        detalle = connection_state.get("detail", "")
        etiqueta, color = self.STATUS_LABELS.get(estado, ("Desconectado", "#666666"))

        self.lbl_estado.configure(text=etiqueta)
        self.lbl_detalle.configure(text=detalle)
        self.indicador.itemconfig(self.circulo_estado, fill=color)
        self.lbl_cola.configure(text=f"Cola de impresión: {print_queue.qsize()}")

        self.root.after(500, self._actualizar_estado_ui)

    def _actualizar_log(self):
        while True:
            try:
                linea = log_queue.get_nowait()
            except queue.Empty:
                break

            self.txt_log.configure(state=tk.NORMAL)
            self.txt_log.insert(tk.END, linea + "\n")
            self.txt_log.see(tk.END)
            self.txt_log.configure(state=tk.DISABLED)

        self.root.after(200, self._actualizar_log)

    def _limpiar_log(self):
        self.txt_log.configure(state=tk.NORMAL)
        self.txt_log.delete("1.0", tk.END)
        self.txt_log.configure(state=tk.DISABLED)

    def _al_cerrar(self):
        if messagebox.askokcancel("Salir", "¿Cerrar el cliente de impresión?"):
            stop_event.set()
            solicitar_reconexion()
            self.root.destroy()


def iniciar_aplicacion():
    global config

    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r", encoding="utf-8") as archivo:
            config = json.load(archivo)
    else:
        config = crear_configuracion_por_defecto()

    recargar_variables_globales(config)

    root = tk.Tk()
    PrinterGuiApp(root, config)
    root.mainloop()


if __name__ == "__main__":
    try:
        iniciar_aplicacion()
    except Exception as error:
        guardar_error(error)
        try:
            root_error = tk.Tk()
            root_error.withdraw()
            messagebox.showerror("Error", f"Error al iniciar la aplicación:\n{error}")
            root_error.destroy()
        except Exception:
            print(f"ERROR GENERAL: {error}")
            input("Presiona ENTER para cerrar...")
