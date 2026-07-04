import json
import os
import queue
import threading
import time
import traceback
from datetime import datetime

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

# Cliente SSE hacia printer-socket-server (Node).
# pip install requests pywin32
#
# URL del Node: PRINTER_SERVER_URL o "url_servidor" / "url_socket_node" en configuracion.json
# Empresa: PRINTER_NOMBRE_EMPRESA o "nombre_empresa" en JSON — debe coincidir con nombre_empresa en el POST al Node


def obtener_fecha_actual():
    return datetime.now().strftime("%Y-%m-%d")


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


config = cargar_configuracion()
config = asegurar_nombre_empresa(config)
impresoras = config["impresoras_por_area"]
totalizar = config.get("totalizar_comanda", False)
tamano_letra = config.get("tamano_letra", 34)
copias_comanda = config.get("copias_comanda", 1)

server_url = (
    os.environ.get("PRINTER_SERVER_URL")
    or os.environ.get("PRINTER_SOCKET_URL")
    or config.get("url_servidor")
    or config.get("url_socket_node")
    or "http://127.0.0.1:3000"
).rstrip("/")
nombre_empresa = (
    os.environ.get("PRINTER_NOMBRE_EMPRESA", "").strip()
    or str(config.get("nombre_empresa", "")).strip()
)

SSE_RECONNECT_DELAY = 5
SSE_RECONNECT_DELAY_MAX = 60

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

print_queue = queue.Queue()
stop_event = threading.Event()


def worker_impresion():
    while not stop_event.is_set():
        try:
            doc = print_queue.get(timeout=1)
        except queue.Empty:
            continue

        try:
            print("====================================")
            print("PROCESANDO TRABAJO DE IMPRESIÓN EN SEGUNDO PLANO")
            procesar_documento(doc)
            print("IMPRESIÓN COMPLETADA")
        except Exception as error:
            print("====================================")
            print(f"ERROR al procesar job de impresión: {error}")
            guardar_error(error)
        finally:
            print_queue.task_done()


def encolar_impresion(doc):
    print_queue.put(doc)
    print(f"Trabajo encolado ({print_queue.qsize()} en cola)")


# =========================
# SSE → NODE
# =========================


def iter_sse_events(response):
    event_name = "message"
    data_lines = []

    for raw_line in response.iter_lines(decode_unicode=True):
        if stop_event.is_set():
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


def conectar_sse(nombre_empresa_registro):
    sse_url = f"{server_url}/events"
    params = {"nombre_empresa": nombre_empresa_registro}
    headers = {
        "Accept": "text/event-stream",
        "Cache-Control": "no-cache",
    }

    reconnect_delay = SSE_RECONNECT_DELAY

    while not stop_event.is_set():
        try:
            print("====================================")
            print(f"Conectando SSE a {sse_url}")
            print(f"Empresa: {nombre_empresa_registro}")

            with requests.get(
                sse_url,
                params=params,
                headers=headers,
                stream=True,
                timeout=(10, None),
            ) as response:
                response.raise_for_status()
                reconnect_delay = SSE_RECONNECT_DELAY

                print("SSE conectado correctamente")

                for event_name, data in iter_sse_events(response):
                    if stop_event.is_set():
                        break

                    if event_name == "connected":
                        print(f"Sesión Node: {data}")
                        continue

                    if event_name == "print":
                        try:
                            doc = json.loads(data)
                        except json.JSONDecodeError as error:
                            print(f"SSE: JSON inválido: {error}")
                            guardar_error(error)
                            continue

                        print("====================================")
                        print("NUEVO TRABAJO DE IMPRESIÓN RECIBIDO")
                        encolar_impresion(doc)

        except requests.RequestException as error:
            print("====================================")
            print(f"SSE desconectado: {error}")
            guardar_error(error)
        except Exception as error:
            print("====================================")
            print(f"ERROR en cliente SSE: {error}")
            guardar_error(error)

        if stop_event.is_set():
            break

        print(f"Reintentando SSE en {reconnect_delay}s...")
        time.sleep(reconnect_delay)
        reconnect_delay = min(reconnect_delay * 2, SSE_RECONNECT_DELAY_MAX)


if __name__ == "__main__":
    try:
        if not nombre_empresa:
            print("Falta nombre_empresa (configuracion.json o PRINTER_NOMBRE_EMPRESA).")
            raise SystemExit(1)

        print("Cliente de impresión (SSE) — impresión en hilo separado.")
        print(f"Servidor: {server_url}")
        print(f"Empresa: {nombre_empresa}")

        worker = threading.Thread(
            target=worker_impresion,
            name="worker-impresion",
            daemon=True,
        )
        worker.start()

        try:
            conectar_sse(nombre_empresa)
        except KeyboardInterrupt:
            print("\nCerrando...")
            stop_event.set()

    except Exception as error:
        print(f"ERROR GENERAL: {error}")
        guardar_error(error)
        input("Presiona ENTER para cerrar...")
