"""
PPT en Vivo — muestra la diapositiva actual de PowerPoint como una página web en vivo, para usarla
como fuente de navegador (Browser Source) en OBS, vMix u otro programa de transmisión en otra PC de la red.

Se ejecuta en la computadora del PowerPoint (Windows + Microsoft PowerPoint):
    python ppt_en_vivo.py        (o PPTenVivo.exe)

- Salida en vivo:  http://<ip-de-la-computadora>:8090/

La página no tiene controles: solo muestra lo que se proyecta. Dos fuentes de imagen:
- Imágenes: cada diapositiva y cada clic de animación exportados en alta calidad (nítido, sin movimiento).
- Captura en vivo: la ventana de la presentación capturada en tiempo real (videos, animaciones, transiciones).
El modo Automático usa imágenes y cambia a captura solo en las diapositivas que tienen video.

Corre sin ventana: queda un ícono en la bandeja de Windows (junto al reloj) para elegir el modo,
copiar la dirección o salir.
"""
import asyncio
import ctypes
import hashlib
import io
import json
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import webbrowser
from pathlib import Path

import pystray
import pythoncom
import pywintypes
import uvicorn
import win32clipboard
import win32com.client
import win32con
import win32event
import win32gui
import win32ui
from PIL import Image, ImageDraw
from win32com.shell import shell, shellcon
from fastapi import FastAPI, HTTPException, WebSocket, WebSocketDisconnect
from fastapi.responses import FileResponse, HTMLResponse

PORT = int(os.environ.get("PPT_EN_VIVO_PUERTO", 8090))
ANCHO_IMAGEN = int(os.environ.get("PPT_EN_VIVO_ANCHO", 1920))
CACHE = Path(tempfile.gettempdir()) / "ppt_en_vivo"
DATOS = Path(os.environ.get("LOCALAPPDATA", tempfile.gettempdir())) / "PPTenVivo"
REGISTRO = DATOS / "registro.txt"
AJUSTES = DATOS / "ajustes.json"
REGLA_FIREWALL = "PPT en Vivo"
INTERVALO = 0.15          # segundos entre lecturas del estado de PowerPoint
INTERVALO_DECK = 2.0      # segundos entre revisiones de cambios en la presentación
CUADROS_POR_SEGUNDO = int(os.environ.get("PPT_EN_VIVO_FPS", 30))
CALIDAD_JPEG = 80

MODOS = {"auto": "Automático (captura en vivo solo con videos)",
         "imagenes": "Siempre imágenes",
         "captura": "Siempre captura en vivo"}

# Constantes de PowerPoint / Office
PP_NEGRO, PP_BLANCO, PP_FIN = 3, 4, 5
PP_AL_HACER_CLIC, MSO_ANIM_SET, MSO_ANIM_VISIBILIDAD = 1, 8, 8
PP_GUARDAR_PPTX = 24
MSO_GRUPO, MSO_PLACEHOLDER, MSO_MEDIA, PP_MEDIA_VIDEO = 6, 14, 16, 3
RPC_RECHAZADA, RPC_OCUPADO = -2147418111, -2147417846   # "la llamada fue rechazada" / "aplicación ocupada"

# Coordenadas reales de pantalla aunque Windows tenga escala (125 %, 150 %…): si no, la captura sale recortada
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except (AttributeError, OSError):
    pass


def leer_ajustes() -> dict:
    try:
        ajustes = json.loads(AJUSTES.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        ajustes = {}
    if ajustes.get("modo") not in MODOS:
        ajustes["modo"] = "auto"
    return ajustes


def guardar_ajustes():
    try:
        AJUSTES.parent.mkdir(parents=True, exist_ok=True)
        AJUSTES.write_text(json.dumps(ajustes), encoding="utf-8")
    except OSError:
        pass


ajustes = leer_ajustes()


def base_dir() -> Path:
    # Con PyInstaller los archivos van dentro del .exe (sys._MEIPASS)
    return Path(getattr(sys, "_MEIPASS", Path(__file__).parent))


def ip_local() -> str:
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("8.8.8.8", 80))
            return s.getsockname()[0]
    except OSError:
        return socket.gethostbyname(socket.gethostname())


def url_salida() -> str:
    return f"http://{ip_local()}:{PORT}/"


def conectar_powerpoint():
    """Devuelve la instancia de PowerPoint abierta, o None. Nunca abre PowerPoint por su cuenta."""
    try:
        return win32com.client.GetActiveObject("PowerPoint.Application")
    except pythoncom.com_error:
        return None


def tiene_video(formas) -> bool:
    """¿Hay un video en estas formas? Revisa también dentro de grupos y marcadores de posición."""
    for i in range(1, formas.Count + 1):
        try:
            forma = formas.Item(i)
            tipo = forma.Type
            if tipo == MSO_PLACEHOLDER:
                tipo = forma.PlaceholderFormat.ContainedType
            if tipo == MSO_MEDIA and forma.MediaType == PP_MEDIA_VIDEO:
                return True
            if tipo == MSO_GRUPO and tiene_video(forma.GroupItems):
                return True
        except pythoncom.com_error:
            pass
    return False


def ventana_presentacion(nombre: str, anterior: int | None) -> int | None:
    """La ventana de la presentación en curso (clase "screenClass"). PowerPoint no da su HWND por COM."""
    if anterior and win32gui.IsWindow(anterior) and nombre in win32gui.GetWindowText(anterior):
        return anterior
    encontradas = []

    def revisar(hwnd, _):
        if win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == "screenClass":
            encontradas.append(hwnd)
    win32gui.EnumWindows(revisar, None)
    return next((h for h in encontradas if nombre in win32gui.GetWindowText(h)), encontradas[0] if encontradas else None)


def reintentar(funcion, *args, intentos=20):
    """PowerPoint rechaza llamadas mientras está ocupado (p. ej. al cambiar de diapositiva): esperar y reintentar."""
    for intento in range(intentos):
        try:
            return funcion(*args)
        except pythoncom.com_error as e:
            if e.hresult not in (RPC_RECHAZADA, RPC_OCUPADO) or intento == intentos - 1:
                raise
            time.sleep(0.25)


def es_entrada(efecto) -> bool:
    """Las animaciones de entrada son las que vuelven visible la forma."""
    try:
        for j in range(1, efecto.Behaviors.Count + 1):
            b = efecto.Behaviors.Item(j)
            if b.Type == MSO_ANIM_SET and b.SetEffect.Property == MSO_ANIM_VISIBILIDAD and b.SetEffect.To == 1:
                return True
    except pythoncom.com_error:
        pass
    return False


def eventos_animacion(diapo):
    """Lee la secuencia principal: devuelve (cantidad de clics, [(clic, (forma, párrafo), visible)])."""
    secuencia = diapo.TimeLine.MainSequence
    indices = {diapo.Shapes.Item(i).Id: i for i in range(1, diapo.Shapes.Count + 1)}
    clic, eventos = 0, []
    for i in range(1, secuencia.Count + 1):
        efecto = secuencia.Item(i)
        if efecto.Timing.TriggerType == PP_AL_HACER_CLIC:
            clic += 1
        if efecto.Exit:
            visible = False
        elif es_entrada(efecto):
            visible = True
        else:
            continue   # énfasis o trayectoria: no cambian lo que se ve
        try:
            parrafo = efecto.Paragraph
        except pythoncom.com_error:
            parrafo = 0
        indice = indices.get(efecto.Shape.Id)
        if indice:
            eventos.append((clic, (indice, parrafo), visible))
    return clic, eventos


def exportar_paso(diapo, eventos, paso, ruta, alto):
    """Exporta la diapositiva tal como se ve después de `paso` clics."""
    visibles = {}
    for clic, objetivo, visible in eventos:
        visibles.setdefault(objetivo, not visible)   # antes de su primera animación
        if clic <= paso:
            visibles[objetivo] = visible
    copia = diapo.Duplicate().Item(1)
    try:
        for (indice, parrafo), visible in visibles.items():
            if visible:
                continue
            forma = copia.Shapes.Item(indice)
            if parrafo:
                texto = forma.TextFrame2.TextRange.GetParagraphs(parrafo, 1)
                texto.Font.Fill.Transparency = 1
                try:
                    texto.ParagraphFormat.Bullet.UseTextColor = True
                except pythoncom.com_error:
                    pass
            else:
                forma.Visible = False
        copia.Export(str(ruta), "PNG", ANCHO_IMAGEN, alto)
    finally:
        copia.Delete()


class PowerPoint(threading.Thread):
    """Único hilo que lee PowerPoint (COM) y publica el estado. Nunca lo controla."""

    def __init__(self, al_cambiar):
        super().__init__(daemon=True)
        self.al_cambiar = al_cambiar
        self.estado = {"deck": None, "presentando": False, "diapo": None, "paso": 0, "pasos": 0,
                       "pantalla": None, "fin": False, "video": False, "fuente": "imagen"}
        self.hwnd = None      # ventana de la presentación (para la captura en vivo)
        self.videos = {}      # SlideID → ¿tiene video?
        self.firma = None
        self.ultima_revision = 0.0
        self.generacion = 0   # cancela exportaciones viejas cuando cambia la presentación

    def run(self):
        pythoncom.CoInitialize()
        app = None
        while True:
            time.sleep(INTERVALO)
            try:
                app = app or conectar_powerpoint()
                if app is None:
                    self.firma, self.hwnd = None, None
                    self._publicar(deck=None, presentando=False, diapo=None, fuente="imagen")
                    continue
                self._leer(app)
            except Exception:
                # PowerPoint cerrado, ocupado (diálogo abierto) o en transición: reintentar
                app = None

    def fuente(self, cambios) -> str:
        """De dónde sale la imagen ahora, según el modo elegido en la bandeja."""
        if not cambios["presentando"] or cambios["fin"] or cambios["pantalla"]:
            return "imagen"
        modo = ajustes["modo"]
        if modo == "captura" or (modo == "auto" and cambios["video"]):
            return "captura"
        return "imagen"

    def recalcular(self):
        """Se llama al cambiar el modo desde la bandeja."""
        self._publicar(fuente=self.fuente(self.estado))

    def _presentacion(self, app):
        if app.SlideShowWindows.Count:
            ventana = app.SlideShowWindows(1)
            return ventana.Presentation, ventana.View
        if app.Presentations.Count:
            try:
                return app.ActivePresentation, None
            except pythoncom.com_error:
                return app.Presentations(1), None
        return None, None

    def _leer(self, app):
        pres, vista = self._presentacion(app)
        if pres is None:
            self.firma, self.hwnd = None, None
            self._publicar(deck=None, presentando=False, diapo=None, fuente="imagen")
            return
        if time.monotonic() - self.ultima_revision > INTERVALO_DECK \
                or pres.FullName != (self.firma or ("",))[0]:
            self._revisar_deck(pres)

        cambios = {"presentando": vista is not None, "diapo": None, "paso": 0, "pasos": 0,
                   "pantalla": None, "fin": False, "video": False}
        if vista is None:
            self.hwnd = None
        else:
            self.hwnd = ventana_presentacion(pres.Name, self.hwnd)
            estado = vista.State
            cambios["fin"] = estado == PP_FIN
            cambios["pantalla"] = {PP_NEGRO: "negro", PP_BLANCO: "blanco"}.get(estado)
            if not cambios["fin"]:
                try:
                    diapo = vista.Slide
                    cambios["diapo"] = diapo.SlideIndex
                    cambios["paso"] = vista.GetClickIndex()
                    cambios["pasos"] = vista.GetClickCount()
                    if diapo.SlideID not in self.videos:
                        self.videos[diapo.SlideID] = tiene_video(diapo.Shapes)
                    cambios["video"] = self.videos[diapo.SlideID]
                except pythoncom.com_error:
                    pass
        cambios["fuente"] = self.fuente(cambios)
        self._publicar(**cambios)

    def _revisar_deck(self, pres):
        self.ultima_revision = time.monotonic()
        diapos = pres.Slides
        ids = tuple(diapos.Item(i).SlideID for i in range(1, diapos.Count + 1))
        firma = (pres.FullName, ids)
        if firma == self.firma:
            return
        self.firma = firma
        self.videos = {}      # la presentación cambió: volver a buscar videos
        self.generacion += 1
        deck_id = hashlib.sha1(f"{firma}{time.time()}".encode()).hexdigest()[:10]
        ancho, alto = pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight
        total = diapos.Count
        self._publicar(deck={"id": deck_id, "listas": [], "pasos": {}, "proporcion": ancho / alto})
        threading.Thread(target=self._exportar, daemon=True,
                         args=(pres.FullName, deck_id, total, round(ANCHO_IMAGEN * alto / ancho),
                               self.generacion)).start()

    def _exportar(self, nombre_completo, deck_id, total, alto, generacion):
        """Exporta una imagen por diapositiva y por cada clic de animación, en su propio hilo."""
        pythoncom.CoInitialize()
        carpeta = CACHE / deck_id
        carpeta.mkdir(parents=True, exist_ok=True)
        copia = None
        try:
            def abrir_copia():
                app = conectar_powerpoint()
                pres = next(app.Presentations(i) for i in range(1, app.Presentations.Count + 1)
                            if app.Presentations(i).FullName == nombre_completo)
                # Una copia invisible de la presentación, para ocultar formas sin tocar la original
                ruta_copia = carpeta / "copia.pptx"
                pres.SaveCopyAs(str(ruta_copia), PP_GUARDAR_PPTX)
                return app.Presentations.Open(str(ruta_copia), ReadOnly=True, Untitled=False, WithWindow=False)

            def exportar_diapo(n):
                diapo = copia.Slides(n)
                clics, eventos = eventos_animacion(diapo)
                if clics:
                    for paso in range(clics + 1):
                        exportar_paso(diapo, eventos, paso, carpeta / f"{n}_{paso}.png", alto)
                else:
                    diapo.Export(str(carpeta / f"{n}.png"), "PNG", ANCHO_IMAGEN, alto)
                return clics

            copia = reintentar(abrir_copia)
            # Empieza por la diapositiva que se está mostrando, para que lo inmediato esté listo primero
            inicio = min(self.estado["diapo"] or 1, total)
            orden = list(range(inicio, total + 1)) + list(range(1, inicio))
            for n in orden:
                if generacion != self.generacion:
                    return
                clics = reintentar(exportar_diapo, n)
                deck = self.estado["deck"]
                if deck and deck["id"] == deck_id:
                    self._publicar(deck={**deck, "listas": deck["listas"] + [n],
                                         "pasos": {**deck["pasos"], str(n): clics}})
        except Exception as e:
            print(f"No se pudieron exportar las diapositivas: {e}")
        finally:
            if copia is not None:
                try:
                    copia.Close()
                except Exception:
                    pass
            pythoncom.CoUninitialize()

    def _publicar(self, **cambios):
        nuevo = {**self.estado, **cambios}
        if nuevo != self.estado:
            self.estado = nuevo
            self.al_cambiar(nuevo)


class VentanaCapturada:
    """Copia el contenido de la ventana de la presentación con PrintWindow.

    No copia la pantalla: aunque haya otra ventana, un menú o una notificación encima,
    sale solo la diapositiva (con videos en movimiento). Reutiliza los recursos entre cuadros.
    """
    PW_CLIENTE_COMPLETO = 3   # PW_CLIENTONLY | PW_RENDERFULLCONTENT (incluye contenido DirectX, como videos)

    def __init__(self):
        self.clave = None     # (hwnd, ancho, alto) de los recursos actuales
        self.recursos = None

    def soltar(self):
        if self.recursos:
            hwnd, dc, origen, memoria, mapa = self.recursos
            try:
                win32gui.DeleteObject(mapa.GetHandle())
                memoria.DeleteDC()
                origen.DeleteDC()
                win32gui.ReleaseDC(hwnd, dc)
            except Exception:
                pass
        self.clave = self.recursos = None

    def capturar(self, hwnd) -> Image.Image | None:
        if not hwnd or not win32gui.IsWindow(hwnd) or win32gui.IsIconic(hwnd):
            self.soltar()
            return None
        _, _, ancho, alto = win32gui.GetClientRect(hwnd)
        if ancho < 16 or alto < 16:
            return None
        if self.clave != (hwnd, ancho, alto):
            self.soltar()
            dc = win32gui.GetWindowDC(hwnd)
            origen = win32ui.CreateDCFromHandle(dc)
            memoria = origen.CreateCompatibleDC()
            mapa = win32ui.CreateBitmap()
            mapa.CreateCompatibleBitmap(origen, ancho, alto)
            memoria.SelectObject(mapa)
            self.clave, self.recursos = (hwnd, ancho, alto), (hwnd, dc, origen, memoria, mapa)
        memoria, mapa = self.recursos[3], self.recursos[4]
        if not ctypes.windll.user32.PrintWindow(hwnd, memoria.GetSafeHdc(), self.PW_CLIENTE_COMPLETO):
            return None
        return Image.frombuffer("RGB", (ancho, alto), mapa.GetBitmapBits(True), "raw", "BGRX", 0, 1)


class Captura(threading.Thread):
    """Captura la ventana de la presentación como JPEG, solo mientras alguna página la está mirando."""

    def __init__(self, ppt):
        super().__init__(daemon=True)
        self.ppt = ppt
        self.mirando = 0                  # páginas conectadas a /captura
        self.activa = threading.Event()
        self.cuadro: bytes | None = None
        self.numero = 0                   # sube con cada cuadro nuevo

    def sumar(self, n: int):
        self.mirando += n
        if self.mirando > 0:
            self.activa.set()
        else:
            self.activa.clear()
            self.cuadro = None            # que la próxima vez no se vea un cuadro viejo

    def run(self):
        ventana = VentanaCapturada()
        espera = 1 / CUADROS_POR_SEGUNDO
        while True:
            if not self.activa.is_set():
                ventana.soltar()
                self.activa.wait()
            inicio = time.perf_counter()
            try:
                imagen = ventana.capturar(self.ppt.hwnd)
                if imagen:
                    if imagen.width > ANCHO_IMAGEN:
                        imagen = imagen.resize((ANCHO_IMAGEN, round(imagen.height * ANCHO_IMAGEN / imagen.width)),
                                               Image.BILINEAR)
                    salida = io.BytesIO()
                    imagen.save(salida, "JPEG", quality=CALIDAD_JPEG)
                    if self.activa.is_set():
                        self.cuadro = salida.getvalue()
                        self.numero += 1
            except Exception as e:
                print(f"Captura: {e}")
                ventana.soltar()
                time.sleep(0.5)
            time.sleep(max(0.0, espera - (time.perf_counter() - inicio)))


# --- servidor web ------------------------------------------------------------------------------

app = FastAPI()
clientes: set[WebSocket] = set()
bucle: asyncio.AbstractEventLoop | None = None


async def difundir():
    datos = ppt.estado
    for ws in list(clientes):
        try:
            await ws.send_json(datos)
        except Exception:
            clientes.discard(ws)


def al_cambiar(_estado):
    if bucle:
        bucle.call_soon_threadsafe(lambda: asyncio.ensure_future(difundir()))


ppt = PowerPoint(al_cambiar)
captura = Captura(ppt)


@app.on_event("startup")
async def inicio():
    global bucle
    bucle = asyncio.get_running_loop()
    shutil.rmtree(CACHE, ignore_errors=True)
    ppt.start()
    captura.start()


@app.get("/")
async def salida():
    return HTMLResponse((base_dir() / "web" / "salida.html").read_text(encoding="utf-8-sig"))


@app.get("/diapos/{deck_id}/{nombre}.png")
async def diapo(deck_id: str, nombre: str):
    # nombre: "3" (diapositiva sin animaciones) o "3_2" (diapositiva 3 después de 2 clics)
    if not deck_id.isalnum() or not nombre.replace("_", "", 1).isdigit():
        raise HTTPException(404)
    ruta = CACHE / deck_id / f"{nombre}.png"
    if not ruta.is_file():
        raise HTTPException(404)
    return FileResponse(ruta, headers={"Cache-Control": "max-age=86400"})


@app.websocket("/ws")
async def ws(websocket: WebSocket):
    await websocket.accept()
    clientes.add(websocket)
    await websocket.send_json(ppt.estado)
    try:
        while True:
            await websocket.receive_text()   # la página no manda nada; solo mantiene la conexión
    except (WebSocketDisconnect, RuntimeError):
        pass
    finally:
        clientes.discard(websocket)


@app.websocket("/captura")
async def ws_captura(websocket: WebSocket):
    """Manda los cuadros de la captura en vivo (JPEG binario). La página la abre solo cuando la necesita."""
    await websocket.accept()
    captura.sumar(1)
    try:
        enviado = 0
        while True:
            # Manda el último cuadro y espera a que salga antes del siguiente: si la red es lenta, se saltean cuadros
            if captura.numero != enviado and captura.cuadro:
                enviado = captura.numero
                await websocket.send_bytes(captura.cuadro)
            else:
                await asyncio.sleep(0.005)
    except Exception:
        pass   # la página cerró la conexión (volvió a imágenes o se cerró)
    finally:
        captura.sumar(-1)


# --- programa ------------------------------------------------------------------------------------

def puerto_ocupado() -> bool:
    with socket.socket() as s:
        return s.connect_ex(("127.0.0.1", PORT)) == 0


def abrir_salida():
    webbrowser.open(f"http://localhost:{PORT}/")


def copiar_direccion():
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardText(url_salida(), win32clipboard.CF_UNICODETEXT)
    finally:
        win32clipboard.CloseClipboard()


def redirigir_salida():
    """Sin consola (el .exe) no hay dónde imprimir: los mensajes van a un archivo de registro."""
    if sys.stdout is None or sys.stderr is None:
        REGISTRO.parent.mkdir(parents=True, exist_ok=True)
        archivo = open(REGISTRO, "a", encoding="utf-8", buffering=1)
        sys.stdout = sys.stderr = archivo


def asegurar_firewall() -> bool:
    """Crea (una sola vez) la regla del firewall que deja entrar a la PC del stream. Pide permiso de administrador."""
    if os.environ.get("PPT_EN_VIVO_SIN_FIREWALL"):
        return True
    programa = sys.executable

    def regla_correcta():
        salida = subprocess.run(["netsh", "advfirewall", "firewall", "show", "rule", f"name={REGLA_FIREWALL}", "verbose"],
                                capture_output=True, encoding="oem", errors="replace",
                                creationflags=subprocess.CREATE_NO_WINDOW).stdout
        return programa.lower() in salida.lower()

    if regla_correcta():
        return True
    comando = (f'/c netsh advfirewall firewall delete rule name="{REGLA_FIREWALL}" & '
               f'netsh advfirewall firewall add rule name="{REGLA_FIREWALL}" dir=in action=allow '
               f'program="{programa}" enable=yes profile=any')
    try:
        proceso = shell.ShellExecuteEx(fMask=shellcon.SEE_MASK_NOCLOSEPROCESS, lpVerb="runas",
                                       lpFile="cmd.exe", lpParameters=comando, nShow=win32con.SW_HIDE)
        win32event.WaitForSingleObject(proceso["hProcess"], 60_000)
    except pywintypes.error:
        return False   # el usuario no dio permiso de administrador
    return regla_correcta()


def icono_bandeja(servidor: uvicorn.Server, firewall_ok: bool):
    imagen = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
    dibujo = ImageDraw.Draw(imagen)
    dibujo.rounded_rectangle((2, 10, 62, 54), radius=8, fill=(220, 38, 38))
    dibujo.ellipse((22, 22, 42, 42), fill="white")

    def salir(icono, _):
        servidor.should_exit = True
        icono.stop()

    def elegir(modo):
        def accion(*_):
            ajustes["modo"] = modo
            guardar_ajustes()
            ppt.recalcular()
        return accion

    def item_modo(modo):
        return pystray.MenuItem(MODOS[modo], elegir(modo), radio=True,
                                checked=lambda _: ajustes["modo"] == modo)

    menu = pystray.Menu(
        pystray.MenuItem(lambda _: url_salida(), None, enabled=False),
        pystray.Menu.SEPARATOR,
        item_modo("auto"),
        item_modo("imagenes"),
        item_modo("captura"),
        pystray.Menu.SEPARATOR,
        pystray.MenuItem("Copiar dirección (para OBS / vMix)", lambda *_: copiar_direccion(), default=True),
        pystray.MenuItem("Ver la salida en este navegador", lambda *_: abrir_salida()),
        pystray.MenuItem("Firewall sin permiso: otras PCs no van a poder entrar", None, enabled=False,
                         visible=not firewall_ok),
        pystray.MenuItem("Salir", salir),
    )
    pystray.Icon("PPTenVivo", imagen, f"PPT en Vivo — {url_salida()}", menu).run()


def main():
    if puerto_ocupado():   # ya está abierto: solo mostrar la salida
        abrir_salida()
        return
    redirigir_salida()
    firewall_ok = asegurar_firewall()
    print(f"{time.strftime('%Y-%m-%d %H:%M')}  PPT en Vivo en {url_salida()}")
    servidor = uvicorn.Server(uvicorn.Config(app, host="0.0.0.0", port=PORT, log_level="warning", log_config=None))
    threading.Thread(target=servidor.run, daemon=True).start()
    icono_bandeja(servidor, firewall_ok)
    os._exit(0)


if __name__ == "__main__":
    main()
