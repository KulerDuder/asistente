import ctypes
import io
import json
import math
import os
import queue
import re
import struct
import threading
import time
import tkinter as tk
from tkinter import ttk
import urllib.parse
import urllib.request
import wave
import winsound
import zipfile
from collections import deque

import ollama
import sounddevice as sd
import vosk

try:
    import pythoncom
    import win32com.client
    TIENE_SAPI_DIRECTO = True
except ImportError:
    TIENE_SAPI_DIRECTO = False
    import pyttsx3

# cv2 / Pillow / DDGS se importan de forma perezosa dentro de cada función:
# son pesados y en equipos pequeños (N150, 8 GB) no deben costar al arrancar
# ni ocupar RAM si no se usa esa función.

# --- CONFIGURACIÓN ---
NOMBRE_ASISTENTE = "martina"
CIUDAD_POR_DEFECTO = "Elche"           # Ciudad usada si preguntas "¿qué tiempo hace hoy?" sin decir dónde

# Variantes fonéticas que el modelo pequeño de Vosk suele transcribir al decir "Martina"
ALIAS_ACTIVACION = ["martina", "marina", "martín", "martin", "máquina", "maquina", "cantina"]

# Correcciones automáticas para palabras que Vosk suele transcribir mal
CORRECCIONES_VOZ = {
    r"\bel che\b": "elche",
    r"\bla elche\b": "elche",
    r"\bquienes\b": "quién es",
}

MODELO_TEXTO = "qwen2.5:3b"            # En la Chuwi usa "qwen2.5:1.5b" para ahorrar RAM
MODELO_VISION = "qwen2.5vl:3b"         # Alternativa ultraligera: "moondream"
KEEP_ALIVE_MODELO = "30m"              # Mantener el modelo en RAM: recargarlo es muy lento en un N150
HOST_OLLAMA = "http://localhost:11434" # Cambia por la IP de tu PC si quieres usarla en red
INDICE_CAMARA = 0                      # 0 suele ser la cámara principal (o frontal en tablet)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RUTA_MODELO_VOSK = os.path.join(BASE_DIR, "model_es")
URL_MODELO_VOSK = "https://alphacephei.com/vosk/models/vosk-model-small-es-0.42.zip"
SAMPLE_RATE = 16000
NUM_BARRAS_ONDA = 64

# --- MALLA DEL AVATAR (CUERPO Y CARA) ---
COLOR_NEON = "#00ff41"
COLOR_NEON_OSCURO = "#00c853"
ANCHO_MALLA = 458
ALTO_MALLA = 270
RELLENOS_MALLA = ["#000f05", "#001a08", "#002610", "#003511", "#001207", "#00200d"]

cliente_ollama = ollama.Client(host=HOST_OLLAMA)


def _ram_total_gb() -> float:
    class _MEMORYSTATUSEX(ctypes.Structure):
        _fields_ = [
            ("dwLength", ctypes.c_uint32), ("dwMemoryLoad", ctypes.c_uint32),
            ("ullTotalPhys", ctypes.c_uint64), ("ullAvailPhys", ctypes.c_uint64),
            ("ullTotalPageFile", ctypes.c_uint64), ("ullAvailPageFile", ctypes.c_uint64),
            ("ullTotalVirtual", ctypes.c_uint64), ("ullAvailVirtual", ctypes.c_uint64),
            ("ullAvailExtendedVirtual", ctypes.c_uint64),
        ]

    try:
        estado = _MEMORYSTATUSEX()
        estado.dwLength = ctypes.sizeof(_MEMORYSTATUSEX)
        if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(estado)):
            return estado.ullTotalPhys / (1024 ** 3)
    except Exception:
        pass
    return 16.0


def _seleccionar_modelos_ligeros():
    """Con <=8 GB prefiere los modelos ligeros si están instalados en Ollama."""
    global MODELO_TEXTO, MODELO_VISION
    try:
        instalados = {m.model for m in cliente_ollama.list().models}
    except Exception:
        return
    # Ollama guarda muchos modelos como "moondream:latest": comparar sin esa etiqueta
    def _sin_latest(nombre: str) -> str:
        return nombre[:-7] if nombre.endswith(":latest") else nombre

    por_nombre = {_sin_latest(n): n for n in instalados}

    def _elegir(prefs, actual):
        for p in prefs:
            if _sin_latest(p) in por_nombre:
                return por_nombre[_sin_latest(p)]
        return actual

    ligero = _ram_total_gb() <= 8.5
    prefs_texto = ["qwen2.5:1.5b", "qwen2.5:3b"] if ligero else ["qwen2.5:3b", "qwen2.5:1.5b"]
    prefs_vision = ["moondream", "qwen2.5vl:3b"] if ligero else ["qwen2.5vl:3b", "moondream"]
    MODELO_TEXTO = _elegir(prefs_texto, MODELO_TEXTO)
    MODELO_VISION = _elegir(prefs_vision, MODELO_VISION)


_seleccionar_modelos_ligeros()
cola_voz = queue.Queue()
hablando_event = threading.Event()
alarma_sonando = threading.Event()
procesando_event = threading.Event()  # Evita encolar ordenes al LLM en equipos lentos
reiniciar_micro_event = threading.Event()

microfono_seleccionado_idx = None
voz_seleccionada_idx = 0
timer_actual = None
fin_alarma_ts = 0.0


# --- 1. DETECCIÓN DE MICRÓFONOS, VOCES Y LIMPIEZA DE TEXTO ---
def obtener_microfonos() -> list[tuple[int, str]]:
    dispositivos = sd.query_devices()
    host_default = sd.default.hostapi
    micros = []

    for idx, dev in enumerate(dispositivos):
        if dev["max_input_channels"] > 0 and dev["hostapi"] == host_default:
            micros.append((idx, f"{idx}: {dev['name']}"))

    if not micros:
        for idx, dev in enumerate(dispositivos):
            if dev["max_input_channels"] > 0:
                micros.append((idx, f"{idx}: {dev['name']}"))

    return micros


def obtener_voces_windows() -> list[tuple[int, str]]:
    voces_lista = []
    if TIENE_SAPI_DIRECTO:
        pythoncom.CoInitialize()
        try:
            speaker = win32com.client.Dispatch("SAPI.SpVoice")
            voces = speaker.GetVoices()
            for i in range(voces.Count):
                desc = voces.Item(i).GetDescription()
                voces_lista.append((i, desc))
        finally:
            pythoncom.CoUninitialize()
    else:
        eng = pyttsx3.init()
        for i, v in enumerate(eng.getProperty("voices")):
            voces_lista.append((i, v.name))
    return voces_lista


def normalizar_transcripcion(texto: str) -> str:
    """Corrige errores fonéticos conocidos del reconocedor offline."""
    resultado = texto
    for patron, reemplazo in CORRECCIONES_VOZ.items():
        resultado = re.sub(patron, reemplazo, resultado, flags=re.IGNORECASE)
    return resultado


def limpiar_texto_para_voz(texto: str) -> str:
    """Elimina URLs, emojis y símbolos markdown para que la voz suene limpia."""
    texto = re.sub(r"https?://\S+", "", texto)
    texto = re.sub(r"[*_#`~>•\[\]()]+", " ", texto)
    texto = "".join(c for c in texto if ord(c) <= 0xFFFF)
    return re.sub(r"\s+", " ", texto).strip()


def extraer_orden_activacion(texto: str, exigir_nombre: bool) -> tuple[bool, str]:
    """Comprueba si el texto activa a Martina y devuelve (activada, orden_limpia)."""
    if not exigir_nombre:
        for alias in ALIAS_ACTIVACION:
            if alias in texto:
                resto = texto.split(alias, 1)[1].strip(" ,.")
                return True, resto
        return True, texto.strip(" ,.")

    for alias in ALIAS_ACTIVACION:
        if alias in texto:
            resto = texto.split(alias, 1)[1].strip(" ,.")
            return True, resto

    return False, ""


# --- 2. GENERADOR DE SONIDO DE ALARMA EN MEMORIA ---
def crear_wav_alarma() -> bytes:
    buffer = io.BytesIO()
    duracion = 1.0
    num_muestras = int(SAMPLE_RATE * duracion)

    with wave.open(buffer, "wb") as wav:
        wav.setnchannels(1)
        wav.setsampwidth(2)
        wav.setframerate(SAMPLE_RATE)

        datos = bytearray()
        for i in range(num_muestras):
            t = i / SAMPLE_RATE
            if (0.0 <= t < 0.18) or (0.25 <= t < 0.43):
                frecuencia = 1350 if t < 0.2 else 1650
                muestra = int(28000 * math.sin(2 * math.pi * frecuencia * t))
            else:
                muestra = 0
            datos.extend(struct.pack("<h", muestra))

        wav.writeframes(datos)
    return buffer.getvalue()


SONIDO_ALARMA = crear_wav_alarma()


# --- 3. CAPTURA DE IMAGEN (CÁMARA Y PANTALLA) ---
def capturar_camara_bytes() -> bytes:
    try:
        import cv2
    except ImportError:
        raise RuntimeError("Falta instalar 'opencv-python' (pip install opencv-python).")

    cap = cv2.VideoCapture(INDICE_CAMARA, cv2.CAP_DSHOW)
    if not cap.isOpened():
        cap = cv2.VideoCapture(INDICE_CAMARA)
    if not cap.isOpened():
        raise RuntimeError("No se detectó ninguna cámara disponible.")

    try:
        frame = None
        for _ in range(6):
            ret, temp = cap.read()
            if ret:
                frame = temp
            time.sleep(0.05)

        if frame is None:
            raise RuntimeError("No se pudo obtener imagen de la cámara.")

        alto, ancho = frame.shape[:2]
        if ancho > 640:
            escala = 640 / ancho
            frame = cv2.resize(frame, (640, int(alto * escala)))

        ok, buffer = cv2.imencode(".jpg", frame, [int(cv2.IMWRITE_JPEG_QUALITY), 80])
        if not ok:
            raise RuntimeError("Error al codificar la foto de la cámara.")
        return buffer.tobytes()
    finally:
        cap.release()


def capturar_pantalla_bytes() -> bytes:
    try:
        from PIL import ImageGrab
    except ImportError:
        raise RuntimeError("Falta instalar 'pillow' (pip install pillow).")

    captura = ImageGrab.grab()
    captura.thumbnail((800, 800))
    buffer = io.BytesIO()
    captura.save(buffer, format="JPEG", quality=80)
    return buffer.getvalue()


# --- 4A. MALLA TRIANGULAR DEL AVATAR (CUERPO Y CARA) ---
def _triangular_filas(filas, vertices, triangulos):
    """Triangula dos filas de puntos consecutivas (x ordenadas)."""
    for f in range(len(filas) - 1):
        arriba, abajo = filas[f], filas[f + 1]
        if not arriba or not abajo:
            continue
        i = j = 0
        while i < len(arriba) or j < len(abajo):
            if i >= len(arriba) - 1 and j >= len(abajo) - 1:
                break
            if j >= len(abajo) - 1 or (
                i < len(arriba) - 1
                and vertices[arriba[i + 1]][0] < vertices[abajo[j + 1]][0]
            ):
                triangulos.append((arriba[i], arriba[i + 1], abajo[j]))
                i += 1
            elif i >= len(arriba) - 1 or (
                j < len(abajo) - 1
                and vertices[abajo[j + 1]][0] <= vertices[arriba[i + 1]][0]
            ):
                triangulos.append((arriba[i], abajo[j + 1], abajo[j]))
                j += 1
            else:
                break


def _jitter(idx: int, origen: float) -> float:
    """Desplazamiento irregular pero determinista para una malla low-poly."""
    return math.sin(idx * 12.9898 + origen) * 3.0


def _malla_poligono(poligono, region, paso_x, paso_y):
    vertices, triangulos, filas = [], [], []
    y_min = min(p[1] for p in poligono)
    y_max = max(p[1] for p in poligono)
    idx = 0
    y = y_min + paso_y * 0.5
    while y < y_max:
        cortes = []
        for k in range(len(poligono)):
            x1, y1 = poligono[k]
            x2, y2 = poligono[(k + 1) % len(poligono)]
            if (y1 <= y < y2) or (y2 <= y < y1):
                cortes.append(x1 + (y - y1) * (x2 - x1) / (y2 - y1))
        if len(cortes) >= 2:
            x_ini, x_fin = min(cortes), max(cortes)
            fila = []
            x = x_ini + paso_x * 0.5
            while x < x_fin:
                vertices.append((x, y, region))
                fila.append(len(vertices) - 1)
                x += paso_x
            # Puntos interiores con ligera irregularidad
            for n in fila[1:-1]:
                vx, vy, r = vertices[n]
                vertices[n] = (vx + _jitter(n, 1.7), vy + _jitter(n, 4.2) * 0.7, r)
            if fila:
                filas.append(fila)
            idx += 1
        y += paso_y
    _triangular_filas(filas, vertices, triangulos)
    return vertices, triangulos


def _malla_elipse(cx, cy, rx, ry, region, paso_x, paso_y):
    vertices, triangulos, filas = [], [], []
    y = cy - ry + paso_y * 0.5
    while y < cy + ry:
        dx = rx * math.sqrt(max(0.0, 1.0 - ((y - cy) / ry) ** 2))
        fila = []
        x = cx - dx + paso_x * 0.5
        while x < cx + dx:
            vertices.append((x, y, region))
            fila.append(len(vertices) - 1)
            x += paso_x
        for n in fila[1:-1]:
            vx, vy, r = vertices[n]
            vertices[n] = (vx + _jitter(n, 8.1), vy + _jitter(n, 2.9) * 0.7, r)
        if fila:
            filas.append(fila)
        y += paso_y
    _triangular_filas(filas, vertices, triangulos)
    return vertices, triangulos


def crear_malla_cuerpo():
    """Devuelve (vertices, triangulos, contornos) del avatar cuerpo+cara."""
    cx = ANCHO_MALLA / 2
    torso = [
        (cx - 18, 132), (cx + 18, 132), (cx + 29, 168), (cx + 101, 184),
        (cx + 83, 228), (cx + 71, 262), (cx - 71, 262), (cx - 83, 228),
        (cx - 101, 184), (cx - 29, 168),
    ]
    brazo_izq = [
        (cx - 95, 180), (cx - 125, 198), (cx - 137, 260),
        (cx - 109, 266), (cx - 85, 210), (cx - 75, 192),
    ]
    brazo_der = [(ANCHO_MALLA - x, y) for x, y in brazo_izq]
    vertices, triangulos = [], []
    for poligono, region, px, py in (
        (torso, "torso", 20, 18),
        (brazo_izq, "brazo_izq", 17, 16),
        (brazo_der, "brazo_der", 17, 16),
    ):
        v, t = _malla_poligono(poligono, region, px, py)
        base = len(vertices)
        vertices.extend(v)
        triangulos.extend((a + base, b + base, c + base) for a, b, c in t)
    v, t = _malla_elipse(cx, 78, 54, 66, "cabeza", 16, 15)
    base = len(vertices)
    vertices.extend(v)
    triangulos.extend((a + base, b + base, c + base) for a, b, c in t)
    contornos = [
        ("cabeza", [(cx + 54 * math.cos(i * math.pi / 14), 78 + 66 * math.sin(i * math.pi / 14)) for i in range(28)]),
        ("torso", torso),
        ("brazo_izq", brazo_izq),
        ("brazo_der", brazo_der),
    ]
    return vertices, triangulos, contornos


# --- 4. INTERFAZ GRÁFICA (TKINTER) ---
class InterfazMartina:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Asistente Martina")
        self.root.configure(bg="#000000")
        self.root.resizable(True, True)
        self.root.minsize(430, 520)
        # Tamaño inicial adaptado a la pantalla (tablet en horizontal incluida)
        ancho_pant = self.root.winfo_screenwidth()
        alto_pant = self.root.winfo_screenheight()
        ancho_ini = min(1180, max(460, int(ancho_pant * 0.96)))
        alto_ini = min(950, max(540, int(alto_pant * 0.94)))
        self.root.geometry(f"{ancho_ini}x{alto_ini}")
        self._resize_job = None
        self._modo_doble = None
        self._categoria_altura = None
        self.root.bind("<Configure>", self._al_redimensionar)

        self.niveles_onda = [0.02] * NUM_BARRAS_ONDA
        self.buffer_onda = deque(maxlen=8192)
        self.ganancia_onda = 1.0
        self._onda_version = 0
        self._onda_dibujada = -1
        self._onda_tamano = None
        self.malla_vertices, self.malla_triangulos, self.malla_contornos = crear_malla_cuerpo()
        self.nivel_malla = 0.0
        self.micros_disponibles = obtener_microfonos()
        self.voces_disponibles = obtener_voces_windows()
        self.exigir_palabra_clave = tk.BooleanVar(value=True)

        # Cabecera fija + dos contenedores de layout (1 columna / 2 columnas)
        self.frame_superior = tk.Frame(root, bg="#000000")
        self.frame_superior.pack(fill="x", pady=(10, 4))
        self.body = tk.Frame(root, bg="#000000")
        self.body.pack(fill="both", expand=True)
        self.col_izquierda = tk.Frame(self.body, bg="#000000")
        self.col_derecha = tk.Frame(self.body, bg="#000000")
        self.separador = tk.Frame(self.body, bg=COLOR_NEON_OSCURO, width=2)

        self.lbl_estado = tk.Label(
            self.frame_superior,
            text="● Iniciando...",
            font=("Segoe UI", 11, "bold"),
            fg="#facc15",
            bg="#000000",
        )
        self.lbl_estado.pack(pady=(2, 2))

        # Selector de micrófono
        frame_micro = tk.Frame(self.col_izquierda, bg="#000000")
        frame_micro.pack(fill="x", padx=16, pady=(0, 6))

        tk.Label(
            frame_micro,
            text="Micrófono:",
            font=("Segoe UI", 9, "bold"),
            fg="#6ee7a0",
            bg="#000000",
            width=9,
            anchor="w",
        ).pack(side="left")

        self.combo_micro = ttk.Combobox(
            frame_micro,
            state="readonly",
            font=("Segoe UI", 9),
            values=[nombre for _, nombre in self.micros_disponibles],
        )
        self.combo_micro.pack(side="left", fill="x", expand=True)
        self.combo_micro.bind("<<ComboboxSelected>>", self.al_cambiar_microfono)
        self._seleccionar_micro_inicial()

        # Selector de voz + botón de prueba
        frame_voz = tk.Frame(self.col_izquierda, bg="#000000")
        frame_voz.pack(fill="x", padx=16, pady=(0, 6))

        tk.Label(
            frame_voz,
            text="Voz IA:",
            font=("Segoe UI", 9, "bold"),
            fg="#6ee7a0",
            bg="#000000",
            width=9,
            anchor="w",
        ).pack(side="left")

        self.combo_voz = ttk.Combobox(
            frame_voz,
            state="readonly",
            font=("Segoe UI", 9),
            values=[nombre for _, nombre in self.voces_disponibles],
        )
        self.combo_voz.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.combo_voz.bind("<<ComboboxSelected>>", self.al_cambiar_voz)
        self._seleccionar_voz_inicial()

        self.btn_test_voz = tk.Button(
            frame_voz,
            text="Probar voz",
            font=("Segoe UI", 8, "bold"),
            fg="#e4e4e7",
            bg="#27272a",
            relief="flat",
            command=lambda: hablar("Hola, soy Martina. Lista para buscar en internet, mirar o poner alarmas."),
            padx=8,
            pady=2,
        )
        self.btn_test_voz.pack(side="right")

        # Opción de palabra clave
        frame_opts = tk.Frame(self.col_izquierda, bg="#000000")
        frame_opts.pack(fill="x", padx=16, pady=(0, 6))

        self.chk_wake = tk.Checkbutton(
            frame_opts,
            text='Exigir decir "Oye Martina" (desmarca = hablar libre)',
            variable=self.exigir_palabra_clave,
            font=("Segoe UI", 9),
            fg="#b8ffd0",
            bg="#000000",
            selectcolor="#001207",
            activebackground="#18181b",
            activeforeground="#ffffff",
            command=self.al_cambiar_modo_escucha,
        )
        self.chk_wake.pack(side="left")

        # Desplegables para elegir modelo normal y modelo de visión (desde Ollama)
        frame_modelos = tk.Frame(self.col_izquierda, bg="#000000")
        for texto_etiqueta, nombre_combo, handler in (
            ("Modelo normal:", "combo_modelo_texto", self.al_cambiar_modelo_texto),
            ("Modelo visión:", "combo_modelo_vision", self.al_cambiar_modelo_vision),
        ):
            fila_modelo = tk.Frame(frame_modelos, bg="#000000")
            fila_modelo.pack(fill="x", pady=(0, 4))
            tk.Label(
                fila_modelo,
                text=texto_etiqueta,
                font=("Segoe UI", 9, "bold"),
                fg="#6ee7a0",
                bg="#000000",
                width=14,
                anchor="w",
            ).pack(side="left")
            combo_modelo = ttk.Combobox(fila_modelo, state="readonly", font=("Segoe UI", 9))
            combo_modelo.pack(side="left", fill="x", expand=True)
            combo_modelo.bind("<<ComboboxSelected>>", handler)
            setattr(self, nombre_combo, combo_modelo)
        self._rellenar_combo_modelos()

        # Avatar: cuerpo y cara con malla de triángulos neón sobre negro
        self.canvas_malla = tk.Canvas(
            self.col_izquierda,
            width=ANCHO_MALLA,
            height=ALTO_MALLA,
            bg="#000000",
            highlightthickness=1,
            highlightbackground=COLOR_NEON_OSCURO,
        )

        # Visualizador de ondas
        self.canvas_ondas = tk.Canvas(
            self.col_izquierda,
            height=112,
            bg="#000000",
            highlightthickness=1,
            highlightbackground=COLOR_NEON_OSCURO,
        )

        # Reloj de cuenta atrás
        self.lbl_timer = tk.Label(
            self.col_izquierda,
            text="--:--",
            font=("Consolas", 32, "bold"),
            fg="#e4e4e7",
            bg="#000000",
            width=10,
            pady=6,
        )

        self.btn_parar = tk.Button(
            self.col_izquierda,
            text="DETENER ALARMA",
            font=("Segoe UI", 10, "bold"),
            fg="#ffffff",
            bg="#3f3f46",
            activebackground="#dc2626",
            activeforeground="#ffffff",
            relief="flat",
            state="disabled",
            command=self.parar_alarma_ui,
            padx=16,
            pady=8,
        )

        # Historial de conversación (con scroll vertical)
        self.frame_chat = tk.Frame(self.col_derecha, bg="#000000")
        self.log = tk.Text(
            self.frame_chat,
            font=("Segoe UI", 10),
            fg="#eaffef",
            bg="#000000",
            relief="flat",
            highlightthickness=1,
            highlightbackground=COLOR_NEON_OSCURO,
            wrap="word",
            height=4,
            padx=10,
            pady=10,
            state="disabled",
        )
        self.scroll_log = tk.Scrollbar(
            self.frame_chat,
            orient="vertical",
            width=16,
            bg="#001207",
            troughcolor="#000000",
            activebackground=COLOR_NEON_OSCURO,
            relief="flat",
            command=self.log.yview,
        )
        self.log.configure(yscrollcommand=self.scroll_log.set)
        self.log.pack(side="left", fill="both", expand=True)
        self.scroll_log.pack(side="right", fill="y")
        self.log.bind(
            "<MouseWheel>",
            lambda e: self.log.yview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units"),
        )

        # Entrada manual por texto
        frame_input = tk.Frame(self.col_derecha, bg="#000000")

        self.entry_texto = tk.Entry(
            frame_input,
            font=("Segoe UI", 10),
            fg="#eaffef",
            bg="#001207",
            insertbackground="#00ff41",
            relief="flat",
        )
        self.entry_texto.pack(side="left", fill="x", expand=True, ipady=9, padx=(0, 8))
        self.entry_texto.bind("<Return>", self.enviar_texto_manual)

        self.btn_enviar = tk.Button(
            frame_input,
            text="Enviar",
            font=("Segoe UI", 10, "bold"),
            fg="#18181b",
            bg="#38bdf8",
            relief="flat",
            command=self.enviar_texto_manual,
            padx=14,
            pady=7,
        )
        self.btn_enviar.pack(side="right")

        self._bloques_izquierda = [
            frame_micro, frame_voz, frame_opts, frame_modelos,
            self.canvas_malla, self.canvas_ondas, self.lbl_timer, self.btn_parar,
        ]
        self._bloques_chat = [self.frame_chat, frame_input]
        self._aplicar_layout(forzar=True)

        self.root.protocol("WM_DELETE_WINDOW", self.cerrar_app)
        self.actualizar_reloj()
        self.dibujar_ondas()
        self.dibujar_malla()

    def _al_redimensionar(self, event=None):
        if event is not None and event.widget is not self.root:
            return
        if self._resize_job:
            try:
                self.root.after_cancel(self._resize_job)
            except tk.TclError:
                pass
        self._resize_job = self.root.after(120, self._aplicar_layout_diferido)

    def _aplicar_layout_diferido(self):
        self._resize_job = None
        self._aplicar_layout()

    def _aplicar_layout(self, forzar: bool = False):
        """1 columna si es estrecho; 2 columnas (controles | chat) si es ancho."""
        ancho_v = self.root.winfo_width()
        alto_v = self.root.winfo_height()
        if ancho_v <= 1 or alto_v <= 1:
            return
        doble = ancho_v >= 780
        # Alto del avatar: mantener la proporción 458x270 sin exceder el alto útil
        ancho_malla = 360 if doble else max(300, ancho_v - 32)
        alto_ideal = int(ancho_malla * ALTO_MALLA / ANCHO_MALLA)
        if alto_v < 600:
            tope_alto, alto_ondas = 160, 56
        elif alto_v < 760:
            tope_alto, alto_ondas = 225, 72
        elif alto_v < 900:
            tope_alto, alto_ondas = 270, 88
        else:
            tope_alto, alto_ondas = 270, 112
        categoria = (min(alto_ideal, tope_alto), alto_ondas)
        if not forzar and doble == self._modo_doble and categoria == self._categoria_altura:
            return
        self._modo_doble = doble
        self._categoria_altura = categoria
        self.canvas_malla.configure(width=360 if doble else ANCHO_MALLA, height=categoria[0])
        self.canvas_ondas.configure(height=categoria[1])

        f_micro, f_voz, f_opts, f_modelos, can_malla, can_ondas, lbl_timer, btn_parar = self._bloques_izquierda
        f_chat, f_input = self._bloques_chat
        for bloque in self._bloques_izquierda + self._bloques_chat:
            try:
                bloque.pack_forget()
            except tk.TclError:
                pass

        if doble:
            self.body.columnconfigure(0, weight=0, minsize=384)
            self.body.columnconfigure(1, weight=0, minsize=0)
            self.body.columnconfigure(2, weight=1, minsize=0)
            self.body.rowconfigure(0, weight=1)
            self.body.rowconfigure(1, weight=0)
            self.col_izquierda.grid(row=0, column=0, sticky="nsew")
            self.separador.grid(row=0, column=1, sticky="nsew", padx=(4, 4))
            self.col_derecha.grid(row=0, column=2, sticky="nsew")
            f_micro.pack(in_=self.col_izquierda, fill="x", padx=(12, 10), pady=(8, 6))
            f_voz.pack(in_=self.col_izquierda, fill="x", padx=(12, 10), pady=(0, 6))
            f_opts.pack(in_=self.col_izquierda, fill="x", padx=(12, 10), pady=(0, 6))
            f_modelos.pack(in_=self.col_izquierda, fill="x", padx=(12, 10), pady=(0, 6))
            can_malla.pack(in_=self.col_izquierda, fill="x", padx=(12, 10), pady=(0, 6))
            can_ondas.pack(in_=self.col_izquierda, fill="x", padx=(12, 10), pady=(0, 6))
            lbl_timer.pack(in_=self.col_izquierda, fill="x", pady=(2, 2))
            btn_parar.pack(in_=self.col_izquierda, fill="x", padx=(12, 10), pady=(4, 8))
            f_chat.pack(in_=self.col_derecha, fill="both", expand=True, padx=(10, 8), pady=(10, 8))
            f_input.pack(in_=self.col_derecha, fill="x", padx=(10, 8), pady=(0, 10))
        else:
            self.body.columnconfigure(0, weight=1, minsize=0)
            self.body.columnconfigure(1, weight=0, minsize=0)
            self.body.columnconfigure(2, weight=0, minsize=0)
            self.body.rowconfigure(0, weight=0)
            self.body.rowconfigure(1, weight=1)
            self.col_izquierda.grid(row=0, column=0, sticky="nsew")
            self.separador.grid_forget()
            self.col_derecha.grid(row=1, column=0, sticky="nsew")
            f_micro.pack(fill="x", padx=16, pady=(4, 6))
            f_voz.pack(fill="x", padx=16, pady=(0, 6))
            f_opts.pack(fill="x", padx=16, pady=(0, 6))
            f_modelos.pack(fill="x", padx=16, pady=(0, 6))
            can_malla.pack(fill="x", padx=16, pady=(0, 8))
            can_ondas.pack(fill="x", padx=16, pady=(0, 8))
            lbl_timer.pack(pady=(2, 2))
            btn_parar.pack(pady=(2, 8))
            f_chat.pack(fill="both", expand=True, padx=16, pady=(0, 8))
            f_input.pack(fill="x", padx=16, pady=(0, 12))

    def texto_estado_escucha(self) -> str:
        if self.exigir_palabra_clave.get():
            return f'● Escuchando ("Oye {NOMBRE_ASISTENTE}...")'
        return "● Escucha directa activa (habla libremente)"

    def _modelos_instalados(self) -> list[str]:
        try:
            return sorted({m.model for m in cliente_ollama.list().models})
        except Exception:
            return []

    def _rellenar_combo_modelos(self):
        instalados = self._modelos_instalados()
        for combo, actual in (
            (self.combo_modelo_texto, MODELO_TEXTO),
            (self.combo_modelo_vision, MODELO_VISION),
        ):
            valores = instalados or [actual]
            if actual not in valores:
                valores = [actual, *valores]
            combo.configure(values=valores)
            combo.set(actual)

    def al_cambiar_modelo_texto(self, event=None):
        global MODELO_TEXTO
        valor = self.combo_modelo_texto.get().strip()
        if valor and valor != MODELO_TEXTO:
            MODELO_TEXTO = valor
            self.escribir_log("Sistema", f"Modelo normal cambiado a -> {valor} (siguiente orden)")

    def al_cambiar_modelo_vision(self, event=None):
        global MODELO_VISION
        valor = self.combo_modelo_vision.get().strip()
        if valor and valor != MODELO_VISION:
            MODELO_VISION = valor
            self.escribir_log("Sistema", f"Modelo de visión cambiado a -> {valor} (siguiente uso de cámara/pantalla)")

    def al_cambiar_modo_escucha(self):
        if not hablando_event.is_set() and not alarma_sonando.is_set():
            self.cambiar_estado(self.texto_estado_escucha(), "#4ade80")

    def _seleccionar_micro_inicial(self):
        global microfono_seleccionado_idx
        if not self.micros_disponibles:
            return

        default_in = sd.default.device[0]
        pos_elegida = 0
        for i, (idx, _) in enumerate(self.micros_disponibles):
            if idx == default_in:
                pos_elegida = i
                break

        self.combo_micro.current(pos_elegida)
        microfono_seleccionado_idx = self.micros_disponibles[pos_elegida][0]

    def _seleccionar_voz_inicial(self):
        global voz_seleccionada_idx
        if not self.voces_disponibles:
            return

        pos_elegida = 0
        for i, (_, nombre) in enumerate(self.voces_disponibles):
            n = nombre.lower()
            if "spanish" in n or "español" in n or "helena" in n or "laura" in n or "sabina" in n:
                pos_elegida = i
                break

        self.combo_voz.current(pos_elegida)
        voz_seleccionada_idx = self.voces_disponibles[pos_elegida][0]

    def al_cambiar_microfono(self, event=None):
        global microfono_seleccionado_idx
        pos = self.combo_micro.current()
        if 0 <= pos < len(self.micros_disponibles):
            idx, nombre = self.micros_disponibles[pos]
            microfono_seleccionado_idx = idx
            self.niveles_onda = [0.02] * NUM_BARRAS_ONDA
            self.escribir_log("Sistema", f"Micrófono cambiado a -> {nombre}")
            reiniciar_micro_event.set()

    def al_cambiar_voz(self, event=None):
        global voz_seleccionada_idx
        pos = self.combo_voz.current()
        if 0 <= pos < len(self.voces_disponibles):
            idx, nombre = self.voces_disponibles[pos]
            voz_seleccionada_idx = idx
            hablar(f"Voz cambiada a {nombre.split('-')[0].strip()}.")

    def actualizar_datos_onda(self, indata: bytes):
        num_muestras = len(indata) // 2
        if num_muestras <= 0:
            return
        try:
            muestras = struct.unpack(f"<{num_muestras}h", indata[: num_muestras * 2])
        except struct.error:
            return
        # Búfer circular con el audio real para dibujar la forma de onda
        self.buffer_onda.extend(muestras)
        self._onda_version += 1
        # Niveles por barra usando el PICO de cada segmento (antes se tomaba
        # una sola muestra y se perdían los picos de la voz)
        if num_muestras < NUM_BARRAS_ONDA:
            return
        paso = num_muestras // NUM_BARRAS_ONDA
        nuevos = []
        for i in range(NUM_BARRAS_ONDA):
            segmento = muestras[i * paso:(i + 1) * paso]
            pico = max(abs(m) for m in segmento) / 32768.0 if segmento else 0.0
            nuevos.append(min(1.0, pico * 1.6))
        self.niveles_onda = nuevos

    def _transformar_punto(self, x, y, region, t):
        cx = ANCHO_MALLA / 2
        if region == "cabeza":
            ang = math.sin(t * 0.7) * 0.045
            if hablando_event.is_set():
                ang += math.sin(t * 9.0) * 0.012
            px, py = cx, 138
            c, s = math.cos(ang), math.sin(ang)
            return (
                px + (x - px) * c - (y - py) * s,
                py + (x - px) * s + (y - py) * c + math.sin(t * 1.7) * 2,
            )
        if region in ("brazo_izq", "brazo_der"):
            sx = cx - 95 if region == "brazo_izq" else cx + 95
            ang = math.sin(t * 1.3) * (0.035 if region == "brazo_izq" else -0.035)
            c, s = math.cos(ang), math.sin(ang)
            x, y = sx + (x - sx) * c - (y - 180) * s, 180 + (x - sx) * s + (y - 180) * c
        elif region == "torso":
            x = cx + (x - cx) * (1.0 + 0.012 * math.sin(t * 1.5))
        return x, y + math.sin(t * 1.4) * 2

    def dibujar_malla(self):
        t = time.monotonic()
        cx = ANCHO_MALLA / 2
        ancho = self.canvas_malla.winfo_width() or ANCHO_MALLA
        alto_c = self.canvas_malla.winfo_height() or ALTO_MALLA
        esc_x, esc_y = ancho / ANCHO_MALLA, alto_c / ALTO_MALLA

        def transp(x, y, region):
            tx, ty = self._transformar_punto(x, y, region, t)
            return tx * esc_x, ty * esc_y

        nivel = sum(self.niveles_onda) / max(1, len(self.niveles_onda))
        self.nivel_malla = max(nivel, self.nivel_malla * 0.82)
        can = self.canvas_malla
        can.delete("all")
        can.create_rectangle(0, 0, ancho, alto_c, fill="#000000", outline="")

        if alarma_sonando.is_set():
            color = COLOR_NEON if int(t * 4) % 2 == 0 else "#ccff00"
        elif hablando_event.is_set():
            color = "#4dff7a"
        else:
            color = COLOR_NEON

        # Triángulos rellenos con arista neón
        for idx, (a, b, c) in enumerate(self.malla_triangulos):
            pts = []
            for vi in (a, b, c):
                pts.extend(transp(*self.malla_vertices[vi]))
            can.create_polygon(pts, fill=RELLENOS_MALLA[idx % len(RELLENOS_MALLA)],
                               outline=COLOR_NEON_OSCURO, width=1)
        # Nodos de la malla
        for vx, vy, region in self.malla_vertices[::2]:
            px, py = transp(vx, vy, region)
            can.create_oval(px - 1.3, py - 1.3, px + 1.3, py + 1.3, fill="#39ff6a", outline="")
        # Contornos brillantes
        for region, puntos in self.malla_contornos:
            pts = []
            for bx, by in puntos:
                pts.extend(transp(bx, by, region))
            pts.extend(pts[:2])
            can.create_line(pts, fill=color, width=2)

        # --- Cara: ojos (parpadeo), cejas, nariz y boca (se abre con la voz) ---
        def cabeza(x, y):
            return transp(x, y, "cabeza")

        parpadea = (t % 3.4) < 0.12
        alto_ojo = 0.18 if parpadea else 1.0
        mirada_x = math.sin(t * 0.5) * 2.0
        for ojo_x in (cx - 24, cx + 24):
            ojo = []
            for ox, oy in ((ojo_x - 11, 76), (ojo_x, 76 - 6 * alto_ojo),
                           (ojo_x + 11, 76), (ojo_x, 76 + 6 * alto_ojo)):
                ojo.extend(cabeza(ox, oy))
            can.create_polygon(ojo, fill="#003511", outline=color, width=2)
            if not parpadea:
                px, py = cabeza(ojo_x + mirada_x, 76)
                can.create_oval(px - 2.5, py - 2.5, px + 2.5, py + 2.5,
                                fill=color, outline="")
            ceja = []
            for bx, by in ((ojo_x - 11, 64), (ojo_x + 11, 62)):
                ceja.extend(cabeza(bx, by))
            can.create_line(ceja, fill=color, width=2)
        nariz = []
        for nx, ny in ((cx, 82), (cx - 6, 100), (cx + 5, 102)):
            nariz.extend(cabeza(nx, ny))
        can.create_line(nariz, fill=color, width=2)

        if hablando_event.is_set():
            apertura = 3.0 + self.nivel_malla * 11.0
        elif alarma_sonando.is_set():
            apertura = 7.0
        else:
            apertura = 1.2 + 0.6 * math.sin(t * 2.0) + self.nivel_malla * 4.0
        boca = []
        for mx, my in ((cx - 14, 120), (cx, 120 - apertura), (cx + 14, 120), (cx, 120 + apertura)):
            boca.extend(cabeza(mx, my))
        can.create_polygon(boca, fill="#002610", outline=color, width=2)

        # En reposo (~10 fps bastan); animado cuando habla o suena la alarma
        self.root.after(50 if (hablando_event.is_set() or alarma_sonando.is_set()) else 100, self.dibujar_malla)

    def dibujar_ondas(self):
        """Osciloscopio detallado: envolvente de picos + forma de onda real."""
        can = self.canvas_ondas
        ancho = can.winfo_width() or 458
        alto = can.winfo_height() or 112
        if ancho <= 1:
            ancho = 458
        if alto <= 1:
            alto = 112
        # Sin audio nuevo ni cambio de tamaño, no redibujar (ahorro de CPU en tablet)
        if self._onda_version == self._onda_dibujada and self._onda_tamano == (ancho, alto):
            self.root.after(50, self.dibujar_ondas)
            return
        self._onda_dibujada = self._onda_version
        self._onda_tamano = (ancho, alto)
        centro_y = alto / 2
        amplitud_max = alto * 0.46

        if alarma_sonando.is_set():
            color, brillo, relleno, tenue = "#ef4444", "#7f1d1d", "#450a0a", "#b91c1c"
        elif hablando_event.is_set():
            color, brillo, relleno, tenue = "#38bdf8", "#075985", "#082f49", "#0284c7"
        else:
            color, brillo, relleno, tenue = COLOR_NEON, "#00701f", "#003511", "#00802b"

        can.delete("all")
        can.create_rectangle(0, 0, ancho, alto, fill="#000000", outline="")
        # Rejilla de fondo
        for paso_x in range(1, 8):
            x = ancho * paso_x / 8
            can.create_line(x, 0, x, alto, fill="#0b2e16", width=1)
        for fraccion in (0.25, 0.5, 0.75):
            y = alto * fraccion
            can.create_line(0, y, ancho, y, fill="#0b2e16" if fraccion != 0.5 else "#1d5c30", width=1)

        muestras = list(self.buffer_onda)[-2048:]
        pico_norm = (max(abs(m) for m in muestras) / 32768.0) if muestras else 0.0

        # Ganancia automática: sube rápido con voz baja, baja lento en silencio
        if pico_norm > 0.015:
            objetivo = min(6.0, max(1.0, 0.85 / pico_norm))
        else:
            objetivo = 1.0
        if objetivo > self.ganancia_onda:
            self.ganancia_onda = min(objetivo, self.ganancia_onda * 1.4 + 0.02)
        else:
            self.ganancia_onda = max(objetivo, self.ganancia_onda * 0.98)
        ganancia = self.ganancia_onda

        def escalar(valor):
            return max(-1.0, min(1.0, valor / 32768.0 * ganancia))

        if muestras:
            total = len(muestras)
            paso_px = 2 if ancho > 300 else 1
            columnas = max(1, int(ancho // paso_px))
            puntos_sup, puntos_inf, puntos_linea = [], [], []
            for i in range(columnas):
                x = i * paso_px + paso_px / 2
                seg_ini = i * total // columnas
                if seg_ini >= total:
                    seg_ini = total - 1
                seg_fin = (i + 1) * total // columnas
                if seg_fin <= seg_ini:
                    seg_fin = seg_ini + 1
                segmento = muestras[seg_ini:seg_fin]
                v_max = escalar(max(segmento))
                v_min = escalar(min(segmento))
                v_media = escalar(sum(segmento) / len(segmento))
                y_sup = centro_y - v_max * amplitud_max
                y_inf = centro_y - v_min * amplitud_max
                puntos_sup.extend((x, y_sup))
                puntos_inf.append(y_inf)
                puntos_linea.extend((x, centro_y - v_media * amplitud_max))
                can.create_line(x, y_sup, x, y_inf, fill=tenue, width=1)
            envolvente = puntos_sup.copy()
            for i in range(columnas - 1, -1, -1):
                envolvente.extend((i * paso_px + paso_px / 2, puntos_inf[i]))
            can.create_polygon(envolvente, fill=relleno, outline="")
            can.create_line(puntos_linea, fill=brillo, width=5, capstyle=tk.ROUND)
            can.create_line(puntos_linea, fill=color, width=2, capstyle=tk.ROUND)
        else:
            can.create_line(0, centro_y, ancho, centro_y, fill=color, width=2)

        can.create_text(
            6, 4,
            text=f"PICO {pico_norm * 100:4.0f}%   GAN x{ganancia:.1f}",
            font=("Consolas", 8, "bold"), fill=color, anchor="nw",
        )
        self.root.after(50, self.dibujar_ondas)

    def escribir_log(self, emisor: str, mensaje: str):
        def _insertar():
            self.log.configure(state="normal")
            self.log.insert("end", f"{emisor}: {mensaje}\n\n")
            self.log.see("end")
            self.log.configure(state="disabled")

        self.root.after(0, _insertar)

    def cambiar_estado(self, texto: str, color: str):
        self.root.after(0, lambda: self.lbl_estado.configure(text=texto, fg=color))

    def activar_modo_alarma_ui(self, activo: bool):
        def _actualizar():
            if activo:
                self.btn_parar.configure(state="normal", bg="#ef4444")
                self.lbl_timer.configure(fg="#ef4444")
            else:
                self.btn_parar.configure(state="disabled", bg="#3f3f46")
                self.lbl_timer.configure(text="--:--", fg="#e4e4e7")

        self.root.after(0, _actualizar)

    def parar_alarma_ui(self):
        detener_alarma(self)

    def enviar_texto_manual(self, event=None):
        orden = self.entry_texto.get().strip()
        if not orden:
            return
        self.entry_texto.delete(0, "end")
        self.escribir_log("Tú", orden)
        threading.Thread(target=procesar_orden, args=(orden, self), daemon=True).start()

    def actualizar_reloj(self):
        if alarma_sonando.is_set():
            self.lbl_timer.configure(text="¡00:00!")
        elif fin_alarma_ts > time.time():
            restante = int(fin_alarma_ts - time.time())
            mins, segs = divmod(restante, 60)
            self.lbl_timer.configure(text=f"{mins:02d}:{segs:02d}")
        self.root.after(250, self.actualizar_reloj)

    def cerrar_app(self):
        winsound.PlaySound(None, 0)
        os._exit(0)


# --- 5. MOTOR DE VOZ SAPI5 NATIVO DE WINDOWS ---
def iniciar_worker_voz(ui: InterfazMartina):
    def _worker():
        if TIENE_SAPI_DIRECTO:
            pythoncom.CoInitialize()
            speaker = win32com.client.Dispatch("SAPI.SpVoice")
        else:
            ctypes.windll.ole32.CoInitialize(None)
            speaker = None

        while True:
            texto, grito = cola_voz.get()
            if texto is None:
                break

            ui.escribir_log("Martina", texto)
            texto_hablado = limpiar_texto_para_voz(texto)

            if texto_hablado:
                hablando_event.set()
                if not alarma_sonando.is_set():
                    ui.cambiar_estado("● Hablando...", "#38bdf8")

                try:
                    if TIENE_SAPI_DIRECTO and speaker is not None:
                        voces = speaker.GetVoices()
                        if 0 <= voz_seleccionada_idx < voces.Count:
                            speaker.Voice = voces.Item(voz_seleccionada_idx)

                        speaker.Volume = 100
                        speaker.Rate = 3 if grito else 1
                        speaker.Speak(texto_hablado)
                    else:
                        eng = pyttsx3.init()
                        voces = eng.getProperty("voices")
                        if 0 <= voz_seleccionada_idx < len(voces):
                            eng.setProperty("voice", voces[voz_seleccionada_idx].id)
                        eng.setProperty("volume", 1.0)
                        eng.setProperty("rate", 205 if grito else 175)
                        eng.say(texto_hablado)
                        eng.runAndWait()
                        del eng
                except Exception as e:
                    ui.escribir_log("Error Voz", str(e))

                time.sleep(0.25)
                hablando_event.clear()
                if not alarma_sonando.is_set():
                    ui.cambiar_estado(ui.texto_estado_escucha(), "#4ade80")

            cola_voz.task_done()

    threading.Thread(target=_worker, daemon=True).start()


def hablar(texto: str, grito: bool = False):
    if texto and texto.strip():
        cola_voz.put((texto.strip(), grito))


# --- 6. ALARMAS ---
def detener_alarma(ui: InterfazMartina):
    global fin_alarma_ts
    fin_alarma_ts = 0.0
    if alarma_sonando.is_set():
        alarma_sonando.clear()
        winsound.PlaySound(None, 0)
        ui.activar_modo_alarma_ui(False)
        ui.cambiar_estado(ui.texto_estado_escucha(), "#4ade80")
        ui.escribir_log("Sistema", "Alarma detenida.")


def _ejecutar_alarma(minutos: float, ui: InterfazMartina):
    alarma_sonando.set()
    ui.activar_modo_alarma_ui(True)
    ui.cambiar_estado("● ¡ALARMA SONANDO!", "#ef4444")
    winsound.PlaySound(SONIDO_ALARMA, winsound.SND_MEMORY | winsound.SND_ASYNC | winsound.SND_LOOP)

    etiqueta = f"{int(minutos)} minutos" if minutos.is_integer() else f"{minutos} minutos"
    repeticiones = 0

    while alarma_sonando.is_set() and repeticiones < 12:
        hablar(f"¡EY! ¡DESPIERTA! ¡YA HAN PASADO LOS {etiqueta.upper()}! ¡APAGA LA ALARMA!", grito=True)
        for _ in range(25):
            if not alarma_sonando.is_set():
                break
            time.sleep(0.1)
        repeticiones += 1

    detener_alarma(ui)


def programar_alarma(minutos: float, ui: InterfazMartina):
    global timer_actual, fin_alarma_ts
    if timer_actual is not None:
        timer_actual.cancel()

    segundos = max(1.0, minutos * 60)
    fin_alarma_ts = time.time() + segundos
    timer_actual = threading.Timer(segundos, _ejecutar_alarma, args=(minutos, ui))
    timer_actual.daemon = True
    timer_actual.start()


# --- 7. CONSULTA METEOROLÓGICA EN TIEMPO REAL (OPEN-METEO, SIN DEPENDENCIAS) ---
CODIGOS_CLIMA = {
    0: "cielo despejado",
    1: "mayormente despejado",
    2: "parcialmente nublado",
    3: "nublado",
    45: "niebla",
    48: "niebla con escarcha",
    51: "llovizna débil",
    53: "llovizna moderada",
    55: "llovizna intensa",
    61: "lluvia débil",
    63: "lluvia moderada",
    65: "lluvia fuerte",
    71: "nieve débil",
    73: "nieve moderada",
    75: "nieve intensa",
    80: "chubascos débiles",
    81: "chubascos moderados",
    82: "chubascos fuertes",
    95: "tormenta",
}


def consultar_clima(ciudad: str, orden_usuario: str, ui: InterfazMartina):
    lugar = ciudad.strip() or CIUDAD_POR_DEFECTO
    if lugar.lower() in ("che", "el che", "la elche"):
        lugar = "Elche"

    ui.cambiar_estado(f"● Consultando clima en {lugar}...", "#38bdf8")
    ui.escribir_log("Sistema", f"[Consultando meteorología real para: '{lugar}']")

    try:
        # 1. Obtener coordenadas de la ciudad
        geo_url = (
            f"https://geocoding-api.open-meteo.com/v1/search?name={urllib.parse.quote(lugar)}"
            "&count=1&language=es&format=json"
        )
        req_geo = urllib.request.Request(geo_url, headers={"User-Agent": "AsistenteMartina/1.0"})
        with urllib.request.urlopen(req_geo, timeout=6) as resp:
            geo_data = json.loads(resp.read().decode("utf-8"))

        resultados_geo = geo_data.get("results", [])
        if not resultados_geo:
            hablar(f"No he encontrado la ubicación de {lugar} para ver el tiempo.")
            return

        info = resultados_geo[0]
        lat, lon = info["latitude"], info["longitude"]
        nombre_real = info.get("name", lugar)

        # 2. Obtener temperatura actual y previsión
        clima_url = (
            f"https://api.open-meteo.com/v1/forecast?latitude={lat}&longitude={lon}"
            "&current=temperature_2m,apparent_temperature,relative_humidity_2m,weather_code,wind_speed_10m"
            "&daily=temperature_2m_max,temperature_2m_min,precipitation_probability_max"
            "&timezone=auto&forecast_days=2"
        )
        req_clima = urllib.request.Request(clima_url, headers={"User-Agent": "AsistenteMartina/1.0"})
        with urllib.request.urlopen(req_clima, timeout=6) as resp:
            clima_data = json.loads(resp.read().decode("utf-8"))

        actual = clima_data["current"]
        diario = clima_data["daily"]

        temp = round(actual["temperature_2m"])
        sensacion = round(actual["apparent_temperature"])
        viento = round(actual["wind_speed_10m"])
        cielo = CODIGOS_CLIMA.get(actual["weather_code"], "tiempo variable")

        t_max_hoy = round(diario["temperature_2m_max"][0])
        t_min_hoy = round(diario["temperature_2m_min"][0])
        lluvia_hoy = diario["precipitation_probability_max"][0]

        if "mañana" in orden_usuario.lower():
            t_max_man = round(diario["temperature_2m_max"][1])
            t_min_man = round(diario["temperature_2m_min"][1])
            lluvia_man = diario["precipitation_probability_max"][1]
            frase = (
                f"Mañana en {nombre_real} se esperan mínimas de {t_min_man} grados y máximas de {t_max_man}, "
                f"con una probabilidad de lluvia del {lluvia_man} por ciento."
            )
        else:
            frase = (
                f"En {nombre_real} hay ahora mismo {temp} grados con {cielo}, sensación térmica de {sensacion} "
                f"y viento de {viento} kilómetros por hora. La máxima de hoy es de {t_max_hoy} grados "
                f"y la mínima de {t_min_hoy}, con un {lluvia_hoy} por ciento de probabilidad de lluvia."
            )

        hablar(frase, grito=False)

    except Exception as e:
        ui.escribir_log("Error Clima", str(e))
        ui.cambiar_estado(ui.texto_estado_escucha(), "#4ade80")
        hablar("No he podido obtener los datos meteorológicos en este momento.")


# --- 8. BÚSQUEDA WEB GENERAL (DDGS + WIKIPEDIA ES) ---
def _consultar_wikipedia_es(consulta: str) -> list[str]:
    q = urllib.parse.quote(consulta)
    url = f"https://es.wikipedia.org/w/api.php?action=query&list=search&srsearch={q}&utf8=&format=json&srlimit=3"
    req = urllib.request.Request(url, headers={"User-Agent": "AsistenteMartina/1.0"})
    with urllib.request.urlopen(req, timeout=6) as resp:
        data = json.loads(resp.read().decode("utf-8"))

    extractos = []
    for item in data.get("query", {}).get("search", []):
        titulo = item.get("title", "")
        snippet = re.sub(r"<[^>]+>", "", item.get("snippet", ""))
        if snippet:
            extractos.append(f"- [Wikipedia] {titulo}: {snippet}")
    return extractos


def buscar_en_web(orden_usuario: str, consulta: str, ui: InterfazMartina):
    consulta_limpia = consulta.strip() or orden_usuario.strip()
    ui.cambiar_estado(f"● Buscando: {consulta_limpia}...", "#38bdf8")
    ui.escribir_log("Sistema", f"[Buscando en internet: '{consulta_limpia}']")

    fragmentos = []

    try:
        from ddgs import DDGS
    except ImportError:
        try:
            from duckduckgo_search import DDGS
        except ImportError:
            DDGS = None
    if DDGS is not None:
        for kwargs in ({"region": "es-es", "max_results": 3}, {"max_results": 3}):
            try:
                resultados = list(DDGS().text(consulta_limpia, **kwargs))
                for r in resultados:
                    titulo = r.get("title", "")
                    cuerpo = r.get("body", "")
                    if titulo or cuerpo:
                        fragmentos.append(f"- {titulo}: {cuerpo}")
                if fragmentos:
                    break
            except Exception:
                continue

    if not fragmentos:
        try:
            fragmentos.extend(_consultar_wikipedia_es(consulta_limpia))
        except Exception as e:
            ui.escribir_log("Aviso Web", f"Respaldo Wikipedia sin respuesta: {e}")

    if not fragmentos:
        ui.cambiar_estado(ui.texto_estado_escucha(), "#4ade80")
        hablar("He buscado en internet pero no he encontrado resultados claros sobre eso.")
        return

    try:
        contexto_web = "\n".join(fragmentos[:3])
        fecha_hoy = time.strftime("%d/%m/%Y")

        ui.cambiar_estado("● Resumiendo resultados...", "#facc15")
        res = cliente_ollama.chat(
            model=MODELO_TEXTO,
            messages=[
                {
                    "role": "system",
                    "content": (
                        f"Eres Martina, una asistente de voz. Hoy es {fecha_hoy}. "
                        "Responde a la pregunta del usuario usando únicamente los resultados proporcionados. "
                        "Sé directa, clara y breve (máximo 2 o 3 frases en español). "
                        "No menciones enlaces ni URLs."
                    ),
                },
                {
                    "role": "user",
                    "content": f"Pregunta: {orden_usuario}\n\nResultados encontrados:\n{contexto_web}",
                },
            ],
            keep_alive=KEEP_ALIVE_MODELO,
            options={"num_ctx": 1536, "num_predict": 90, "temperature": 0.2},
        )

        respuesta_final = res["message"]["content"].strip()
        hablar(respuesta_final, grito=False)

    except Exception as e:
        ui.escribir_log("Error Ollama Web", str(e))
        ui.cambiar_estado(ui.texto_estado_escucha(), "#4ade80")
        hablar("Encontré la información, pero falló el resumen.")


# --- 9. VISIÓN BAJO DEMANDA ---
def analizar_con_vision(orden_usuario: str, modo: str, ui: InterfazMartina):
    try:
        try:
            cliente_ollama.generate(model=MODELO_TEXTO, prompt="", keep_alive=0)
        except Exception as e:
            ui.escribir_log("Sistema", f"No se pudo liberar el modelo de texto ({MODELO_TEXTO}): {e}")

        if modo == "camara":
            ui.cambiar_estado("● Mirando por la cámara...", "#c084fc")
            hablar("Voy a mirar por la cámara, dame un segundo.")
            imagen_bytes = capturar_camara_bytes()
        else:
            ui.cambiar_estado("● Analizando pantalla...", "#c084fc")
            hablar("Voy a mirar tu pantalla, dame un segundo.")
            imagen_bytes = capturar_pantalla_bytes()

        ui.cambiar_estado(f"● Procesando imagen ({MODELO_VISION})...", "#c084fc")

        prompt_vision = (
            f"El usuario te ha pedido: '{orden_usuario}'. "
            "Responde en español de forma natural, directa y breve (máximo 2 o 3 frases) "
            "describiendo lo que ves en la imagen para responder a su petición."
        )

        # Algunos modelos de visión (p. ej. moondream) responden vacio por /api/chat
        # pero bien por /api/generate: si chat viene vacio, reintentar por generate.
        descripcion = ""
        try:
            res = cliente_ollama.chat(
                model=MODELO_VISION,
                messages=[
                    {
                        "role": "user",
                        "content": prompt_vision,
                        "images": [imagen_bytes],
                    }
                ],
                keep_alive=0,
                options={"num_ctx": 1024, "num_predict": 80, "temperature": 0.3},
            )
            descripcion = str(res.get("message", {}).get("content", "")).strip()
        except Exception as e_chat:
            ui.escribir_log("Sistema", f"Visión por chat fallo ({MODELO_VISION}): {e_chat}; probando generate")
        if not descripcion:
            ui.escribir_log("Sistema", f"{MODELO_VISION} no respondio por chat; probando por generate...")
            res_gen = cliente_ollama.generate(
                model=MODELO_VISION,
                prompt=prompt_vision,
                images=[imagen_bytes],
                keep_alive=0,
                options={"num_ctx": 1024, "num_predict": 80, "temperature": 0.3},
            )
            descripcion = str(res_gen.get("response", "")).strip()
        if not descripcion:
            raise RuntimeError(
                f"El modelo {MODELO_VISION} devolvio una descripcion vacia por chat y por generate"
            )
        hablar(descripcion, grito=False)

    except Exception as e:
        ui.escribir_log("Error Visión", f"Modelo {MODELO_VISION}: {e}")
        ui.cambiar_estado(ui.texto_estado_escucha(), "#4ade80")
        hablar("No he podido ver la imagen. Comprueba la cámara o que el modelo de visión esté descargado. En el chat tienes el error exacto.")


# --- 10A. ENRUTAMIENTO LOCAL SIN LLM (clave en un N150: cada llamada al modelo cuesta segundos) ---
_NUMEROS_ES = {
    "cero": 0, "un": 1, "una": 1, "uno": 1, "dos": 2, "tres": 3, "cuatro": 4,
    "cinco": 5, "seis": 6, "siete": 7, "ocho": 8, "nueve": 9, "diez": 10,
    "once": 11, "doce": 12, "quince": 15, "veinte": 20, "treinta": 30,
    "cuarenta": 40, "cincuenta": 50, "sesenta": 60, "medio": 0.5, "media": 0.5,
}


def _valor_numero(token: str) -> float:
    token = token.strip().lower()
    if re.fullmatch(r"\d+(?:[.,]\d+)?", token):
        return float(token.replace(",", "."))
    return float(_NUMEROS_ES.get(token, 0))


def _extraer_ciudad(texto: str) -> str:
    if " en " not in texto:
        return CIUDAD_POR_DEFECTO
    resto = texto.rsplit(" en ", 1)[-1]
    resto = re.split(r"\b(?:hoy|mañana|manana|ahora|fuera|por favor)\b", resto)[0]
    resto = re.sub(r"[^a-záéíóúñü ]", "", resto).strip()
    resto = re.sub(r"\s+", " ", resto)
    if resto.startswith("la "):
        resto = resto[3:]
    if not resto or len(resto) > 28 or resto in ("mi", "el", "la", "que"):
        return CIUDAD_POR_DEFECTO
    return resto.title()


def _enrutamiento_local(orden: str):
    """Devuelve dict de accion si se puede resolver sin LLM; None si hace falta el modelo."""
    texto = orden.lower().strip().strip("¿?¡!.")
    base = {
        "accion": "charla", "minutos": 0.0, "ciudad": CIUDAD_POR_DEFECTO,
        "consulta_web": orden.strip(), "respuesta": "",
    }
    if texto in ("hola", "buenas", "buenos dias", "buenas tardes", "buenas noches", "hey"):
        base["respuesta"] = "Hola, aquí estoy. Dime qué necesitas."
        return base
    if re.search(r"\bqu[eé] hora es\b", texto):
        base["respuesta"] = f"Son las {time.strftime('%H:%M')}."
        return base
    if re.search(r"\b(alarma|temporizador|cron[oó]metro|despi[eé]rtame|av[ií]same)\b", texto):
        m = re.search(r"(\d+(?:[.,]\d+)?|[a-záéíóúñü]+)\s*(horas?|minutos?|mins?|segundos?|segs?)\b", texto)
        if m:
            valor = _valor_numero(m.group(1))
            unidad = m.group(2)
            minutos = valor * 60 if unidad.startswith("hora") else valor / 60 if unidad.startswith("seg") else valor
            if minutos > 0:
                etiqueta = f"{int(minutos)} minutos" if float(minutos).is_integer() else f"{minutos:g} minutos"
                base.update(accion="alarma", minutos=minutos, respuesta=f"¡Claro! Alarma de {etiqueta}.")
                return base
        base["respuesta"] = "¿Para cuánto tiempo pongo la alarma?"
        return base
    if re.search(r"\bc[aá]mara\b|qu[eé]\s+ves|mira\s+(delante|esto|aqu[ií])|delante de ti", texto):
        base["accion"] = "camara"
        return base
    if re.search(r"\bpantalla\b|\bescritorio\b|\bmonitor\b", texto):
        base["accion"] = "pantalla"
        return base
    if re.search(r"\b(tiempo|clima|temperatura|lluvia|viento|soleado|nublado)\b|hace (fr[ií]o|calor)\b", texto):
        base.update(accion="clima", ciudad=_extraer_ciudad(texto))
        return base
    if re.search(r"\bbusc(a|ar)\b|noticias|precio|cu[aá]nto cuesta|marcador", texto):
        base["accion"] = "web"
        return base
    return None


# --- 10. CEREBRO ENRUTADOR ---
def _procesar_orden_impl(orden: str, ui: InterfazMartina):
    # 1) Atajo local sin LLM (instantáneo incluso en un N150)
    local = _enrutamiento_local(orden)
    if local is not None:
        accion_local = local["accion"]
        if accion_local == "clima":
            consultar_clima(local["ciudad"], orden, ui)
            return
        if accion_local == "web":
            buscar_en_web(orden, local["consulta_web"], ui)
            return
        if accion_local in ("camara", "pantalla"):
            analizar_con_vision(orden, accion_local, ui)
            return
        hablar(local["respuesta"] or "De acuerdo.", grito=False)
        if accion_local == "alarma" and local["minutos"] > 0:
            programar_alarma(local["minutos"], ui)
        return

    # 2) Solo lo ambiguo/charla pasa por Ollama
    ui.cambiar_estado("● Pensando...", "#facc15")
    prompt_sistema = (
        "Eres Martina, una asistente de voz simpática, expresiva y directa. "
        "Clasifica la petición del usuario y responde SIEMPRE en JSON válido con esta estructura exacta: "
        '{"accion": "alarma" | "camara" | "pantalla" | "clima" | "web" | "charla", '
        '"minutos": numero, "ciudad": "nombre ciudad", "consulta_web": "palabras clave", "respuesta": "texto"}. '
        "Reglas: "
        "1) Si pide alarma o temporizador -> accion='alarma', calcula minutos en número "
        '(ej: "5 minutos" -> 5, "10 segundos" -> 0.16) y respuesta="¡Por supuesto! Allá va una alarma de X minutos." '
        "2) Si pregunta por el tiempo, clima, temperatura, lluvia o viento -> accion='clima' y pon en 'ciudad' "
        f"la localidad mencionada (si no dice ninguna, pon '{CIUDAD_POR_DEFECTO}'). "
        "3) Si pide mirar algo físico, usar la cámara o qué ves delante -> accion='camara'. "
        "4) Si pide mirar, leer o resumir la pantalla del ordenador/tablet -> accion='pantalla'. "
        "5) Si pide buscar en internet o pregunta por noticias, precios, cargos políticos actuales, deportes o datos "
        "recientes que no sean clima -> accion='web' y escribe en 'consulta_web' una búsqueda clara en español. "
        "6) Para charla o preguntas generales conocidas -> accion='charla' y responde brevemente en 'respuesta'."
    )

    try:
        res = cliente_ollama.chat(
            model=MODELO_TEXTO,
            messages=[
                {"role": "system", "content": prompt_sistema},
                {"role": "user", "content": orden},
            ],
            format="json",
            keep_alive=KEEP_ALIVE_MODELO,
            options={"num_ctx": 512, "num_predict": 110, "temperature": 0.2},
        )
        datos = json.loads(res["message"]["content"])
        accion = datos.get("accion", "charla")
        minutos = float(datos.get("minutos", 0))
        ciudad = str(datos.get("ciudad", CIUDAD_POR_DEFECTO)).strip()
        consulta_web = str(datos.get("consulta_web", orden)).strip()
        respuesta = str(datos.get("respuesta", "")).strip()

        if accion == "clima":
            consultar_clima(ciudad, orden, ui)
            return

        if accion == "web":
            buscar_en_web(orden, consulta_web, ui)
            return

        if accion in ("camara", "pantalla"):
            analizar_con_vision(orden, accion, ui)
            return

        if not respuesta:
            respuesta = "De acuerdo."

        hablar(respuesta, grito=False)

        if accion == "alarma" and minutos > 0:
            programar_alarma(minutos, ui)

    except Exception as e:
        ui.escribir_log("Error Ollama", f"No se pudo conectar con {MODELO_TEXTO}: {e}")
        ui.cambiar_estado(ui.texto_estado_escucha(), "#4ade80")
        hablar("No consigo conectar con mi cerebro en Ollama.")


def procesar_orden(orden: str, ui: InterfazMartina):
    """Ejecuta una orden como máximo a la vez (en un N150 dos LLMs a la vez se pelean por la CPU)."""
    if procesando_event.is_set():
        ui.escribir_log("Sistema", "Ya estoy procesando otra orden; espera un segundo.")
        return
    procesando_event.set()
    try:
        _procesar_orden_impl(orden, ui)
    finally:
        procesando_event.clear()


# --- 11. DESCARGA AUTOMÁTICA Y ESCUCHA CONTINUA ---
def asegurar_modelo_vosk(ui: InterfazMartina) -> str | None:
    subcarpeta = os.path.join(RUTA_MODELO_VOSK, "vosk-model-small-es-0.42")
    if os.path.isdir(subcarpeta):
        return subcarpeta
    if os.path.isdir(RUTA_MODELO_VOSK) and os.listdir(RUTA_MODELO_VOSK):
        return RUTA_MODELO_VOSK

    ui.cambiar_estado("● Descargando voz español (~39 MB)...", "#facc15")
    ui.escribir_log("Sistema", "Descargando modelo de voz español por primera vez, espera unos segundos...")

    zip_path = os.path.join(BASE_DIR, "vosk-model-small-es-0.42.zip")
    try:
        urllib.request.urlretrieve(URL_MODELO_VOSK, zip_path)
        with zipfile.ZipFile(zip_path, "r") as zf:
            zf.extractall(BASE_DIR)
        os.remove(zip_path)

        extraido = os.path.join(BASE_DIR, "vosk-model-small-es-0.42")
        if os.path.isdir(extraido):
            os.rename(extraido, RUTA_MODELO_VOSK)

        ui.escribir_log("Sistema", "Modelo de voz listo.")
        return RUTA_MODELO_VOSK
    except Exception as e:
        ui.escribir_log("Error Descarga", f"No se pudo descargar el modelo de voz: {e}")
        ui.cambiar_estado("● Sin voz (usa el chat de abajo)", "#ef4444")
        return None


def iniciar_escucha_voz(ui: InterfazMartina):
    def _loop_audio():
        ruta_valida = asegurar_modelo_vosk(ui)
        if not ruta_valida:
            return

        vosk.SetLogLevel(-1)
        modelo = vosk.Model(ruta_valida)
        hablar(f"Hola, ya estoy lista. Dime oye {NOMBRE_ASISTENTE} cuando me necesites.")

        while True:
            reiniciar_micro_event.clear()
            reconocedor = vosk.KaldiRecognizer(modelo, SAMPLE_RATE)
            cola_audio = queue.Queue()

            def callback_microfono(indata, frames, time_info, status):
                raw = bytes(indata)
                ui.actualizar_datos_onda(raw)
                if not hablando_event.is_set():
                    cola_audio.put(raw)

            try:
                ui.cambiar_estado(ui.texto_estado_escucha(), "#4ade80")
                with sd.RawInputStream(
                    device=microfono_seleccionado_idx,
                    samplerate=SAMPLE_RATE,
                    blocksize=2048,
                    dtype="int16",
                    channels=1,
                    callback=callback_microfono,
                ):
                    while not reiniciar_micro_event.is_set():
                        try:
                            datos = cola_audio.get(timeout=0.2)
                        except queue.Empty:
                            continue

                        if reconocedor.AcceptWaveform(datos):
                            resultado = json.loads(reconocedor.Result())
                            texto_bruto = resultado.get("text", "").strip().lower()
                            if not texto_bruto:
                                continue

                            texto = normalizar_transcripcion(texto_bruto)
                            ui.escribir_log("Oído", texto)

                            if alarma_sonando.is_set() and any(
                                p in texto for p in ["para", "basta", "silencio", "stop"]
                            ):
                                detener_alarma(ui)
                                continue

                            activada, orden = extraer_orden_activacion(
                                texto, ui.exigir_palabra_clave.get()
                            )
                            if activada:
                                if orden:
                                    threading.Thread(
                                        target=procesar_orden, args=(orden, ui), daemon=True
                                    ).start()
                                else:
                                    hablar("¿Dime? Te escucho.")
            except Exception as e:
                ui.escribir_log("Error Micrófono", f"Dispositivo no válido ({e}). Elige otro arriba.")
                ui.cambiar_estado("● Error en micrófono (elige otro)", "#ef4444")
                while not reiniciar_micro_event.is_set():
                    time.sleep(0.2)

    threading.Thread(target=_loop_audio, daemon=True).start()


if __name__ == "__main__":
    root = tk.Tk()
    app = InterfazMartina(root)
    iniciar_worker_voz(app)
    iniciar_escucha_voz(app)
    root.mainloop()