import tkinter as tk
from tkinter import filedialog, messagebox, ttk, simpledialog, colorchooser, font
import customtkinter as ctk

# ── Configuración global de CustomTkinter ────────────────────────────────────
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("dark-blue")

import os

# ════════════════════════════════════════════════════════════════════════
#  PANTALLA DE CARGA (splash) — se crea y se muestra DE INMEDIATO, antes de
#  cargar las librerías pesadas (OpenCV, scikit-image, matplotlib, etc.),
#  para que el usuario sepa al instante que el programa ya abrió y está
#  cargando sus motores, en vez de ver el escritorio "sin respuesta".
# ════════════════════════════════════════════════════════════════════════
root = ctk.CTk()
root.withdraw()

_splash = tk.Toplevel(root)
_splash.overrideredirect(True)
_splash.configure(bg="#000000")
_SPLASH_W, _SPLASH_H = 500, 420
_sw = _splash.winfo_screenwidth()
_sh = _splash.winfo_screenheight()
_splash.geometry(f"{_SPLASH_W}x{_SPLASH_H}+{(_sw - _SPLASH_W) // 2}+{(_sh - _SPLASH_H) // 2}")
_splash.attributes("-topmost", True)
_splash.lift()

_splash_estado_var = tk.StringVar(value="Iniciando NANOSYSTEM...")
_splash_logo_img = None
try:
    _logo_dir = os.path.dirname(os.path.abspath(__file__))
    _logo_path = os.path.join(_logo_dir, "logo_lince_upt.png")
    from PIL import Image as _ImgSplash, ImageTk as _ImgTkSplash
    _img_tmp = _ImgSplash.open(_logo_path)
    _tw = 380
    _th = int((_tw / _img_tmp.size[0]) * _img_tmp.size[1])
    _splash_logo_img = _ImgTkSplash.PhotoImage(
        _img_tmp.resize((_tw, _th), _ImgSplash.Resampling.LANCZOS))
    tk.Label(_splash, image=_splash_logo_img, bg="#000000").pack(pady=(28, 8))
    tk.Label(_splash, text="NANOSYSTEM", font=("Times", 28, "italic bold"),
             fg="#00ff00", bg="#000000").pack()
    tk.Label(_splash, text="HJ Precision - UP Tapachula", font=("Arial", 10),
             fg="white", bg="#000000").pack()
except Exception:
    tk.Label(_splash, text="NANOSYSTEM", font=("Times", 35, "italic bold"),
             fg="#00ff00", bg="#000000").pack(pady=(60, 10), expand=True)

_splash_barra = ttk.Progressbar(_splash, mode="indeterminate", length=340)
_splash_barra.pack(pady=(26, 10))
_splash_barra.start(12)

tk.Label(_splash, textvariable=_splash_estado_var, font=("Arial", 9),
         fg="#39FF14", bg="#000000").pack(pady=(0, 20))


def _splash_set(texto):
    """Actualiza el texto de la pantalla de carga y fuerza el repintado,
    para que el usuario vea que el programa sigue avanzando (no colgado)."""
    try:
        _splash_estado_var.set(texto)
        _splash.update()
    except Exception:
        pass


_splash.update()

# ── A partir de aquí se cargan las librerías pesadas, actualizando el
#    texto de la pantalla de carga en cada etapa ─────────────────────────
_splash_set("Cargando motor de imágenes...")
from PIL import Image, ImageTk, ImageEnhance, ImageOps, ImageDraw, ImageFont
import sys as _sys
# PUNTO 7: ImageGrab no funciona en Linux sin dependencias externas
try:
    from PIL import ImageGrab
    _IMAGEGRAB_DISPONIBLE = True
except ImportError:
    _IMAGEGRAB_DISPONIBLE = False
import math
import csv
import statistics
import time

_splash_set("Cargando motor de gráficas...")
import matplotlib.pyplot as plt

_splash_set("Cargando motor de visión (OpenCV)...")
import cv2
import numpy as np

_splash_set("Cargando motor de reconstrucción tomográfica...")
from skimage.transform import iradon

import json
import threading
import datetime
import importlib as _importlib

def _modulo_disponible(nombre):
    return _importlib.util.find_spec(nombre) is not None

EXCEL_DISPONIBLE = _modulo_disponible("openpyxl")
PDF_DISPONIBLE   = _modulo_disponible("reportlab")

_splash_set("Inicializando motores de IA...")

# ── OCR (lectura automática opcional del valor/unidad de la barra) ──────────
# Solo se usa para PRELLENAR el combobox de confirmación; nunca participa
# en la detección ni en el cálculo de la longitud en píxeles de la barra,
# así que no puede afectar la medición que ya corregiste.
TESSERACT_DISPONIBLE = False
try:
    import pytesseract as _pytesseract
    TESSERACT_DISPONIBLE = _modulo_disponible("pytesseract")
    if TESSERACT_DISPONIBLE:
        import shutil as _shutil_tess
        if _shutil_tess.which("tesseract") is None:
            _rutas_win_tipicas = [
                r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
            ]
            _ruta_encontrada = next(
                (r for r in _rutas_win_tipicas if os.path.isfile(r)), None)
            if _ruta_encontrada:
                _pytesseract.pytesseract.tesseract_cmd = _ruta_encontrada
            else:
                TESSERACT_DISPONIBLE = False
except ImportError:
    TESSERACT_DISPONIBLE = False

VERSION_PROGRAMA = "2.0.0-HJ"

# ── BASE DE CONOCIMIENTO DEL ASISTENTE ───────────────────────────────────────
BASE_CONOCIMIENTO = [
    {"p": "como abrir una imagen", "r": "Haz clic en '📁 Abrir Imagen' en la barra superior. Se abrirá el explorador de archivos. Selecciona tu imagen en formato JPG, PNG, TIF o BMP."},
    {"p": "qué formatos de imagen acepta", "r": "NANOSYSTEM acepta imágenes en formato JPG, PNG, TIF y BMP."},
    {"p": "como calibrar la escala", "r": "Haz clic en '📐 UNIDAD Y ESCALA', selecciona la unidad (nm, µm, mm), ingresa el valor real, traza una línea sobre la barra de escala de la imagen y presiona '📏 Aplicar Escala'."},
    {"p": "como medir una distancia", "r": "Usa Análisis > Medición > '╱ Línea recta' y haz clic en el inicio y en el final: la medida queda en la tabla. Para varios puntos seguidos usa '📍 Puntos'."},
    {"p": "como cambiar el id de una medida", "r": "Cada trazo tiene un ID en letras (A, B, C...) junto a él y en la primera columna de la tabla. Haz doble clic sobre la etiqueta del trazo o doble clic en la celda ID de la tabla para cambiarlo. Al elegir una fila de la tabla, su trazo queda seleccionado."},
    {"p": "como medir un área", "r": "Usa la herramienta Línea Recta para trazar el contorno del área con 3 o más puntos, o usa Rectángulo / Círculo. Luego presiona ANALIZAR."},
    {"p": "como calcular un ángulo", "r": "Selecciona '∠ Ángulo' en Medición y haz clic en 3 puntos: el primero forma un brazo, el segundo es el vértice, el tercero el otro brazo."},
    {"p": "como guardar una medida", "r": "Después de presionar ANALIZAR y ver el resultado, haz clic en '💾 GUARDAR EN TABLA'. La medida se agrega a la tabla del panel lateral."},
    {"p": "como exportar los resultados", "r": "Usa el menú '📤 Exportación' en la barra superior. Tienes cuatro opciones: CSV (simple), Excel (formateado), PDF (reporte completo) y JSON (todos los metadatos)."},
    {"p": "como exportar a excel", "r": "Haz clic en '📤 Exportación' → '📊 Exportar Excel'. Si ves un error, instala openpyxl ejecutando: pip install openpyxl"},
    {"p": "como exportar a pdf", "r": "Haz clic en '📤 Exportación' → '📄 Exportar PDF'. Si ves un error, instala reportlab ejecutando: pip install reportlab"},
    {"p": "como detectar partículas automáticamente", "r": "Carga y calibra la imagen. En Análisis > Auto detección, selecciona el método (recomendado: auto) y haz clic en '🤖 Auto detección'. El sistema analiza la imagen y detecta todas las partículas automáticamente."},
    {"p": "qué método de detección usar", "r": "Usa 'auto' para que el sistema elija por ti. Si las partículas están muy juntas, prueba Watershed. Para bordes nítidos usa Canny. Para iluminación irregular usa Adaptativo."},
    {"p": "como hacer zoom", "r": "Usa los botones + y - en la barra superior, o gira la rueda del mouse directamente sobre la imagen para hacer zoom en esa zona."},
    {"p": "como insertar texto en la imagen", "r": "Haz clic en '📝 Insertar Texto'. En el editor elige fuente, tamaño y color. Haz clic en Aceptar. Para moverlo, selecciona '🖱️ Mover Texto' y arrástralo."},
    {"p": "como usar la lupa", "r": "Haz clic en '🔍 Lupa' en la barra superior. Mueve el cursor sobre la imagen y verás la zona ampliada en el panel lateral. Haz clic de nuevo para desactivarla."},
    {"p": "como ajustar el brillo y contraste", "r": "Haz clic en 'Opciones de imagen' en la barra. Se abrirá un panel con controles deslizantes de brillo (0.1-3.0) y contraste (0.1-3.0). Los cambios se aplican en tiempo real."},
    {"p": "como trabajar con varias imágenes", "r": "Al abrir una nueva imagen cuando ya hay una activa, se crea una pestaña nueva automáticamente. Cada pestaña es independiente con su propia tabla de medidas."},
    {"p": "por qué se mezclan las medidas", "r": "Las medidas no se mezclan. Cada imagen tiene su propia tabla. Al cambiar de pestaña, la tabla se actualiza automáticamente con las medidas de esa imagen."},
    {"p": "como borrar las medidas", "r": "Mientras dibujas un trazo (varios clics de línea, ángulo o mano alzada), el botón '↩️ Deshacer' quita el último punto agregado sin borrar todo el trazo, y '↪️ Rehacer' lo vuelve a poner. El botón '❌' borra todo el historial de medidas guardadas de la imagen activa, previa confirmación."},
    {"p": "como ver estadísticas", "r": "Las estadísticas se muestran automáticamente en el panel lateral: total de medidas, media del área, desviación estándar y CV%. Para gráficas, usa el botón '📊 DISTRIBUCIÓN'."},
    {"p": "como cambiar el idioma", "r": "Haz clic en el botón '⚙️' en la barra superior. En la ventana de configuración selecciona el idioma: Español o English."},
    {"p": "como cambiar el tema visual", "r": "Haz clic en '⚙️' y luego en 'Cambiar Modo Visual'. Alterna entre modo oscuro y modo claro."},
    {"p": "como deshacer un punto", "r": "Presiona Ctrl+Z para deshacer el último punto colocado. Puedes presionarlo varias veces."},
    {"p": "como ajustar la escala de grises", "r": "Haz clic en 'Opciones de imagen' y activa el checkbox 'Escala de Grises'. La imagen se convierte a blanco y negro, lo que puede mejorar la detección automática."},
    {"p": "qué significa circularidad", "r": "La circularidad mide qué tan redonda es una partícula. El valor 1.0 es un círculo perfecto. Valores cercanos a 0 indican formas muy alargadas o irregulares."},
    {"p": "como generar el mapa de espesor 3d", "r": "Abre una imagen, luego haz clic en 'Opciones de imagen' → '📈 Generar Mapa Espesor'. Se genera una superficie 3D donde la altura representa el espesor relativo de la muestra."},
    {"p": "como usar la reconstrucción tomográfica", "r": "En 'Opciones de imagen' → '🧊 Reconstrucción Tilt Series'. Selecciona al menos 3 imágenes tomadas a diferentes ángulos e ingresa los ángulos separados por coma."},
    {"p": "no puedo abrir el programa", "r": "Verifica que Python esté instalado ejecutando 'python --version' en la terminal. Si falta alguna librería, instálala con 'pip install [nombre]'."},
    {"p": "el programa está lento", "r": "Intenta reducir la resolución de tu imagen a máximo 2000×2000 píxeles antes de cargarla. También puedes cerrar otras pestañas del sistema."},
    {"p": "qué atajos de teclado tiene", "r": "Enter: calcular medición. Ctrl+Z: deshacer punto. Ctrl+X: separar el trazo actual del siguiente (queda fijo en el lienzo y empiezas uno nuevo con la misma herramienta). Rueda del mouse: zoom. Clic izquierdo: agregar punto. Clic+arrastrar: dibujar en modo mano alzada."},
]



# ══════════════════════════════════════════════════════════════════════
#  DETECTOR AUTOMÁTICO PRO  (blobs multi-escala + watershed + validación)
#  Funciones independientes de la interfaz: reciben un arreglo en gris
#  (uint8) y devuelven contornos OpenCV en coordenadas de la imagen.
# ══════════════════════════════════════════════════════════════════════

def _mad_sigma(x):
    x = np.asarray(x, dtype=np.float64).ravel()
    if x.size == 0:
        return 0.0
    med = np.median(x)
    return 1.4826 * float(np.median(np.abs(x - med)))


def _otsu_1d(valores, nbins=64):
    """Umbral de Otsu sobre un vector 1D. Devuelve (umbral, separabilidad 0..1)."""
    v = np.asarray(valores, dtype=np.float64)
    if v.size < 8 or v.max() <= v.min():
        return float(np.median(v)) if v.size else 0.0, 0.0
    hist, edges = np.histogram(v, bins=nbins)
    p = hist.astype(np.float64) / hist.sum()
    centros = 0.5 * (edges[:-1] + edges[1:])
    w0 = np.cumsum(p)
    m0 = np.cumsum(p * centros)
    mt = m0[-1]
    w1 = 1.0 - w0
    with np.errstate(divide="ignore", invalid="ignore"):
        sb = (mt * w0 - m0) ** 2 / (w0 * w1)
    sb[~np.isfinite(sb)] = 0
    k = int(np.argmax(sb))
    var_t = float(np.sum(p * (centros - mt) ** 2))
    sep = float(sb[k] / var_t) if var_t > 0 else 0.0
    return float(centros[k]), sep


def _mascara_barra_escala(gris):
    """Detecta la barra de escala (línea recta larga y delgada pegada a un borde)
    y devuelve una máscara booleana que cubre la barra y su texto, para no
    confundirlos con partículas. Devuelve (mascara, info) o (None, None)."""
    h, w = gris.shape
    k_len = max(25, int(0.035 * w))
    res = None
    for extremo in ("oscuro", "claro"):
        if extremo == "oscuro":
            lim = np.percentile(gris, 4)
            binario = (gris <= max(lim, 1)).astype(np.uint8) * 255
        else:
            lim = np.percentile(gris, 96)
            binario = (gris >= min(lim, 254)).astype(np.uint8) * 255
        ker = cv2.getStructuringElement(cv2.MORPH_RECT, (k_len, 1))
        linea = cv2.morphologyEx(binario, cv2.MORPH_OPEN, ker)
        n, lab, stats, _ = cv2.connectedComponentsWithStats(linea, connectivity=8)
        for i in range(1, n):
            x, y, bw, bh, area = stats[i]
            if bw < 0.035 * w or bh > max(6, 0.02 * h) or bw < 6 * bh:
                continue
            # debe estar en la franja exterior de la imagen (abajo/arriba)
            cy = y + bh / 2
            if not (cy > 0.70 * h or cy < 0.30 * h):
                continue
            # debe ser casi un rectángulo lleno (línea recta)
            if area < 0.80 * bw * bh:
                continue
            if res is None or bw > res[2]:
                res = (x, y, bw, bh)
    if res is None:
        return None, None
    x, y, bw, bh = res
    mask = np.zeros((h, w), dtype=bool)
    xa = max(0, int(x - 0.08 * bw)); xb = min(w, int(x + bw + 0.08 * bw))
    tope = int(min(0.55 * bw, 0.22 * h))

    def _extension(direccion):
        """Cuántos píxeles se extiende el rótulo (caja de fondo uniforme) desde la barra."""
        if direccion < 0:
            ya, yb = max(0, y - tope), y - 1
            franja = gris[ya:yb + 1, xa:xb] if yb > ya else None
        else:
            ya, yb = y + bh + 1, min(h, y + bh + tope)
            franja = gris[ya:yb, xa:xb] if yb > ya else None
        if franja is None or franja.size == 0:
            return None
        # brillo de la caja = moda de la franja pegada a la barra
        cerca = franja[-min(len(franja), 12):] if direccion < 0 else franja[:min(len(franja), 12)]
        vals, cuentas = np.unique((cerca // 8).ravel(), return_counts=True)
        B = float(vals[np.argmax(cuentas)] * 8 + 4)
        filas = range(len(franja) - 1, -1, -1) if direccion < 0 else range(len(franja))
        malas = 0; n = 0
        for r in filas:
            f = float(np.mean(np.abs(franja[r].astype(np.float32) - B) <= 14))
            if f >= 0.35:
                n += 1; malas = 0
            else:
                malas += 1
                if malas >= 2:
                    break
        return n if n >= 0.10 * bw else None

    arriba = _extension(-1)
    abajo = _extension(+1)
    alto_arriba = (arriba + 3) if arriba is not None else int(0.45 * bw)
    alto_abajo = (abajo + 3) if abajo is not None else 10
    if y > 0.5 * h:      # texto normalmente encima de la barra
        y0 = max(0, y - alto_arriba); y1 = min(h, y + bh + max(alto_abajo, 10))
    else:                # barra arriba, texto debajo
        y0 = max(0, y - max(alto_arriba, 10)); y1 = min(h, y + bh + (abajo + 3 if abajo else int(0.45 * bw)))
    mask[y0:y1, xa:xb] = True
    return mask, (x, y, bw, bh)


def _espacio_escala(W, sigmas):
    """Respuesta LoG normalizada (objetos brillantes positivos) con proyección
    máxima sobre las escalas. Devuelve (M, S) = respuesta máxima y sigma elegido."""
    H, Wd = W.shape
    M = np.full((H, Wd), -np.inf, dtype=np.float32)
    S = np.zeros((H, Wd), dtype=np.float32)
    for s in sigmas:
        g = cv2.GaussianBlur(W, (0, 0), s, borderType=cv2.BORDER_REFLECT)
        lap = cv2.Laplacian(g, cv2.CV_32F, ksize=1, borderType=cv2.BORDER_REFLECT)
        r = (-(s ** 2) * lap).astype(np.float32)
        mejor = r > M
        M[mejor] = r[mejor]
        S[mejor] = s
    M[~np.isfinite(M)] = 0
    return M, S


def _nms_blobs(M, S, umbral, k_vecindad=5):
    """Máximos locales de M con supresión por distancia (proporcional al radio)."""
    from scipy.ndimage import maximum_filter
    mx = maximum_filter(M, size=k_vecindad, mode="nearest")
    cand = np.argwhere((M == mx) & (M > umbral))
    if cand.size == 0:
        return []
    vals = M[cand[:, 0], cand[:, 1]]
    orden = np.argsort(-vals)
    cand = cand[orden]
    aceptados = []
    xs = np.empty(len(cand), dtype=np.float32)
    ys = np.empty(len(cand), dtype=np.float32)
    rs = np.empty(len(cand), dtype=np.float32)
    n = 0
    for (y, x) in cand:
        r = float(S[y, x]) * math.sqrt(2.0)
        if n:
            d2 = (xs[:n] - x) ** 2 + (ys[:n] - y) ** 2
            lim = (0.85 * np.maximum(rs[:n], r)) ** 2
            if np.any(d2 < lim):
                continue
        xs[n], ys[n], rs[n] = x, y, r
        n += 1
        aceptados.append((int(x), int(y), r, float(M[y, x])))
    return aceptados


def _viterbi_circular(coste, lam=0.06, paso_max=2):
    """Camino de coste mínimo en una matriz (ángulo x radio) cerrado sobre sí mismo.
    Cada ángulo elige una posición; entre ángulos vecinos solo puede saltar
    ±paso_max casillas (penalizando el salto), así el borde queda continuo."""
    nt, ns = coste.shape
    C = np.vstack([coste, coste, coste])          # 3 vueltas para cerrar el círculo
    N = C.shape[0]
    m = paso_max
    inf = np.full(m, np.inf)
    acc = C[0].copy()
    atras = np.zeros((N, ns), dtype=np.int16)
    j = np.arange(ns)
    desp = np.arange(-m, m + 1)
    pen = lam * desp.astype(np.float64) ** 2
    for t in range(1, N):
        P = np.concatenate([inf, acc, inf])
        cand = np.stack([P[m - d: m - d + ns] + pen[k] for k, d in enumerate(desp)])
        k_best = np.argmin(cand, axis=0)
        acc = cand[k_best, j] + C[t]
        atras[t] = j - desp[k_best]
    camino = np.empty(N, dtype=np.int64)
    camino[-1] = int(np.argmin(acc))
    for t in range(N - 1, 0, -1):
        camino[t - 1] = atras[t, camino[t]]
    return camino[nt:2 * nt]


def _pasabajos_circular(r, armonicos):
    """Suaviza r(theta) periódico dejando solo las primeras armónicas (forma real,
    sin dientes de sierra)."""
    F = np.fft.rfft(r)
    F[armonicos + 1:] = 0
    return np.fft.irfft(F, n=len(r))


def _refinar_contorno_radial(gris_suave, contorno, oscuro, n_ang=360, paso=0.25):
    """Ajusta un contorno aproximado al BORDE REAL de la partícula.

    Lanza n_ang rayos desde el centro y en cada uno busca el punto de mayor
    cambio de brillo (el borde), exigiendo continuidad entre rayos vecinos
    (programación dinámica). Después suaviza con pocas armónicas para quitar
    dientes y facetas. Devuelve un contorno (N,1,2) float32 en las mismas
    coordenadas que el de entrada, o el original si el ajuste no es fiable."""
    from scipy.ndimage import map_coordinates
    c0 = np.asarray(contorno, dtype=np.float64).reshape(-1, 2)
    if len(c0) < 5:
        return contorno
    H, W = gris_suave.shape
    area0 = abs(cv2.contourArea(c0.astype(np.float32)))
    if area0 < 12:
        return contorno
    M = cv2.moments(c0.astype(np.float32))
    if M["m00"] == 0:
        return contorno
    cx, cy = M["m10"] / M["m00"], M["m01"] / M["m00"]
    r_eq = math.sqrt(area0 / math.pi)
    theta = np.linspace(0, 2 * np.pi, n_ang, endpoint=False)
    pol = 1.0 if oscuro else -1.0       # oscuro: el brillo SUBE al salir de la partícula

    # radio inicial por ángulo (a partir del contorno recibido)
    ang = np.arctan2(c0[:, 1] - cy, c0[:, 0] - cx)
    rad = np.hypot(c0[:, 0] - cx, c0[:, 1] - cy)
    o = np.argsort(ang)
    r0 = np.interp(theta, ang[o], rad[o], period=2 * np.pi)
    r0 = _pasabajos_circular(r0, 6)

    n_pasadas = 2
    r_act = r0
    fuerza_media = 0.0
    for p in range(n_pasadas):
        dr = max(3.0, 0.28 * r_eq) if p == 0 else max(1.5, 0.10 * r_eq)
        ns = int(round(2 * dr / paso)) + 1
        offs = (np.arange(ns) * paso) - dr
        R = r_act[:, None] + offs[None, :]
        R = np.maximum(R, 0.3)
        X = cx + R * np.cos(theta)[:, None]
        Y = cy + R * np.sin(theta)[:, None]
        perfil = map_coordinates(gris_suave, [Y.ravel(), X.ravel()], order=1,
                                 mode="nearest").reshape(n_ang, ns)
        # derivada radial real (por píxel) con el radio absoluto
        grad = np.gradient(perfil, axis=1) / paso
        g = pol * grad
        # promedio ligero entre rayos vecinos: menos ruido, mismo borde
        g = (np.roll(g, 1, 0) + 2 * g + np.roll(g, -1, 0)) / 4.0
        esc = float(np.percentile(g, 99.0))
        if esc <= 1e-6:
            return contorno
        gn = np.clip(g / esc, -1.0, 1.5)
        coste = -gn
        camino = _viterbi_circular(coste, lam=0.05, paso_max=2)
        fuerza_media = float(np.mean(gn[np.arange(n_ang), camino]))
        r_nuevo = r_act + offs[camino]
        # mediana circular corta + pasabajos
        k = 2
        pila = np.stack([np.roll(r_nuevo, s) for s in range(-k, k + 1)])
        r_nuevo = np.median(pila, axis=0)
        arm = int(np.clip(round(r_eq * 0.9), 8, 18))
        r_act = _pasabajos_circular(r_nuevo, arm)

    if fuerza_media < 0.12:               # no hay borde claro: se deja el original
        return contorno
    area1 = 0.5 * np.sum(r_act ** 2) * (2 * np.pi / n_ang)
    if not (0.55 <= area1 / area0 <= 1.8):
        return contorno
    xs = np.clip(cx + r_act * np.cos(theta), 0, W - 1)
    ys = np.clip(cy + r_act * np.sin(theta), 0, H - 1)
    return np.stack([xs, ys], axis=1).reshape(-1, 1, 2).astype(np.float32)



def detectar_blobs_pro(gris_u8, excluir_bordes=True, return_info=False):
    """Detector automático de partículas/poros aproximadamente redondos.

    1. Aplana la iluminación y decide si los objetos son oscuros o claros.
    2. Busca candidatos en el espacio de escalas (LoG multi-escala).
    3. Segmenta cada candidato con watershed (separa los que se tocan) y
       fija su borde a mitad de camino entre el objeto y su fondo local.
    4. Valida por contraste, tamaño, forma, bordes de imagen y barra de escala.
    """
    info = {}
    h0, w0 = gris_u8.shape
    # Resolución de trabajo (precisión sub-píxel se mantiene al reescalar contornos)
    escala = min(1.0, 1800.0 / max(h0, w0))
    if escala < 1.0:
        g = cv2.resize(gris_u8, (int(round(w0 * escala)), int(round(h0 * escala))),
                       interpolation=cv2.INTER_AREA)
    else:
        g = gris_u8
    h, w = g.shape
    I = g.astype(np.float32) / 255.0

    # ── Barra de escala / texto ────────────────────────────────────────
    mask_texto, barra = _mascara_barra_escala(g)
    I_calc = I.copy()
    if mask_texto is not None:
        # rellenar con el fondo local para que no genere respuestas
        med = float(np.median(I[~mask_texto])) if (~mask_texto).any() else 0.5
        I_calc[mask_texto] = med
    info["barra_escala"] = barra is not None

    # ── Aplanado de iluminación ────────────────────────────────────────
    sig_bg = max(20.0, 0.07 * min(h, w))
    med5 = cv2.medianBlur((I_calc * 255).astype(np.uint8), 5).astype(np.float32) / 255.0
    bg = cv2.GaussianBlur(med5, (0, 0), sig_bg, borderType=cv2.BORDER_REFLECT)
    plano = I_calc - bg

    # ── Polaridad (objetos oscuros o claros) ───────────────────────────
    sigmas_prueba = [2.5, 4.0, 6.0, 9.0, 13.0]
    sigmas_prueba = [s for s in sigmas_prueba if s < 0.1 * min(h, w)] or [2.5]
    M_c, _ = _espacio_escala(plano, sigmas_prueba)           # claros
    M_o, _ = _espacio_escala(-plano, sigmas_prueba)          # oscuros
    q_c = float(np.percentile(M_c, 99.0)) ; q_o = float(np.percentile(M_o, 99.0))
    objetos_oscuros = q_o >= q_c
    info["polaridad"] = "oscuros" if objetos_oscuros else "claros"
    Wc = -plano if objetos_oscuros else plano     # canónico: objetos = valores ALTOS
    Wc = Wc.astype(np.float32)

    dyn = float(np.percentile(Wc, 99.5) - np.percentile(Wc, 0.5))
    if dyn <= 1e-6:
        return ([], info) if return_info else []
    ruido = _mad_sigma(Wc - cv2.GaussianBlur(Wc, (0, 0), 1.2))
    ruido = max(ruido, 1e-4)

    # ── Candidatos en espacio de escalas ───────────────────────────────
    s_min = 1.6
    s_max = max(s_min * 2, 0.08 * min(h, w))
    n_niv = int(math.ceil(math.log(s_max / s_min) / math.log(1.25))) + 1
    sigmas = list(np.geomspace(s_min, s_max, num=max(n_niv, 6)))
    M, S = _espacio_escala(Wc, sigmas)
    # Umbral basado en el ruido: respuesta máxima que daría ruido blanco puro
    rng = np.random.default_rng(12345)
    ruido_img = rng.normal(0, ruido, (256, 256)).astype(np.float32)
    M_ruido, _ = _espacio_escala(ruido_img, [s for s in sigmas if s < 40] or sigmas[:6])
    umbral = max(float(np.percentile(M_ruido, 99.9)), 0.015 * dyn)
    cands = _nms_blobs(M, S, umbral)
    info["candidatos"] = len(cands)
    if not cands:
        return ([], info) if return_info else []

    # Radio típico a partir de los candidatos más fuertes
    resp = np.array([c[3] for c in cands])
    rad = np.array([c[2] for c in cands])
    fuertes = resp >= np.percentile(resp, 50)
    r_tipico = float(np.median(rad[fuertes]))
    info["radio_tipico_px"] = r_tipico / escala

    # ── Segmentación por watershed con marcadores ──────────────────────
    from skimage.segmentation import watershed
    Ws = cv2.GaussianBlur(Wc, (0, 0), 1.0)
    marcadores = np.zeros((h, w), dtype=np.int32)
    for i, (x, y, r, _) in enumerate(cands, start=1):
        cv2.circle(marcadores, (x, y), max(1, int(0.25 * r)), i, -1)
    paisaje = -Ws
    etiquetas = watershed(paisaje, marcadores)

    objetos = []   # dict por objeto
    for i, (x, y, r, rsp) in enumerate(cands, start=1):
        r_est = r
        mask_f = None
        for _ in range(2):  # una refinación con el radio medido
            R = int(math.ceil(2.4 * r_est)) + 2
            x0, x1 = max(0, x - R), min(w, x + R + 1)
            y0, y1 = max(0, y - R), min(h, y + R + 1)
            parche = Ws[y0:y1, x0:x1]
            lab = etiquetas[y0:y1, x0:x1]
            yy, xx = np.mgrid[y0:y1, x0:x1]
            dist = np.hypot(xx - x, yy - y)
            nucleo = dist <= max(1.0, 0.5 * r_est)
            anillo = (dist >= 1.4 * r_est) & (dist <= 2.3 * r_est)
            if nucleo.sum() < 1 or anillo.sum() < 6:
                mask_f = None
                break
            core = float(np.mean(parche[nucleo]))
            fondo = float(np.percentile(parche[anillo], 25))
            if core - fondo <= 0:
                mask_f = None
                break
            T = fondo + 0.5 * (core - fondo)
            m = (lab == i) & (parche > T) & (dist <= 2.0 * r_est)
            m8 = m.astype(np.uint8)
            n, cc = cv2.connectedComponents(m8, connectivity=4)
            if n <= 1:
                mask_f = None
                break
            lid = cc[min(y - y0, cc.shape[0] - 1), min(x - x0, cc.shape[1] - 1)]
            if lid == 0:
                tam = [(cc == k).sum() for k in range(1, n)]
                lid = 1 + int(np.argmax(tam))
            m8 = (cc == lid).astype(np.uint8)
            # rellenar huecos y suavizar
            cnts, _ = cv2.findContours(m8, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_NONE)
            if not cnts:
                mask_f = None
                break
            m8 = np.zeros_like(m8)
            cv2.drawContours(m8, cnts, -1, 1, -1)
            m8 = (cv2.GaussianBlur(m8.astype(np.float32), (0, 0), 0.8) > 0.5).astype(np.uint8)
            area = int(m8.sum())
            if area < 5:
                mask_f = None
                break
            r_eq = math.sqrt(area / math.pi)
            mask_f = (m8, x0, y0, core, fondo)
            if 0.7 <= r_eq / r_est <= 1.4:
                r_est = r_eq
                break
            r_est = r_eq
        if mask_f is None:
            continue
        m8, x0, y0, core, fondo = mask_f
        objetos.append({"id": i, "x": x, "y": y, "mask": m8, "x0": x0, "y0": y0,
                        "r": r_est, "core": core, "fondo": fondo})

    if not objetos:
        return ([], info) if return_info else []

    # Lienzo global de etiquetas para medir anillos sin vecinos
    L = np.zeros((h, w), dtype=np.int32)
    for k, o in enumerate(objetos, start=1):
        m8, x0, y0 = o["mask"], o["x0"], o["y0"]
        sub = L[y0:y0 + m8.shape[0], x0:x0 + m8.shape[1]]
        sub[(m8 > 0) & (sub == 0)] = k

    # ── Rasgos y validación ────────────────────────────────────────────
    for k, o in enumerate(objetos, start=1):
        m8, x0, y0 = o["mask"], o["x0"], o["y0"]
        hh, ww = m8.shape
        area = float(m8.sum())
        r_eq = math.sqrt(area / math.pi)
        pad = int(max(3, 0.8 * r_eq)) + 1
        X0, X1 = max(0, x0 - pad), min(w, x0 + ww + pad)
        Y0, Y1 = max(0, y0 - pad), min(h, y0 + hh + pad)
        parche = Ws[Y0:Y1, X0:X1]
        lab_p = L[Y0:Y1, X0:X1]
        mk = np.zeros(parche.shape, dtype=np.uint8)
        mk[y0 - Y0:y0 - Y0 + hh, x0 - X0:x0 - X0 + ww] = m8
        ancho = max(2, int(round(0.45 * r_eq)))
        ker = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (2 * ancho + 1, 2 * ancho + 1))
        ker1 = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
        ring = (cv2.dilate(mk, ker) > 0) & (cv2.dilate(mk, ker1) == 0) & (lab_p == 0)
        if ring.sum() < 8:
            ring = (cv2.dilate(mk, ker) > 0) & (cv2.dilate(mk, ker1) == 0)
        dentro = float(np.mean(parche[mk > 0]))
        fuera = float(np.mean(parche[ring])) if ring.any() else dentro
        contraste = dentro - fuera
        o["contraste"] = contraste
        o["snr"] = contraste / ruido
        o["c_rel"] = contraste / dyn
        o["area"] = area
        o["r_eq"] = r_eq
        cnts, _ = cv2.findContours(m8, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_NONE)
        c = max(cnts, key=cv2.contourArea)
        per = cv2.arcLength(c, True)
        o["circ"] = 4 * math.pi * cv2.contourArea(c) / (per ** 2) if per > 0 else 0
        hull = cv2.convexHull(c)
        ah = cv2.contourArea(hull)
        o["solidez"] = cv2.contourArea(c) / ah if ah > 0 else 0
        bx, by, bw_, bh_ = cv2.boundingRect(c)
        gx0, gy0 = bx + x0, by + y0
        o["toca_borde"] = (gx0 <= 0 or gy0 <= 0 or gx0 + bw_ >= w or gy0 + bh_ >= h)
        cx, cy = o["x"], o["y"]
        o["en_texto"] = bool(mask_texto is not None and mask_texto[min(cy, h - 1), min(cx, w - 1)])
        o["contorno"] = c + np.array([[x0, y0]], dtype=np.int32)

    c_rel = np.array([o["c_rel"] for o in objetos])
    base = [o for o in objetos
            if o["snr"] >= 4.0 and not o["en_texto"] and o["area"] >= 8
            and o["circ"] >= 0.35 and o["solidez"] >= 0.75 and o["c_rel"] > 0]
    if not base:
        return ([], info) if return_info else []
    c_base = np.array([o["c_rel"] for o in base])
    # Umbral "fuerte": Otsu si hay dos poblaciones claras (objetos vs. ruido/textura)
    t_alto = 0.07
    otsu_t, sep = _otsu_1d(c_base)
    if sep > 0.70:
        n_alto = int(np.sum(c_base >= otsu_t)); n_bajo = int(np.sum(c_base < otsu_t))
        if n_alto >= 10 and n_bajo >= 0.05 * len(c_base):
            t_alto = float(np.clip(0.8 * otsu_t, 0.07, 0.30))
    t_bajo = max(0.035, 0.25 * t_alto)
    fuertes = [o for o in base if o["c_rel"] >= t_alto]
    if not fuertes:
        return ([], info) if return_info else []
    r_ref = float(np.median([o["r_eq"] for o in fuertes]))
    area_med = float(np.median([o["area"] for o in fuertes]))
    info["umbral_contraste"] = t_alto
    info["area_mediana_px"] = area_med / (escala ** 2)
    info["radio_tipico_px"] = r_ref / escala
    sel0 = []
    for o in base:
        if o["c_rel"] >= t_alto:
            sel0.append(o)
        elif o["c_rel"] >= t_bajo and o["snr"] >= 5.0:
            # contraste débil: solo si encaja con el tamaño y la forma de los objetos fuertes
            if (0.70 <= o["r_eq"] / r_ref <= 1.45 and o["circ"] >= 0.60
                    and o["solidez"] >= 0.85):
                sel0.append(o)
    sel = []
    n_borde = n_tam = 0
    for o in sel0:
        if excluir_bordes and o["toca_borde"]:
            n_borde += 1
            continue
        if o["area"] < 0.05 * area_med or o["area"] > 12.0 * area_med:
            n_tam += 1
            continue
        sel.append(o)
    info["descartados_borde"] = n_borde
    info["descartados_tamano"] = n_tam
    info["descartados_otros"] = len(objetos) - len(sel0)

    contornos = []
    UP = 4
    # Imagen a resolución completa, ligeramente suavizada, para ajustar el borde real
    sig_ref = max(1.0, 0.5 / escala)
    gris_ref = cv2.GaussianBlur(gris_u8.astype(np.float32), (0, 0), sig_ref,
                                borderType=cv2.BORDER_REFLECT)
    for o in sel:
        m8, x0, y0 = o["mask"], o["x0"], o["y0"]
        hh, ww = m8.shape
        # Contorno sub-píxel: se sube la máscara a 4x y se vuelve a las coordenadas
        # originales (convención de centro de píxel) para no sub-estimar el área.
        pad = 1
        m_pad = np.pad(m8, pad).astype(np.float32)
        m_up = cv2.resize(m_pad, (m_pad.shape[1] * UP, m_pad.shape[0] * UP),
                          interpolation=cv2.INTER_LINEAR)
        m_up = (m_up > 0.5).astype(np.uint8)
        cnts, _ = cv2.findContours(m_up, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_NONE)
        if not cnts:
            continue
        c = max(cnts, key=cv2.contourArea).astype(np.float32)
        if len(c) < 5:
            continue
        c = (c + 0.5) / UP - 0.5                       # a coordenadas del parche con relleno
        c = c - pad + np.array([[x0, y0]], dtype=np.float32)   # a coordenadas globales (trabajo)
        if escala < 1.0:
            c = c / escala
        c = c.astype(np.float32)
        try:
            c = _refinar_contorno_radial(gris_ref, c, objetos_oscuros)
        except Exception as e_ref:
            print(f"[refinar_contorno] {e_ref}")
        contornos.append(c)
    return (contornos, info) if return_info else contornos


# ══════════════════════════════════════════════════════════════════
#  AYUDA FLOTANTE (tooltips): descripción + atajo de teclado
# ══════════════════════════════════════════════════════════════════
# clave: (descripción ES, descripción EN, atajo ES [, atajo EN])
_TIPS_UI = {
    # ── Barra superior ──
    "archivo": ("Abrir imágenes, guardar o cargar proyectos y exportar resultados.",
                "Open images, save or load projects and export results.", None),
    "analisis": ("Herramientas de medición, dibujo, ajustes de imagen, lupa, calibración y distribución.",
                 "Measuring tools, drawing, image adjustments, magnifier, calibration and distribution.", None),
    "biblioteca": ("Imágenes de referencia SEM, TEM y Óptico con su información (ⓘ): qué son, la muestra, su origen y la fuente.",
                   "Reference SEM, TEM and Optical images with their information (ⓘ): what they are, the sample, its origin and source.", None),
    "nueva_tab_btn": ("Abre una pestaña de trabajo nueva.", "Opens a new work tab.", None),
    "zoom_in_btn": ("Acerca la imagen.", "Zooms in.", "Rueda del mouse ↑", "Mouse wheel ↑"),
    "zoom_out_btn": ("Aleja la imagen.", "Zooms out.", "Rueda del mouse ↓", "Mouse wheel ↓"),
    "ajustar": ("Ajusta la imagen completa a la ventana (100 %).",
                "Fits the whole image to the window (100 %).", None),
    "zoom_lbl": ("Zoom actual: 100 % es la imagen ajustada a la ventana.",
                 "Current zoom: 100 % is the image fitted to the window.",
                 "Mover la imagen: Ctrl + arrastrar", "Move the image: Ctrl + drag"),
    "mano_modo": ("Modo mano: arrastra para mover la imagen y usa la rueda para el zoom, sin hacer trazos.",
                  "Hand mode: drag to move the image and use the wheel to zoom, without drawing.",
                  "Rueda del mouse: zoom", "Mouse wheel: zoom"),
    "cursor_modo": ("Modo cursor: traza y usa las herramientas de medición sobre la imagen.",
                    "Cursor mode: draw and use the measuring tools on the image.", None),
    "ajustes_btn": ("Idioma, tamaño de letra e información del programa.",
                    "Language, font size and program information.", None),
    "deshacer_btn": ("Deshace el último punto, trazo o movimiento de figura.",
                     "Undoes the last point, trace or shape movement.", "Ctrl + Z"),
    "rehacer_btn": ("Vuelve a aplicar lo último que deshiciste.",
                    "Re-applies the last thing you undid.", "Ctrl + Y"),
    # ── Menú Archivo ──
    "abrir": ("Abre una imagen (JPG, PNG, TIF, BMP…). Si ya hay una, se abre en una pestaña nueva.",
              "Opens an image (JPG, PNG, TIF, BMP…). If one is already open, it opens in a new tab.", None),
    "guardar_proyecto": ("Guarda todo (imágenes, trazos, mediciones, tabla, calibración y ajustes) en un archivo .nano que se puede compartir.",
                         "Saves images, traces and measurements in a project file.", None),
    "cargar_proyecto": ("Carga un proyecto guardado anteriormente.", "Loads a previously saved project.", None),
    "exportar_imagen": ("Guarda una captura de la imagen con sus trazos y marcas.",
                        "Saves a capture of the image with its traces and marks.", None),
    "exportar_json": ("Exporta los datos de medición en JSON para reproducir el análisis.",
                      "Exports measurement data as JSON to reproduce the analysis.", None),
    "exportar_excel": ("Exporta las mediciones y estadísticas a un archivo de Excel.",
                       "Exports measurements and statistics to an Excel file.", None),
    "exportar_pdf": ("Genera un reporte científico en PDF.", "Generates a scientific report as PDF.", None),
    "exportar_csv_menu": ("Exporta la tabla de mediciones a CSV.", "Exports the measurement table to CSV.", None),
    # ── Análisis > Herramientas ──
    "recta": ("Línea recta de punto a punto: haz clic en el inicio y en el final.",
              "Straight line from point to point: click on the start and on the end.", None),
    "puntos": ("Puntos seguidos (polilínea o polígono): clic en cada punto. Termina con doble clic, "
               "Enter, Ctrl + X o 2 s sin hacer clic.",
               "Several points in a row (polyline or polygon): click on each point. Finish with a double "
               "click, Enter, Ctrl + X or 2 s without clicking.",
               "Ctrl + X: terminar el trazo", "Ctrl + X: finish the trace"),
    "mano": ("Dibuja a mano alzada sobre la imagen.", "Draws freehand over the image.",
             "Ctrl + X: separar el trazo", "Ctrl + X: split the trace"),
    "rect": ("Dibuja un rectángulo sobre la imagen para medirlo.", "Draws a rectangle over the image to measure it.",
             "Ctrl + X: separar el trazo", "Ctrl + X: split the trace"),
    "circ": ("Dibuja un círculo sobre la imagen para medirlo.", "Draws a circle over the image to measure it.",
             "Ctrl + X: separar el trazo", "Ctrl + X: split the trace"),
    "ang": ("Mide ángulos marcando puntos sobre la imagen.", "Measures angles by marking points on the image.",
            "Ctrl + X: separar el trazo", "Ctrl + X: split the trace"),
    "dist": ("Distancia paralela: mide la separación entre líneas paralelas.",
             "Parallel distance: measures the gap between parallel lines.",
             "Ctrl + X: separar el trazo", "Ctrl + X: split the trace"),
    "txt_btn": ("Inserta un texto sobre la imagen.", "Inserts a text over the image.", None),
    # ── Análisis > Imagen ──
    "rot_der": ("Gira la imagen 90° a la derecha; los trazos giran con ella.",
                "Rotates the image 90° clockwise; traces rotate with it.", None),
    "rot_izq": ("Gira la imagen 90° a la izquierda; los trazos giran con ella.",
                "Rotates the image 90° counter-clockwise; traces rotate with it.", None),
    "rot_180": ("Gira la imagen 180°; los trazos giran con ella.",
                "Rotates the image 180°; traces rotate with it.", None),
    "rot_custom": ("Gira la imagen un ángulo libre (si no es múltiplo de 90° se borran los trazos).",
                   "Rotates the image by any angle (traces are removed unless it is a multiple of 90°).", None),
    "color_m": ("Ajusta la saturación y la escala de grises.", "Adjusts saturation and grayscale.", None),
    "brillo_m": ("Ajusta brillo y contraste; también da acceso a las herramientas 3D y de porosidad.",
                 "Adjusts brightness and contrast; also gives access to the 3D and porosity tools.", None),
    "info_img": ("Muestra nombre, tamaño, escala y otros datos de la imagen.",
                 "Shows name, size, scale and other image data.", None),
    "nueva_tab": ("Abre una pestaña de trabajo nueva.", "Opens a new work tab.", None),
    "dup_trazos": ("Copia la imagen con sus trazos en una pestaña nueva.",
                   "Copies the image with its traces into a new tab.", None),
    "zoom_in": ("Acerca la imagen.", "Zooms in.", "Rueda del mouse ↑", "Mouse wheel ↑"),
    "zoom_out": ("Aleja la imagen.", "Zooms out.", "Rueda del mouse ↓", "Mouse wheel ↓"),
    "zoom_fit": ("Ajusta la imagen completa a la ventana (100 %).",
                 "Fits the whole image to the window (100 %).", None),
    "zoom_100": ("Vuelve al 100 % (imagen ajustada a la ventana).",
                 "Back to 100 % (image fitted to the window).", None),
    # ── Análisis: Lupa / Calibración / Distribución y panel lateral ──
    "lupa": ("Activa una lupa flotante que sigue al cursor.", "Shows a floating magnifier that follows the cursor.",
             "Esc: cerrar la lupa", "Esc: close the magnifier"),
    "an_calibracion": ("Abre la ventana para elegir la unidad, aplicar la escala o calibrar automáticamente.",
                       "Opens the window to choose the unit, apply the scale or calibrate automatically.", None),
    "an_autodeteccion": ("Abre la ventana de auto detección: elige el método y detecta las partículas automáticamente.",
                         "Opens the auto detection window: choose the method and detect particles automatically.", None),
    "aplicar": ("Aplica la escala usando la distancia real que indicaste.",
                "Applies the scale using the real distance you entered.", None),
    "calibracion_auto": ("Calibra la escala automáticamente a partir de la barra de escala de la imagen.",
                         "Calibrates the scale automatically from the image scale bar.", None),
    "analizar": ("Calcula área, perímetro, Feret y circularidad del trazo actual.",
                 "Computes area, perimeter, Feret and circularity of the current trace.", "Enter"),
    "guardar": ("Guarda la medida actual en la tabla de resultados.",
                "Saves the current measurement in the results table.", None),
    "auto_deteccion_btn": ("Traza un cuadro sobre la imagen y detecta partículas automáticamente solo dentro de él.",
                           "Draw a box over the image and particles are detected automatically only inside it.",
                           "Esc: cancelar el cuadro", "Esc: cancel the box"),
    "grafica_d": ("Muestra el histograma y las estadísticas de las medidas guardadas.",
                  "Shows the histogram and statistics of the saved measurements.", None),
    "an_distribucion": ("Muestra el histograma y las estadísticas de las medidas guardadas.",
                        "Shows the histogram and statistics of the saved measurements.", None),
    "borrar": ("Borra todo el historial de medidas, las marcas de auto detección y el cuadro.",
               "Clears the whole measurement history, auto-detection marks and the box.", None),
    "grid_chk": ("Muestra u oculta una cuadrícula sobre la imagen.",
                 "Shows or hides a grid over the image.", None),
}


class _Tip:
    """Ventana flotante de ayuda: descripción y, debajo, el atajo de teclado."""
    def __init__(self, root):
        self.root = root
        self.win = None
        self.job = None

    def programar(self, fn, x=None, y=None, retraso=450):
        self.ocultar()
        if retraso <= 0:
            self.mostrar(fn(), x, y)
        else:
            self.job = self.root.after(retraso, lambda: self.mostrar(fn(), x, y))

    def mostrar(self, contenido, x=None, y=None):
        self.job = None
        self._cerrar_ventana()
        if not contenido:
            return
        desc, atajo = contenido
        try:
            w = tk.Toplevel(self.root)
            w.withdraw()
            w.overrideredirect(True)
            try:
                w.attributes("-topmost", True)
            except Exception:
                pass
            frm = tk.Frame(w, bg="#0f172a", highlightbackground="#fde047", highlightthickness=1)
            frm.pack()
            tk.Label(frm, text=desc, bg="#0f172a", fg="#e2e8f0", font=("Arial", 10),
                     justify="left", wraplength=290).pack(anchor="w", padx=8, pady=(5, 2 if atajo else 5))
            if atajo:
                tk.Label(frm, text="⌨  " + atajo, bg="#0f172a", fg="#fde047",
                         font=("Arial", 10, "bold")).pack(anchor="w", padx=8, pady=(0, 5))
            w.update_idletasks()
            if x is None or y is None:
                x = self.root.winfo_pointerx() + 14
                y = self.root.winfo_pointery() + 20
            sw, sh = w.winfo_screenwidth(), w.winfo_screenheight()
            x = max(0, min(x, sw - w.winfo_width() - 4))
            y = max(0, min(y, sh - w.winfo_height() - 4))
            w.geometry(f"+{int(x)}+{int(y)}")
            w.deiconify()
            self.win = w
        except Exception as e:
            print(f"[tooltip] {e}")

    def _cerrar_ventana(self):
        if self.win is not None:
            try:
                self.win.destroy()
            except Exception:
                pass
            self.win = None

    def ocultar(self, event=None):
        if self.job is not None:
            try:
                self.root.after_cancel(self.job)
            except Exception:
                pass
            self.job = None
        self._cerrar_ventana()


# ════════════════════════════════════════════════════════════════════════
#  HERRAMIENTAS DE DIBUJO (Análisis > Dibujo)
#  Solo sirven para DIBUJAR sobre la imagen: no miden, no llevan ID ni
#  nombre y no aparecen en la tabla de mediciones. Cada dibujo se puede
#  mover, redimensionar, cambiar de color/relleno/grosor y eliminar.
# ════════════════════════════════════════════════════════════════════════
def _P(pts, closed=True, smooth=False, nofill=False):
    return {"pts": [tuple(p) for p in pts], "closed": closed,
            "smooth": smooth, "nofill": nofill, "arrow": None}


def _u_arco(cx, cy, rx, ry, a0, a1, n=48):
    out = []
    for i in range(n + 1):
        a = math.radians(a0 + (a1 - a0) * i / n)
        out.append((cx + rx * math.cos(a), cy + ry * math.sin(a)))
    return out


def _u_norm(pts):
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
    sx, sy = (x1 - x0) or 1.0, (y1 - y0) or 1.0
    return [((x - x0) / sx, (y - y0) / sy) for x, y in pts]


def _u_ngon(n, rot=-90.0):
    pts = [(0.5 + 0.5 * math.cos(math.radians(rot + 360.0 * i / n)),
            0.5 + 0.5 * math.sin(math.radians(rot + 360.0 * i / n))) for i in range(n)]
    return _u_norm(pts)


def _u_estrella(puntas=5, interior=0.4):
    pts = []
    for i in range(puntas * 2):
        r = 0.5 if i % 2 == 0 else 0.5 * interior
        a = math.radians(-90 + i * 180.0 / puntas)
        pts.append((0.5 + r * math.cos(a), 0.5 + r * math.sin(a)))
    return _u_norm(pts)


def _tr(pts):          # transpuesta (x,y)->(y,x): de flecha horizontal a vertical
    return [(y, x) for x, y in pts]


def _mx(pts):          # espejo horizontal
    return [(1 - x, y) for x, y in pts]


def _g_rrect(w, h):
    r = 0.2 * min(w, h)
    rx, ry = r / max(w, 1e-9), r / max(h, 1e-9)
    return [_P([(rx, 0), (1 - rx, 0), (1, 0), (1, ry), (1, 1 - ry), (1, 1),
                (1 - rx, 1), (rx, 1), (0, 1), (0, 1 - ry), (0, ry), (0, 0)], smooth=True)]


def _g_cilindro(w, h):
    ry = 0.12
    cuerpo = [(0, ry)] + _u_arco(0.5, 1 - ry, 0.5, ry, 180, 0, 32) + _u_arco(0.5, ry, 0.5, ry, 0, -180, 32)
    return [_P(cuerpo), _P(_u_arco(0.5, ry, 0.5, ry, 0, 360, 48))]


_F_DER = [(0, .3), (.6, .3), (.6, 0), (1, .5), (.6, 1), (.6, .7), (0, .7)]
_F_DOBLE = [(0, .5), (.25, 0), (.25, .3), (.75, .3), (.75, 0), (1, .5),
            (.75, 1), (.75, .7), (.25, .7), (.25, 1)]
_F_CUAD = [(.5, 0), (.7, .2), (.58, .2), (.58, .42), (.8, .42), (.8, .3), (1, .5), (.8, .7),
           (.8, .58), (.58, .58), (.58, .8), (.7, .8), (.5, 1), (.3, .8), (.42, .8), (.42, .58),
           (.2, .58), (.2, .7), (0, .5), (.2, .3), (.2, .42), (.42, .42), (.42, .2), (.3, .2)]
_BRACE = [(1, 0), (.65, .02), (.5, .12), (.5, .4), (.4, .48), (0, .5), (.4, .52),
          (.5, .6), (.5, .88), (.65, .98), (1, 1)]

# clave -> {grupo, es, en, tipo, gen, fill, cuadrado}
_DIB_CAT = {}


def _reg(grupo, clave, es, en, tipo, gen=None, fill=True, cuadrado=False):
    _DIB_CAT[clave] = {"grupo": grupo, "es": es, "en": en, "tipo": tipo,
                       "gen": gen, "fill": fill, "cuadrado": cuadrado}


# ── Líneas ──
_reg("lineas", "linea",    "╲ Línea",                         "╲ Line",                    "line", fill=False)
_reg("lineas", "flecha",   "➘ Flecha",                        "➘ Arrow",                   "line", fill=False)
_reg("lineas", "flecha2",  "⤡ Flecha doble",                  "⤡ Double arrow",            "line", fill=False)
_reg("lineas", "codo",     "┐ Conector de codo",              "┐ Elbow connector",         "line", fill=False)
_reg("lineas", "codo_f",   "┐➤ Conector de codo con flecha",  "┐➤ Elbow arrow connector",  "line", fill=False)
_reg("lineas", "curva",    "⌒ Curva",                         "⌒ Curve",                   "line", fill=False)
_reg("lineas", "curva_f",  "⌒➤ Curva con flecha",             "⌒➤ Curved arrow",           "line", fill=False)
_reg("lineas", "libre",    "✏️ Mano alzada (garabato)",       "✏️ Freehand (scribble)",    "free", fill=False)
_reg("lineas", "poli",     "〰 Polilínea (varios puntos)",     "〰 Polyline (several points)", "poly", fill=False)
_reg("lineas", "poligono", "⬠ Forma libre cerrada",           "⬠ Closed freeform",         "poly")
# ── Formas básicas ──
_reg("basicas", "rect",     "▭ Rectángulo",             "▭ Rectangle",           "box", lambda w, h: [_P([(0, 0), (1, 0), (1, 1), (0, 1)])])
_reg("basicas", "cuadrado", "□ Cuadrado",               "□ Square",              "box", lambda w, h: [_P([(0, 0), (1, 0), (1, 1), (0, 1)])], cuadrado=True)
_reg("basicas", "rrect",    "▢ Rectángulo redondeado",  "▢ Rounded rectangle",   "box", _g_rrect)
_reg("basicas", "elipse",   "⬭ Elipse",                 "⬭ Ellipse",             "box", lambda w, h: [_P(_u_arco(.5, .5, .5, .5, 0, 360, 64))])
_reg("basicas", "circulo",  "○ Círculo",                "○ Circle",              "box", lambda w, h: [_P(_u_arco(.5, .5, .5, .5, 0, 360, 64))], cuadrado=True)
_reg("basicas", "tri",      "△ Triángulo",              "△ Triangle",            "box", lambda w, h: [_P([(.5, 0), (1, 1), (0, 1)])])
_reg("basicas", "trirect",  "◺ Triángulo rectángulo",   "◺ Right triangle",      "box", lambda w, h: [_P([(0, 0), (1, 1), (0, 1)])])
_reg("basicas", "para",     "▱ Paralelogramo",          "▱ Parallelogram",       "box", lambda w, h: [_P([(.25, 0), (1, 0), (.75, 1), (0, 1)])])
_reg("basicas", "trap",     "⏢ Trapecio",               "⏢ Trapezoid",           "box", lambda w, h: [_P([(.2, 0), (.8, 0), (1, 1), (0, 1)])])
_reg("basicas", "rombo",    "◇ Rombo",                  "◇ Diamond",             "box", lambda w, h: [_P([(.5, 0), (1, .5), (.5, 1), (0, .5)])])
_reg("basicas", "penta",    "⬟ Pentágono",              "⬟ Pentagon",            "box", lambda w, h: [_P(_u_ngon(5))])
_reg("basicas", "hexa",     "⬡ Hexágono",               "⬡ Hexagon",             "box", lambda w, h: [_P(_u_ngon(6, 0))])
_reg("basicas", "hepta",    "Heptágono",                "Heptagon",              "box", lambda w, h: [_P(_u_ngon(7))])
_reg("basicas", "octa",     "Octágono",                 "Octagon",               "box", lambda w, h: [_P(_u_ngon(8, -67.5))])
_reg("basicas", "deca",     "Decágono",                 "Decagon",               "box", lambda w, h: [_P(_u_ngon(10))])
_reg("basicas", "dodeca",   "Dodecágono",               "Dodecagon",             "box", lambda w, h: [_P(_u_ngon(12))])
_reg("basicas", "sector",   "◔ Sector circular",        "◔ Pie",                 "box", lambda w, h: [_P([(.5, .5)] + _u_arco(.5, .5, .5, .5, 0, 270, 48))])
_reg("basicas", "lagrima",  "💧 Lágrima",               "💧 Teardrop",           "box", lambda w, h: [_P(_u_arco(.5, .5, .5, .5, 0, 270, 48) + [(1, 0)])])
_reg("basicas", "marco",    "▣ Marco",                  "▣ Frame",               "box", lambda w, h: [_P([(0, 0), (1, 0), (1, 1), (0, 1)]),
                                                                                                     _P([(.15, .15), (.85, .15), (.85, .85), (.15, .85)], nofill=True)])
_reg("basicas", "ele",      "⌊ Forma en L",             "⌊ L-shape",             "box", lambda w, h: [_P([(0, 0), (.4, 0), (.4, .6), (1, .6), (1, 1), (0, 1)])])
_reg("basicas", "cruz",     "✚ Cruz",                   "✚ Cross",               "box", lambda w, h: [_P([(1/3, 0), (2/3, 0), (2/3, 1/3), (1, 1/3), (1, 2/3), (2/3, 2/3),
                                                                                                    (2/3, 1), (1/3, 1), (1/3, 2/3), (0, 2/3), (0, 1/3), (1/3, 1/3)])])
_reg("basicas", "cilindro", "⌭ Cilindro",               "⌭ Cylinder",            "box", _g_cilindro)
_reg("basicas", "cubo",     "🧊 Cubo",                  "🧊 Cube",               "box", lambda w, h: [_P([(0, .3), (.7, .3), (.7, 1), (0, 1)]),
                                                                                                     _P([(0, .3), (.3, 0), (1, 0), (.7, .3)]),
                                                                                                     _P([(.7, .3), (1, 0), (1, .7), (.7, 1)])])
_reg("basicas", "estrella", "☆ Estrella",               "☆ Star",                "box", lambda w, h: [_P(_u_estrella())])
# ── Flechas de bloque ──
_reg("flechas", "f_der",     "➡ Flecha derecha",              "➡ Right arrow",            "box", lambda w, h: [_P(_F_DER)])
_reg("flechas", "f_izq",     "⬅ Flecha izquierda",            "⬅ Left arrow",             "box", lambda w, h: [_P(_mx(_F_DER))])
_reg("flechas", "f_arr",     "⬆ Flecha arriba",               "⬆ Up arrow",               "box", lambda w, h: [_P(_tr(_mx(_F_DER)))])
_reg("flechas", "f_aba",     "⬇ Flecha abajo",                "⬇ Down arrow",             "box", lambda w, h: [_P(_tr(_F_DER))])
_reg("flechas", "f_dobleh",  "⬌ Flecha doble horizontal",     "⬌ Left-right arrow",       "box", lambda w, h: [_P(_F_DOBLE)])
_reg("flechas", "f_doblev",  "⬍ Flecha doble vertical",       "⬍ Up-down arrow",          "box", lambda w, h: [_P(_tr(_F_DOBLE))])
_reg("flechas", "f_cuad",    "✥ Flecha de cuatro puntas",     "✥ Four-way arrow",         "box", lambda w, h: [_P(_F_CUAD)])
_reg("flechas", "f_penta",   "▶ Pentágono (flecha)",          "▶ Pentagon arrow",         "box", lambda w, h: [_P([(0, 0), (.7, 0), (1, .5), (.7, 1), (0, 1)])])
_reg("flechas", "f_chevron", "❯ Cheurón",                     "❯ Chevron",                "box", lambda w, h: [_P([(0, 0), (.7, 0), (1, .5), (.7, 1), (0, 1), (.3, .5)])])
# ── Llaves y corchetes (abiertos: no se rellenan) ──
_reg("llaves", "corchetes",   "[ ] Corchetes dobles",   "[ ] Double brackets", "box",
     lambda w, h: [_P([(.3, 0), (0, 0), (0, 1), (.3, 1)], closed=False),
                   _P([(.7, 0), (1, 0), (1, 1), (.7, 1)], closed=False)], fill=False)
_reg("llaves", "llaves",      "{ } Llaves dobles",      "{ } Double braces",   "box",
     lambda w, h: [_P([(x * .4, y) for x, y in _BRACE], closed=False, smooth=True),
                   _P([(1 - x * .4, y) for x, y in _BRACE], closed=False, smooth=True)], fill=False)
_reg("llaves", "corchete_i",  "[ Corchete izquierdo",   "[ Left bracket",      "box",
     lambda w, h: [_P([(1, 0), (0, 0), (0, 1), (1, 1)], closed=False)], fill=False)
_reg("llaves", "corchete_d",  "] Corchete derecho",     "] Right bracket",     "box",
     lambda w, h: [_P([(0, 0), (1, 0), (1, 1), (0, 1)], closed=False)], fill=False)
_reg("llaves", "llave_i",     "{ Llave izquierda",      "{ Left brace",        "box",
     lambda w, h: [_P(_BRACE, closed=False, smooth=True)], fill=False)
_reg("llaves", "llave_d",     "} Llave derecha",        "} Right brace",       "box",
     lambda w, h: [_P(_mx(_BRACE), closed=False, smooth=True)], fill=False)

_DIB_GRUPOS = (("lineas", "dib_g_lineas"), ("basicas", "dib_g_basicas"),
               ("flechas", "dib_g_flechas"), ("llaves", "dib_g_llaves"))

_DIB_TEXTOS = {
    "ES": {"dibujo": "✏️ Dibujo", "dib_cuadro_texto": "🅰 Cuadro de texto",
           "dib_g_lineas": "Líneas", "dib_g_basicas": "Formas básicas",
           "dib_g_flechas": "Flechas", "dib_g_llaves": "Llaves y corchetes",
           "dib_color": "🎨 Color de línea…", "dib_relleno": "🪣 Color de relleno…",
           "dib_sin_relleno": "⬜ Sin relleno", "dib_grosor": "📏 Grosor de línea…",
           "dib_estilo": "┄ Línea sólida / punteada", "dib_borrar": "🧹 Borrar todos los dibujos"},
    "EN": {"dibujo": "✏️ Drawing", "dib_cuadro_texto": "🅰 Text box",
           "dib_g_lineas": "Lines", "dib_g_basicas": "Basic shapes",
           "dib_g_flechas": "Arrows", "dib_g_llaves": "Braces and brackets",
           "dib_color": "🎨 Line color…", "dib_relleno": "🪣 Fill color…",
           "dib_sin_relleno": "⬜ No fill", "dib_grosor": "📏 Line width…",
           "dib_estilo": "┄ Solid / dashed line", "dib_borrar": "🧹 Delete all drawings"},
}
for _k, _inf in _DIB_CAT.items():
    _DIB_TEXTOS["ES"]["dib_" + _k] = _inf["es"]
    _DIB_TEXTOS["EN"]["dib_" + _k] = _inf["en"]

# ── Ayuda flotante de las herramientas de dibujo ──
_TIPS_UI["dibujo"] = ("Herramientas solo de dibujo (formas, líneas, flechas, llaves). No miden nada ni van a la tabla.",
                      "Drawing-only tools (shapes, lines, arrows, braces). They measure nothing and never go to the table.", None)
_TIPS_UI["dib_cuadro_texto"] = ("Inserta un cuadro de texto sobre la imagen.", "Inserts a text box over the image.", None)
_TIPS_UI["dib_color"] = ("Color del contorno. Si hay un dibujo seleccionado, también se le aplica.",
                         "Outline color. Also applied to the selected drawing, if any.", None)
_TIPS_UI["dib_relleno"] = ("Color de relleno de las formas cerradas. Si hay un dibujo seleccionado, también se le aplica.",
                           "Fill color of closed shapes. Also applied to the selected drawing, if any.", None)
_TIPS_UI["dib_sin_relleno"] = ("Quita el relleno (la forma queda solo con contorno).",
                               "Removes the fill (outline only).", None)
_TIPS_UI["dib_grosor"] = ("Grosor del contorno (1 a 20 px).", "Outline width (1 to 20 px).", None)
_TIPS_UI["dib_estilo"] = ("Alterna entre línea sólida y punteada.", "Toggles between solid and dashed line.", None)
_TIPS_UI["dib_borrar"] = ("Elimina todos los dibujos de esta imagen (las mediciones no se tocan).",
                          "Deletes every drawing on this image (measurements are untouched).", None)
for _k, _inf in _DIB_CAT.items():
    if _inf["tipo"] == "poly":
        _TIPS_UI["dib_" + _k] = ("Haz clic punto por punto sobre la imagen. Solo dibuja, no mide.",
                                 "Click point by point on the image. Drawing only, no measuring.",
                                 "Enter o doble clic: terminar", "Enter or double-click: finish")
    elif _inf["tipo"] == "free":
        _TIPS_UI["dib_" + _k] = ("Mantén pulsado y arrastra para dibujar a mano. Solo dibuja, no mide.",
                                 "Hold and drag to draw by hand. Drawing only, no measuring.", None)
    else:
        _TIPS_UI["dib_" + _k] = ("Arrastra sobre la imagen para dibujarla (un clic la crea de tamaño estándar). "
                                 "Luego puedes moverla, cambiar su tamaño y girarla con el asa circular (Shift = pasos de 15°). Solo dibuja, no mide.",
                                 "Drag over the image to draw it (a click creates a default size). "
                                 "You can then move, resize and rotate it with the round handle (Shift = 15° steps). Drawing only, no measuring.", None)


def _dib_normalizar(d):
    """Convierte un dibujo leído de JSON (listas) al formato interno (tuplas)."""
    try:
        if d.get("forma") not in _DIB_CAT:
            return None
        o = dict(d)
        o["tipo"] = "dib"
        for k in ("p0", "p1"):
            if o.get(k) is not None:
                o[k] = tuple(o[k])
        o["puntos"] = [tuple(p) for p in (o.get("puntos") or [])]
        if o.get("dash") is not None:
            o["dash"] = tuple(o["dash"])
        info = _DIB_CAT[o["forma"]]
        if info["tipo"] in ("box", "line") and (o.get("p0") is None or o.get("p1") is None):
            return None
        o.setdefault("color", "#ff4d4d")
        o.setdefault("relleno", None)
        o.setdefault("grosor", 3)
        o.setdefault("giro", 0)
        o["rot"] = float(o.get("rot", 0) or 0)
        return o
    except Exception:
        return None


# ════════════════════════════════════════════════════════════════════════
#  FORMATO .nano — archivo único de proyecto de NANOSYSTEM
#  ZIP con: manifest.json + estado.json + imagenes/img_N.png
#  Guarda imágenes, trazos, figuras, dibujos, textos, tabla de mediciones,
#  calibración, ajustes de imagen, detecciones, zoom y pestañas.
# ════════════════════════════════════════════════════════════════════════
NANO_EXT = ".nano"
NANO_FORMATO_VERSION = 1


def _nano_enc(o):
    """Convierte a algo serializable en JSON conservando las tuplas."""
    if isinstance(o, tuple):
        return {"__t__": [_nano_enc(x) for x in o]}
    if isinstance(o, (list, set)):
        return [_nano_enc(x) for x in o]
    if isinstance(o, dict):
        return {str(k): _nano_enc(v) for k, v in o.items()}
    if o is None or isinstance(o, (str, bool, int, float)):
        return o
    if isinstance(o, np.generic):
        return _nano_enc(o.item())
    if isinstance(o, np.ndarray):
        return _nano_enc(o.tolist())
    return None          # objetos no guardables (widgets, imágenes, etc.)


def _nano_dec(o):
    if isinstance(o, dict):
        if len(o) == 1 and "__t__" in o:
            return tuple(_nano_dec(x) for x in o["__t__"])
        return {k: _nano_dec(v) for k, v in o.items()}
    if isinstance(o, list):
        return [_nano_dec(x) for x in o]
    return o


class AnalizadorCientificoHJ:
    def __init__(self, root):
        self.root = root
        self.root.title("Software Nanosystem")
        self.root.geometry("1450x900")

        self.idioma = "ES"
        self.brillo_val = tk.DoubleVar(value=1.0)
        self.contraste_val = tk.DoubleVar(value=1.0)
        self.color_val = tk.DoubleVar(value=1.0)   # saturación (menú Imagen > Color)
        self.es_gris = tk.BooleanVar(value=False)
        self.tema_oscuro = True

        self.nombre_muestra_actual = tk.StringVar(value="")
        self.desc_muestra_actual = tk.StringVar(value="")

        self.lupa_activa = False
        self.lupa_window = None
        self.lupa_zoom_factor = 4.0   # SOLUCIÓN: zoom de la lupa ahora editable (2x-12x)
        self.LUPA_TAM_CANVAS = 260    # tamaño fijo del lienzo de la lupa en px
        self.img_settings_popup = None

        self.contador_mediciones = 0
        self.temp_punto_inicio = None

        self.textos_interactivos = []
        self.texto_seleccionado_idx = None
        self.offset_x = 0
        self.offset_y = 0

        # ── Formas persistentes (rectángulos / círculos que NO se borran
        # al dibujar la siguiente) ──────────────────────────────────────
        self.formas_guardadas = []        # cada una: {"tipo","p0","p1"}
        self.forma_sel_idx = None         # índice de la forma seleccionada
        self.forma_sel_handle = None      # 0/1 = esquina arrastrada, None = mover cuerpo
        self.forma_drag_offset = (0, 0)   # offset al mover el cuerpo completo
        self.trazo_sel_idx = None         # trazo (línea/ángulo/distancia/mano alzada) seleccionado
        self._drag = None                 # arrastre en curso de una figura / texto
        self.RADIO_HANDLE = 6             # radio en px (pantalla) del punto de agarre

        # ── Trazos persistentes (línea recta / mano alzada / ángulo /
        # distancia que NO se borran al cambiar de herramienta ni al
        # empezar el siguiente trazo con Ctrl+X) ─────────────────────────
        self.trazos_guardados = []        # cada uno: {"tipo","puntos":[...]}

        # ── Dibujos (Análisis > Dibujo): capa solo de dibujo, sin medición ──
        self.dibujos_guardados = []       # cada uno: {"tipo":"dib","forma",...}
        self.dibujo_sel_idx = None
        self.dib_estilo = {"color": "#ff4d4d", "relleno": None, "grosor": 3, "dash": None}
        self._dib_ini = None              # inicio del arrastre en curso (formas / líneas)
        self._dib_fin = None
        self._dib_pts = []                # puntos de la polilínea / mano alzada en curso
        self._dib_forma = None

        self.mostrar_grid = tk.BooleanVar(value=False)
        self.mostrar_barra_escala = tk.BooleanVar(value=False)  # PARCHE: función desactivada
        self.zoom_porcentaje = tk.StringVar(value="100%")
        self.metodo_deteccion = tk.StringVar(value="auto")
        self.ruta_imagen_actual = ""
        self.imagen_procesando = False
        self._cache_gris = None
        self._cache_ruta = ""
        self._cache_filtros = None  # PUNTO 8

        self.textos = {
            "ES": {
                "titulo": "Software Nanosystem",
                "abrir": "📁 Abrir imagen", "ajustar": "Ajustar",
                "puntos": "📍 Puntos", "recta": "╱ Línea recta", "mano": "✏️ Mano alzada",
                "rect": "█ Rectángulo", "circ": "○ Círculo", "ang": "∠ Ángulo",
                "dist": "📏 Paralela", "camara": "📸 Exportar imagen",
                "u_escala": "Unidad / escala", "aplicar": "📏 Aplicar escala",
                "nom_med_lbl": "Nombre de la muestra:", "analizar": "✅ Analizar",
                "guardar": "💾 Guardar en tabla", "exportar": "📥 Exportar CSV",
                "limpiar": "⬅️", "borrar": "❌",
                "deshacer": "↩️ Deshacer", "rehacer": "↪️ Rehacer",
                "brillo_c": "Ajustes de imagen", "ajustes_t": "⚙️ Ajustes",
                "muestras": "Muestras", "media": "Media área", "id": "ID",
                "nom": "Nombre", "area": "Área", "peri": "Perím.", "uni": "U",
                "lupa": "🔍 Lupa", "grafica_d": "📊 Distribución",
                "gris": "Escala de grises",
                "menu_img": "🖼️ Imagen",
                "sel_graf": "Seleccionar gráfico",
                "info_m": "Información de la muestra",
                "desc": "Descripción:",
                "auto": "Detección automática",
                "herramientas": "📐 Medición",
                "ad_titulo": "🔍 Auto detección",
                "ad_cuadro": "Analizar solo dentro de un cuadro",
                "archivo": "📁 Archivo", "analisis": "🔬 Análisis", "biblioteca": "📚 Biblioteca",
                "an_imagen": "🖼️ Opciones de imagen", "rotar": "🔄 Rotar",
                "rot_der": "↻ 90° a la derecha", "rot_izq": "↺ 90° a la izquierda",
                "rot_180": "⟲ 180°", "rot_custom": "📐 Ángulo personalizado…",
                "color_m": "🎨 Color", "brillo_m": "☀️ Brillo",
                "info_img": "ℹ️ Información de la imagen",
                "nueva_tab": "➕ Nueva pestaña de trabajo",
                "dup_trazos": "📑 Duplicar imagen con trazos",
                "zoom_m": "🔍 Zoom", "zoom_in": "➕ Acercar", "zoom_out": "➖ Alejar",
                "zoom_fit": "Ajustar a la ventana", "zoom_100": "100 %",
                "an_calibracion": "📏 Calibración", "an_autodeteccion": "🤖 Auto detección", "an_distribucion": "📊 Distribución",
                "txt_btn": "📝 Insertar texto",
                "guardar_proyecto": "💾 Guardar proyecto (.nano)",
                "cargar_proyecto": "📂 Abrir proyecto (.nano)",
                "exportacion_menu": "📤 Exportación",
                "exportar_imagen": "📸 Exportar imagen",
                "exportar_json": "📋 Exportar JSON",
                "exportar_excel": "📊 Exportar Excel",
                "exportar_pdf": "📄 Exportar PDF",
                "exportar_csv_menu": "📥 Exportar CSV",
                "unidad_escala_btn": "📐 Unidad y escala",
                "calibracion_auto": "🤖 Calibración automática",
                "metodo_lbl": "Método:",
                "auto_deteccion_btn": "🤖 Auto detección",
                "grid_chk": "Grid",
                "mediciones_prefijo": "📊 Mediciones",
                "col_id": "ID", "col_nombre": "Nombre", "col_area": "Área",
                "col_perim": "Perím.", "col_feretmax": "Feret-M",
                "col_feretmin": "Feret-m", "col_circ": "Circ.", "col_u": "U"
            },
            "EN": {
                "titulo": "Software Nanosystem",
                "abrir": "📁 Open image", "ajustar": "Fit",
                "puntos": "📍 Points", "recta": "╱ Straight line", "mano": "✏️ Freehand",
                "rect": "█ Rectangle", "circ": "○ Circle", "ang": "∠ Angle",
                "dist": "📏 Distance", "camara": "📸 Screen capture",
                "u_escala": "Unit / scale", "aplicar": "📏 Apply scale",
                "nom_med_lbl": "Measurement name:", "analizar": "✅ Analyze",
                "guardar": "Save to table", "exportar": "📥 Export CSV",
                "limpiar": "🗑️ Clear drawing", "borrar": "❌ Clear history",
                "deshacer": "↩️ Undo", "rehacer": "↪️ Redo",
                "brillo_c": "Image settings", "ajustes_t": "⚙️ Settings",
                "muestras": "Samples", "media": "Mean area", "id": "ID",
                "nom": "Name", "area": "Area", "peri": "Perim.", "uni": "U",
                "lupa": "🔍 Magnifier", "grafica_d": "Distribution",
                "gris": "Grayscale",
                "menu_img": "Image",
                "sel_graf": "Select chart",
                "info_m": "Sample information",
                "desc": "Description:",
                "auto": "Auto detect",
                "herramientas": "📐 Measurement",
                "ad_titulo": "🔍 Auto detection",
                "ad_cuadro": "Analyze only inside a box",
                "archivo": "📁 File", "analisis": "🔬 Analysis", "biblioteca": "📚 Library",
                "an_imagen": "🖼️ Image options", "rotar": "🔄 Rotate",
                "rot_der": "↻ 90° clockwise", "rot_izq": "↺ 90° counter-clockwise",
                "rot_180": "⟲ 180°", "rot_custom": "📐 Custom angle…",
                "color_m": "🎨 Color", "brillo_m": "☀️ Brightness",
                "info_img": "ℹ️ Image information",
                "nueva_tab": "➕ New work tab",
                "dup_trazos": "📑 Duplicate image with traces",
                "zoom_m": "🔍 Zoom", "zoom_in": "➕ Zoom in", "zoom_out": "➖ Zoom out",
                "zoom_fit": "Fit to window", "zoom_100": "100 %",
                "an_calibracion": "📏 Calibration", "an_autodeteccion": "🤖 Auto detection", "an_distribucion": "📊 Distribution",
                "txt_btn": "📝 Add text",
                "guardar_proyecto": "💾 Save project (.nano)",
                "cargar_proyecto": "📂 Open project (.nano)",
                "exportacion_menu": "📤 Export",
                "exportar_imagen": "📸 Export image",
                "exportar_json": "📋 Export JSON",
                "exportar_excel": "📊 Export Excel",
                "exportar_pdf": "📄 Export PDF",
                "exportar_csv_menu": "📥 Export CSV",
                "unidad_escala_btn": "📐 Unit and scale",
                "calibracion_auto": "🤖 Automatic calibration",
                "metodo_lbl": "Method:",
                "auto_deteccion_btn": "🤖 Auto detection",
                "grid_chk": "Grid",
                "mediciones_prefijo": "📊 Measurements",
                "col_id": "ID", "col_nombre": "Name", "col_area": "Area",
                "col_perim": "Perim.", "col_feretmax": "Feret-M",
                "col_feretmin": "Feret-m", "col_circ": "Circ.", "col_u": "U"
            }
        }
        for _idm in ("ES", "EN"):
            self.textos[_idm].update(_DIB_TEXTOS[_idm])

        self.img_original = None
        self.tk_img = None
        self.img_filtrada = None
        self.points = []
        self.zoom_level = 1.0
        self.modo = tk.StringVar(value="puntos")
        self._modo_previo = "puntos"
        self.modo.trace_add("write", self._on_modo_changed)
        self.historial = []
        # CORRECCIÓN: lista persistente de marcas (círculo+número) que deja
        # la auto-detección sobre el canvas. Antes se dibujaban una sola vez
        # de forma directa y se perdían en cualquier redibujado (zoom, pan,
        # cambio de pestaña) porque update_view() hace canvas.delete("all")
        # y solo reconstruye lo que está guardado en una lista propia.
        self.detecciones_auto = []
        self.pixel_ratio = 1.0
        self.unidad_actual = tk.StringVar(value="nm")
        self.unidad_actual.trace_add("write", lambda *a: self._sync_tabla())
        self._zoom_timer = None

        self._tab_activa = ""
        self.canvas = None   # se asigna en _crear_nueva_pestaña vía setup_ui

        # PUNTOS 2, 3, 9: Inicializar atributos IA y Lock antes de _inicializar_ia
        self._ia_historial     = []
        self._ia_ollama_ok     = False
        self._ia_modelo_ollama = "llama3.2"
        self._ia_lock          = threading.Lock()  # PUNTO 9
        _splash_set("Inicializando motor de IA (Feynman)...")
        self._inicializar_ia()

        _splash_set("Preparando lienzo de trabajo...")
        self.setup_ui()
        self.aplicar_colores_tema()
        self._cargar_escala_letra()

        self.root.bind("<Control-z>", self._atajo_deshacer)
        self.root.bind("<Control-y>", lambda e: self.rehacer_historial())
        self.root.bind("<Control-Shift-Z>", lambda e: self.rehacer_historial())
        # SOLICITADO: Ctrl+X separa el trazo actual del siguiente sin tener
        # que cambiar de herramienta (línea recta, mano alzada, ángulo,
        # distancia, rectángulo y círculo).
        self.root.bind("<Control-x>", self._finalizar_trazo_actual)
        self.root.bind("<Return>", lambda e: self._finalizar_trazo_actual())
        self.root.bind_all("<Escape>", self._escape_general)  # SOLUCIÓN: Esc cierra la lupa (global, sin importar el foco)
        self.canvas.bind("<MouseWheel>", self.on_universal_wheel)
        self.canvas.bind("<Button-4>", self.on_universal_wheel)
        self.canvas.bind("<Button-5>", self.on_universal_wheel)
        self.canvas.bind("<Button-1>", self.on_click)
        self.canvas.bind("<B1-Motion>", self.on_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_release)
        self._enlazar_edicion()        # clic/arrastre/doble clic (izquierdo o derecho) sobre figuras y textos
        self._enlazar_pan()


        _splash_set("¡Listo!")
        try:
            _splash_barra.stop()
            _splash.destroy()
        except Exception:
            pass
        self.mostrar_menu_inicio()

    # ─────────────────────────────────────────────
    #  TEXTO INTERACTIVO
    # ─────────────────────────────────────────────
    # ══════════════════════════════════════════════════════════════
    #  MEDICIONES LIGADAS A LAS FIGURAS
    #  La tabla de trabajo refleja siempre lo que hay en el lienzo: cada figura
    #  (rectángulo, círculo, línea, ángulo, distancia, mano alzada) es una fila.
    #  Si se mueve, se edita, se elimina, se deshace o se rehace, la fila cambia.
    # ══════════════════════════════════════════════════════════════
    @property
    def historial(self):
        return self._historial_combinado()

    @historial.setter
    def historial(self, valor):
        self._historial_base = valor

    def _historial_combinado(self):
        self._asegurar_ids()
        base = list(getattr(self, "_historial_base", None) or [])
        filas = base + [r for _, r in self._filas_figuras()]
        return [tuple(r) for r in filas]

    def _filas_figuras(self):
        items = [("forma", f) for f in getattr(self, "formas_guardadas", [])]
        items += [("trazo", t) for t in getattr(self, "trazos_guardados", [])]
        items.sort(key=lambda it: it[1].get("seq", 0))
        salida = []
        for kind, sh in items:
            fila = self._fila_de_figura(kind, sh)
            if fila:
                salida.append((sh, fila))
        return salida

    def _fila_de_figura(self, kind, sh):
        pr = self.pixel_ratio if self.pixel_ratio else 1.0
        u = self.unidad_actual.get() if self.pixel_ratio != 1.0 else "px"
        nombre = sh.get("nombre") or "Medida"
        try:
            if kind == "forma":
                p0, p1 = sh["p0"], sh["p1"]
                if sh["tipo"] == "rect":
                    w, h = abs(p1[0] - p0[0]) * pr, abs(p1[1] - p0[1]) * pr
                    area, peri, fmax, fmin = w * h, 2 * (w + h), math.hypot(w, h), min(w, h)
                else:
                    r = math.dist(p0, p1) * pr
                    area, peri, fmax, fmin = math.pi * r * r, 2 * math.pi * r, 2 * r, 2 * r
            else:
                pts = sh["puntos"]
                tipo = sh.get("tipo")
                if len(pts) < 2:
                    return None
                if tipo == "ang":
                    if len(pts) < 3:
                        return None
                    a = math.atan2(pts[0][1] - pts[1][1], pts[0][0] - pts[1][0])
                    b = math.atan2(pts[2][1] - pts[1][1], pts[2][0] - pts[1][0])
                    deg = abs(math.degrees(a - b))
                    if deg > 180:
                        deg = 360 - deg
                    area, peri, fmax, fmin, u = deg, 0.0, 0.0, 0.0, "°"
                elif tipo == "distancia":
                    if len(pts) < 3:
                        return None
                    p1, p2, p3 = pts[0], pts[1], pts[2]
                    dx, dy = p2[0] - p1[0], p2[1] - p1[1]
                    mag = math.hypot(dx, dy)
                    if mag == 0:
                        return None
                    d = abs((p3[0] - p1[0]) * (-dy / mag) + (p3[1] - p1[1]) * (dx / mag)) * pr
                    area, peri, fmax, fmin = 0.0, d, d, d
                else:
                    p_px = sum(math.dist(pts[i], pts[i + 1]) for i in range(len(pts) - 1))
                    a_px = 0.0
                    if len(pts) > 2:
                        a_px = 0.5 * abs(sum(pts[i][0] * pts[(i + 1) % len(pts)][1] -
                                             pts[(i + 1) % len(pts)][0] * pts[i][1]
                                             for i in range(len(pts))))
                    area, peri = a_px * pr * pr, p_px * pr
                    pts_f = pts
                    if len(pts) > 12:
                        pts_f = cv2.convexHull(np.array(pts, dtype=np.float32)).reshape(-1, 2).tolist()
                    fmax, fmin = self._calcular_feret(pts_f)
        except Exception as e:
            print(f"[_fila_de_figura] {e}")
            return None
        fila = [sh.get("id", ""), nombre, f"{area:.2f}", f"{peri:.2f}", f"{fmax:.2f}", f"{fmin:.2f}", "N/A", u]
        for k, v in (sh.get("ov") or {}).items():
            try:
                fila[int(k)] = v
            except Exception:
                pass
        return tuple(fila)

    # ══════════════════════════════════════════════════════════════
    #  ID EN LETRAS (A, B, ... Z, AA, AB, ...), selección tabla <-> trazo
    # ══════════════════════════════════════════════════════════════
    @staticmethod
    def _id_letras(n):
        s_ = ""
        while n > 0:
            n, r_ = divmod(n - 1, 26)
            s_ = chr(65 + r_) + s_
        return s_

    def _ids_en_uso(self):
        u = set()
        for r in (getattr(self, "_historial_base", None) or []):
            if r and isinstance(r[0], str) and r[0]:
                u.add(r[0].lower())
        for lista in (getattr(self, "formas_guardadas", []), getattr(self, "trazos_guardados", [])):
            for sh in lista:
                if sh.get("id"):
                    u.add(str(sh["id"]).lower())
        return u

    def _nuevo_id(self, usados=None):
        usados = self._ids_en_uso() if usados is None else usados
        n = 1
        while True:
            c = self._id_letras(n)
            if c.lower() not in usados:
                return c
            n += 1

    def _asegurar_ids(self):
        """Todo trazo / medida tiene un ID en letras; los proyectos viejos (IDs numéricos) se convierten."""
        base = getattr(self, "_historial_base", None)
        figs = list(getattr(self, "formas_guardadas", [])) + list(getattr(self, "trazos_guardados", []))
        falta_base = bool(base) and any((not isinstance(r[0], str)) for r in base)
        falta_fig = any(not sh.get("id") for sh in figs)
        if not (falta_base or falta_fig):
            return
        usados = self._ids_en_uso()
        if falta_base:
            for i, r in enumerate(base):
                if not isinstance(r[0], str):
                    nid = self._nuevo_id(usados)
                    usados.add(nid.lower())
                    base[i] = (nid,) + tuple(r[1:])
        for sh in sorted(figs, key=lambda x: x.get("seq", 0)):
            if not sh.get("id"):
                nid = self._nuevo_id(usados)
                usados.add(nid.lower())
                sh["id"] = nid

    def _objeto_de_fila(self, i):
        """Fila de la tabla -> ('auto', i) | ('forma', idx) | ('trazo', idx) | None."""
        base_n = len(getattr(self, "_historial_base", None) or [])
        if i < base_n:
            return ("auto", i)
        figs = self._filas_figuras()
        k = i - base_n
        if 0 <= k < len(figs):
            sh = figs[k][0]
            for j, f in enumerate(self.formas_guardadas):
                if f is sh:
                    return ("forma", j)
            for j, t_ in enumerate(self.trazos_guardados):
                if t_ is sh:
                    return ("trazo", j)
        return None

    def _fila_de_objeto(self, kind, idx):
        obj = self._obj(kind, idx)
        if obj is None:
            return None
        base_n = len(getattr(self, "_historial_base", None) or [])
        for k, (sh, _f) in enumerate(self._filas_figuras()):
            if sh is obj:
                return base_n + k
        return None

    def _sel_actual(self):
        if self.forma_sel_idx is not None:
            return ("forma", self.forma_sel_idx)
        if self.trazo_sel_idx is not None:
            return ("trazo", self.trazo_sel_idx)
        if getattr(self, "_auto_sel_idx", None) is not None:
            return ("auto", self._auto_sel_idx)
        return None

    def _resaltar_fila_seleccion(self):
        """Lienzo -> tabla: la fila de la figura seleccionada queda marcada en la tabla."""
        if getattr(self, "_sel_lock", False) or not hasattr(self, "tree"):
            return
        cur = self._sel_actual()
        fila = None
        if cur:
            fila = cur[1] if cur[0] == "auto" else self._fila_de_objeto(cur[0], cur[1])
        self._sel_lock = True
        try:
            items = self.tree.get_children()
            if fila is not None and 0 <= fila < len(items):
                it = items[fila]
                if tuple(self.tree.selection()) != (it,):
                    self.tree.selection_set(it)
                self.tree.see(it)
            elif self.tree.selection():
                self.tree.selection_remove(self.tree.selection())
        except Exception as e:
            print(f"[_resaltar_fila_seleccion] {e}")
        finally:
            self._sel_lock = False

    def _on_tree_select(self, event=None):
        """Tabla -> lienzo: al elegir una medida en la tabla queda seleccionado su trazo."""
        if getattr(self, "_sel_lock", False):
            return
        try:
            sel = self.tree.selection()
            if not sel:
                return
            destino = self._objeto_de_fila(self.tree.index(sel[0]))
            if destino == self._sel_actual():
                return
            self._sel_lock = True
            try:
                if destino is None:
                    self._deseleccionar()
                elif destino[0] == "auto":
                    self._deseleccionar()
                    self._auto_sel_idx = destino[1]
                else:
                    self._seleccionar(*destino)
            finally:
                self._sel_lock = False
            if self.img_original:
                self.update_view()
        except Exception as e:
            print(f"[_on_tree_select] {e}")

    def _set_id_fila(self, idx_fila, nuevo):
        """Cambia el ID de la fila (tabla) y de su trazo (lienzo). Los IDs no se repiten."""
        nuevo = str(nuevo).strip()[:12]
        if not nuevo:
            return False
        destino = self._objeto_de_fila(idx_fila)
        if destino is None:
            return False
        if destino[0] == "auto":
            actual = self._historial_base[destino[1]][0]
        else:
            actual = self._obj(*destino).get("id", "")
        if nuevo.lower() != str(actual).lower() and nuevo.lower() in self._ids_en_uso():
            messagebox.showwarning("HJ", self._tr(f"El ID '{nuevo}' ya está en uso.",
                                                  f"The ID '{nuevo}' is already in use."))
            return False
        if destino[0] == "auto":
            base = self._historial_base
            r = base[destino[1]]
            base[destino[1]] = (nuevo,) + tuple(r[1:])
            if hasattr(self, "_tab_activa") and self._tab_activa in self._tabs:
                self._tabs[self._tab_activa]["historial"] = list(base)
        else:
            self._push_points_undo()
            self._obj(*destino)["id"] = nuevo
        self._sync_tabla()
        if self.img_original:
            self.update_view()
        return True

    def _editar_id_obj(self, kind, idx):
        fila = idx if kind == "auto" else self._fila_de_objeto(kind, idx)
        if fila is None:
            return
        if kind == "auto":
            actual = self._historial_base[idx][0]
        else:
            actual = self._obj(kind, idx).get("id", "")
        nuevo = simpledialog.askstring("Nanosystem", self._tr("ID de la medición (letras):",
                                                              "Measurement ID (letters):"),
                                       initialvalue=str(actual), parent=self.root)
        if nuevo is not None:
            self._set_id_fila(fila, nuevo)

    def _hit_id_label(self, x_c, y_c):
        try:
            for it in reversed(self.canvas.find_overlapping(x_c - 2, y_c - 2, x_c + 2, y_c + 2)):
                for tg in self.canvas.gettags(it):
                    if tg.startswith("idl_"):
                        _, kind, i = tg.split("_")
                        return kind, int(i)
        except Exception:
            pass
        return None

    def _dibujar_ids_figuras(self):
        """Etiqueta con el ID (letras) pegada a cada trazo / figura. Doble clic sobre ella = editar."""
        c = self.canvas
        c.delete("id_label")
        z = self.zoom_level
        F = ("Arial", 10, "bold")
        for kind, lista in (("forma", self.formas_guardadas), ("trazo", self.trazos_guardados)):
            sel_i = self.forma_sel_idx if kind == "forma" else self.trazo_sel_idx
            for i, sh in enumerate(lista):
                ident = str(sh.get("id") or "")
                if not ident:
                    continue
                try:
                    if kind == "forma":
                        x0, y0 = sh["p0"][0] * z, sh["p0"][1] * z
                        x1, y1 = sh["p1"][0] * z, sh["p1"][1] * z
                        if sh["tipo"] == "rect":
                            ax, ay = min(x0, x1), min(y0, y1)
                        else:
                            ax, ay = x0, y0 - math.hypot(x1 - x0, y1 - y0)
                    else:
                        pts = sh["puntos"]
                        pt = pts[1] if (sh.get("tipo") == "ang" and len(pts) > 1) else pts[0]
                        ax, ay = pt[0] * z, pt[1] * z
                except Exception:
                    continue
                sel = (i == sel_i)
                tags = ("id_label", f"idl_{kind}_{i}")
                t_ = c.create_text(ax, ay - 13, text=ident, fill="#FFD700" if sel else "white",
                                   font=F, tags=tags)
                bb = c.bbox(t_)
                if bb:
                    r_ = c.create_rectangle(bb[0] - 4, bb[1] - 2, bb[2] + 4, bb[3] + 2,
                                            fill="#0f172a", outline="#FFD700" if sel else "#38bdf8",
                                            width=2 if sel else 1, tags=tags)
                    c.tag_lower(r_, t_)

    def _sync_tabla(self):
        """Repuebla la tabla y las estadísticas a partir de las figuras actuales."""
        try:
            if hasattr(self, "tree"):
                self._refrescar_tabla()
                self.update_statistics()
        except Exception as e:
            print(f"[_sync_tabla] {e}")

    def _nombre_nueva_figura(self):
        try:
            return self.ent_nombre_medida.get().strip() or "Medida"
        except Exception:
            return "Medida"

    def texto(self):
        self._abrir_editor_texto()

    def _abrir_editor_texto(self, idx=None):
        editando = idx is not None
        obj = self.textos_interactivos[idx] if editando else None

        pop = tk.Toplevel(self.root)
        pop.title("Editar Texto" if editando else "Insertar Texto")
        pop.geometry("420x380")
        pop.configure(bg="#1e1e1e")
        pop.grab_set()
        sw, sh = pop.winfo_screenwidth(), pop.winfo_screenheight()
        pop.geometry(f"+{(sw-420)//2}+{(sh-380)//2}")

        fuentes_disponibles = ["Arial", "Times New Roman", "Courier New",
                               "Helvetica", "Verdana", "Calibri", "Comic Sans MS"]

        var_texto  = tk.StringVar(value=obj['contenido'] if editando else "")
        var_fuente = tk.StringVar(value=obj['fuente']    if editando else "Arial")
        var_size   = tk.IntVar(   value=obj['size']      if editando else 18)
        var_color  = tk.StringVar(value=obj['color']     if editando else "#39FF14")
        var_bold   = tk.BooleanVar(value=obj.get('bold', False)   if editando else False)
        var_italic = tk.BooleanVar(value=obj.get('italic', False) if editando else False)

        tk.Label(pop, text="✏️  Editor de Texto", font=("Arial", 13, "bold"),
                 bg="#1e1e1e", fg="#39FF14").pack(pady=(12, 6))

        frm_txt = tk.Frame(pop, bg="#1e1e1e")
        frm_txt.pack(fill="x", padx=20)
        tk.Label(frm_txt, text="Texto:", bg="#1e1e1e", fg="white").pack(anchor="w")
        ent = tk.Entry(frm_txt, textvariable=var_texto, width=40,
                       font=("Arial", 11), bg="#2d2d2d", fg="white", insertbackground="white")
        ent.pack(fill="x", pady=4)
        ent.focus_set()

        frm_fs = tk.Frame(pop, bg="#1e1e1e")
        frm_fs.pack(fill="x", padx=20, pady=4)
        tk.Label(frm_fs, text="Fuente:", bg="#1e1e1e", fg="white").grid(row=0, column=0, sticky="w")
        cb_fuente = ttk.Combobox(frm_fs, textvariable=var_fuente,
                                  values=fuentes_disponibles, state="readonly", width=20)
        cb_fuente.grid(row=0, column=1, padx=6)
        tk.Label(frm_fs, text="Tamaño:", bg="#1e1e1e", fg="white").grid(row=0, column=2, sticky="w", padx=(10,0))
        sp_size = tk.Spinbox(frm_fs, from_=6, to=120, textvariable=var_size,
                              width=5, bg="#2d2d2d", fg="white", buttonbackground="#444")
        sp_size.grid(row=0, column=3, padx=4)

        frm_bi = tk.Frame(pop, bg="#1e1e1e")
        frm_bi.pack(fill="x", padx=20, pady=2)
        tk.Checkbutton(frm_bi, text="Negrita", variable=var_bold,
                       bg="#1e1e1e", fg="white", selectcolor="#333",
                       activebackground="#1e1e1e", activeforeground="white").pack(side="left", padx=6)
        tk.Checkbutton(frm_bi, text="Cursiva", variable=var_italic,
                       bg="#1e1e1e", fg="white", selectcolor="#333",
                       activebackground="#1e1e1e", activeforeground="white").pack(side="left", padx=6)

        frm_col = tk.Frame(pop, bg="#1e1e1e")
        frm_col.pack(fill="x", padx=20, pady=6)
        tk.Label(frm_col, text="Color:", bg="#1e1e1e", fg="white").pack(side="left")
        lbl_muestra = tk.Label(frm_col, bg=var_color.get(), width=4, relief="groove")
        lbl_muestra.pack(side="left", padx=8)

        def elegir_color():
            c = colorchooser.askcolor(color=var_color.get(), title="Elegir color")[1]
            if c:
                var_color.set(c)
                lbl_muestra.config(bg=c)

        tk.Button(frm_col, text="🎨 Elegir color", command=elegir_color,
                  bg="#333", fg="white", relief="flat").pack(side="left")

        lbl_preview = tk.Label(pop, text="Vista previa", bg="#000000", fg="#39FF14",
                               width=36, height=3, relief="groove")
        lbl_preview.pack(pady=8)

        def actualizar_preview(*_):
            estilo = ""
            if var_bold.get():   estilo += "bold "
            if var_italic.get(): estilo += "italic"
            estilo = estilo.strip() or "normal"
            try:
                lbl_preview.config(
                    text=var_texto.get() or "Vista previa",
                    font=(var_fuente.get(), min(var_size.get(), 24), estilo),
                    fg=var_color.get()
                )
            except Exception as e:
                print(f"[preview] {e}")

        var_texto.trace_add("write",  actualizar_preview)
        var_fuente.trace_add("write", actualizar_preview)
        var_size.trace_add("write",   actualizar_preview)
        var_bold.trace_add("write",   actualizar_preview)
        var_italic.trace_add("write", actualizar_preview)
        actualizar_preview()

        frm_btn = tk.Frame(pop, bg="#1e1e1e")
        frm_btn.pack(pady=10)

        def confirmar():
            contenido = var_texto.get().strip()
            if not contenido:
                messagebox.showwarning("Aviso", "Escribe algún texto.", parent=pop)
                return
            estilo = ""
            if var_bold.get():   estilo += "bold "
            if var_italic.get(): estilo += "italic"
            estilo = estilo.strip() or "normal"
            self._push_points_undo()
            if editando:
                self.textos_interactivos[idx].update({
                    'contenido': contenido, 'fuente': var_fuente.get(),
                    'size': var_size.get(), 'color': var_color.get(),
                    'bold': var_bold.get(), 'italic': var_italic.get(), 'estilo': estilo
                })
            else:
                cx = (self.canvas.winfo_width()  / 2) / self.zoom_level
                cy = (self.canvas.winfo_height() / 2) / self.zoom_level
                self.textos_interactivos.append({
                    'pos': (cx, cy), 'contenido': contenido, 'fuente': var_fuente.get(),
                    'size': var_size.get(), 'color': var_color.get(),
                    'bold': var_bold.get(), 'italic': var_italic.get(), 'estilo': estilo
                })
            self.update_view()
            pop.destroy()

        def eliminar():
            if editando and messagebox.askyesno("Eliminar", "¿Eliminar este texto?", parent=pop):
                self._push_points_undo()
                self.textos_interactivos.pop(idx)
                self._deseleccionar()
                self.update_view()
                pop.destroy()

        tk.Button(frm_btn, text="✅ Aceptar", command=confirmar,
                  bg="#28a745", fg="white", font=("Arial", 10, "bold"),
                  relief="flat", padx=12).pack(side="left", padx=8)
        if editando:
            tk.Button(frm_btn, text="🗑️ Eliminar", command=eliminar,
                      bg="#dc3545", fg="white", font=("Arial", 10, "bold"),
                      relief="flat", padx=12).pack(side="left", padx=8)
        tk.Button(frm_btn, text="Cancelar", command=pop.destroy,
                  bg="#555", fg="white", relief="flat", padx=10).pack(side="left", padx=8)

    def redibujar_textos_canvas(self):
        self.canvas.delete("texto_interactivo")
        for i, txt_obj in enumerate(self.textos_interactivos):
            tx = txt_obj['pos'][0] * self.zoom_level
            ty = txt_obj['pos'][1] * self.zoom_level
            size_zoom = max(6, int(txt_obj['size'] * self.zoom_level))
            estilo = txt_obj.get('estilo', 'normal')
            fuente = txt_obj.get('fuente', 'Arial')
            self.canvas.create_text(
                tx, ty, text=txt_obj['contenido'], fill=txt_obj['color'],
                font=(fuente, size_zoom, estilo), anchor="nw",
                tags=("texto_interactivo", f"txt_{i}")
            )
            if i == self.texto_seleccionado_idx:      # texto seleccionado: marco y asa para agrandarlo
                bb = self.canvas.bbox(f"txt_{i}")
                if bb:
                    rh = self.RADIO_HANDLE
                    self.canvas.create_rectangle(bb[0] - 3, bb[1] - 3, bb[2] + 3, bb[3] + 3,
                                                 outline="#FFD700", dash=(4, 3),
                                                 tags=("texto_interactivo", "sel_texto"))
                    self.canvas.create_rectangle(bb[2] + 3 - rh, bb[3] + 3 - rh,
                                                 bb[2] + 3 + rh, bb[3] + 3 + rh,
                                                 fill="#FFD700", outline="black",
                                                 tags=("texto_interactivo", "sel_texto"))

    # ─────────────────────────────────────────────
    #  FORMAS PERSISTENTES (rectángulo / círculo que no se borran
    #  al dibujar la siguiente; se pueden mover y redimensionar)
    # ─────────────────────────────────────────────
    def _guardar_forma_persistente(self, tipo, p0, p1):
        """Convierte el trazo actual (2 puntos, en coords reales de imagen)
        en una forma persistente que queda visible aunque se empiece a
        dibujar otra. No participa en 'GUARDAR EN TABLA'/historial; es
        solo una anotación/guía visual que el usuario puede mover o
        redimensionar luego con '🖱️ Mover/Redimensionar Forma'."""
        self.formas_guardadas.append({"tipo": tipo, "p0": p0, "p1": p1,
                                      "nombre": self._nombre_nueva_figura(), "seq": time.time(),
                                      "id": self._nuevo_id()})
        self._sync_tabla()

    # ─────────────────────────────────────────────
    #  TRAZOS PERSISTENTES (línea recta / mano alzada / ángulo / distancia
    #  que no se borran al cambiar de herramienta ni al separar el trazo
    #  con Ctrl+X)
    # ─────────────────────────────────────────────
    def _guardar_trazo_persistente(self, tipo, puntos):
        """Convierte el trazo actual (self.points, en coords reales de
        imagen) en un trazo persistente que queda visible en el lienzo
        aunque se cambie de herramienta o se empiece el siguiente trazo.
        Al igual que las formas guardadas (rect/circ), no participa en
        'GUARDAR EN TABLA'/historial; es una anotación/guía visual."""
        if len(puntos) < 2:
            return
        self.trazos_guardados.append({"tipo": tipo, "puntos": list(puntos),
                                      "nombre": self._nombre_nueva_figura(), "seq": time.time(),
                                      "id": self._nuevo_id()})
        self._sync_tabla()

    def _dibujar_trazo_generico(self, puntos, tipo, tag_principal, color_linea="#00ff00", color_texto="#39FF14",
                                grosor=2, dash=None):
        """Dibuja un trazo (línea recta/mano alzada/ángulo/distancia) en el
        lienzo a partir de una lista de puntos en coords reales de imagen.
        Se usa tanto para el trazo EN CURSO (draw_trace) como para los
        trazos YA GUARDADOS (dibujar_trazos_canvas), pasando un tag
        distinto en cada caso para poder borrarlos/redibujarlos por
        separado."""
        if not puntos:
            return
        pts = [(p[0] * self.zoom_level, p[1] * self.zoom_level) for p in puntos]
        u = self.unidad_actual.get()
        F_MED = ("Arial", 10, "bold")
        if tipo == "ang" and len(pts) >= 2:
            self.canvas.create_line(pts[:3], fill=color_linea, width=grosor, dash=dash, tags=tag_principal)
            if len(puntos) >= 3:
                p1, p2, p3 = puntos[0], puntos[1], puntos[2]
                a = math.atan2(p1[1] - p2[1], p1[0] - p2[0])
                b = math.atan2(p3[1] - p2[1], p3[0] - p2[0])
                deg = abs(math.degrees(a - b))
                if deg > 180:
                    deg = 360 - deg
                self.canvas.create_text(
                    pts[1][0] + 12, pts[1][1] - 12,
                    text=f"Ángulo: {deg:.2f}°",
                    fill=color_texto, font=F_MED, anchor="w", tags=tag_principal)
        elif tipo == "distancia":
            for p in pts:
                self.canvas.create_oval(p[0] - 3, p[1] - 3, p[0] + 3, p[1] + 3,
                                         fill=color_texto, outline="white", tags=tag_principal)
            if len(pts) >= 2:
                self.canvas.create_line(pts[0], pts[1], fill=color_texto, width=grosor, dash=dash, tags=tag_principal)
                if len(pts) == 3:
                    p1, p2, p3 = puntos
                    dx, dy = p2[0] - p1[0], p2[1] - p1[1]
                    mag = math.sqrt(dx ** 2 + dy ** 2)
                    if mag != 0:
                        nx, ny = -dy / mag, dx / mag
                        dist_px = (p3[0] - p1[0]) * nx + (p3[1] - p1[1]) * ny
                        p4 = (p1[0] + nx * dist_px, p1[1] + ny * dist_px)
                        p5 = (p2[0] + nx * dist_px, p2[1] + ny * dist_px)
                        self.canvas.create_line(
                            p4[0] * self.zoom_level, p4[1] * self.zoom_level,
                            p5[0] * self.zoom_level, p5[1] * self.zoom_level,
                            fill=color_texto, width=grosor, dash=dash, tags=tag_principal)
                        mid1 = ((p1[0] + p2[0]) / 2 * self.zoom_level,
                                (p1[1] + p2[1]) / 2 * self.zoom_level)
                        mid2 = ((p4[0] + p5[0]) / 2 * self.zoom_level,
                                (p4[1] + p5[1]) / 2 * self.zoom_level)
                        self.canvas.create_line(mid1, mid2, fill="yellow", width=1,
                                                 dash=(4, 2), tags=tag_principal)
                        dist_real = abs(dist_px) * self.pixel_ratio
                        self.canvas.create_text(
                            mid2[0] + 10, mid2[1],
                            text=f"{dist_real:.2f} {u}",
                            fill=color_texto, font=F_MED,
                            anchor="w", tags=tag_principal)
        else:
            # "puntos" (línea recta / polígono) y "mano_alzada"
            if len(pts) >= 2:
                self.canvas.create_line(pts, fill=color_linea, width=grosor, dash=dash, tags=tag_principal)
                p_r = sum(math.dist(puntos[i], puntos[i + 1])
                          for i in range(len(puntos) - 1)) * self.pixel_ratio
                self.canvas.create_text(
                    pts[-1][0] + 10, pts[-1][1],
                    text=f"Long: {p_r:.2f} {u}",
                    fill=color_texto, font=F_MED, anchor="w", tags=tag_principal)
        for p in pts:
            self.canvas.create_oval(p[0] - 2, p[1] - 2, p[0] + 2, p[1] + 2,
                                     fill="red", outline="white", tags=tag_principal)

    def dibujar_trazos_canvas(self):
        """Dibuja los trazos guardados (línea/mano alzada/ángulo/distancia). El trazo
        seleccionado se resalta y muestra sus puntos para poder reajustarlos."""
        self.canvas.delete("trazo_guardado")
        z = self.zoom_level
        for i, trazo in enumerate(self.trazos_guardados):
            sel = (i == getattr(self, "trazo_sel_idx", None))
            col = "#FFD700" if sel else trazo.get("color", "#00bfff")
            self._dibujar_trazo_generico(
                trazo["puntos"], trazo["tipo"], "trazo_guardado",
                color_linea=col, color_texto=col,
                grosor=trazo.get("grosor", 2), dash=trazo.get("dash"))
            if sel:
                rh = self.RADIO_HANDLE
                for p in trazo["puntos"]:
                    hx, hy = p[0] * z, p[1] * z
                    self.canvas.create_rectangle(hx - rh, hy - rh, hx + rh, hy + rh,
                                                 fill="#FFD700", outline="black",
                                                 tags=("forma_handle", "trazo_guardado"))

    def dibujar_formas_canvas(self):
        """Dibuja todas las formas guardadas + sus 'handles' (puntos de
        agarre en las esquinas) para poder redimensionarlas.
        CORRECCIÓN: también recalcula y dibuja la etiqueta de medida
        (ancho×alto/Área o Radio/Área) de cada forma en cada refresco,
        para que el número nunca desaparezca y siempre refleje el
        tamaño ACTUAL de la figura (incluso tras moverla o
        redimensionarla)."""
        self.canvas.delete("forma_guardada")
        self.canvas.delete("forma_handle")
        u = self.unidad_actual.get()
        F_MED = ("Arial", 10, "bold")
        for i, forma in enumerate(self.formas_guardadas):
            p0 = forma["p0"]
            p1 = forma["p1"]
            x0, y0 = p0[0] * self.zoom_level, p0[1] * self.zoom_level
            x1, y1 = p1[0] * self.zoom_level, p1[1] * self.zoom_level
            seleccionada = (i == self.forma_sel_idx)
            color = forma.get("color", "#00ff00")
            if seleccionada:
                color = "#FFD700"
            grosor = forma.get("grosor", 2)
            dash = forma.get("dash")
            if forma["tipo"] == "rect":
                self.canvas.create_rectangle(
                    x0, y0, x1, y1, outline=color, width=grosor, dash=dash,
                    tags=("forma_guardada", f"forma_{i}"))
                w_r = abs(p1[0] - p0[0]) * self.pixel_ratio
                h_r = abs(p1[1] - p0[1]) * self.pixel_ratio
                area_r = w_r * h_r
                tx, ty = max(x0, x1) + 10, min(y0, y1)
                texto = f"{w_r:.2f} × {h_r:.2f} {u}\nÁrea: {area_r:.2f} {u}²"
            else:  # circ: p0 = centro, p1 = borde
                r = math.dist((x0, y0), (x1, y1))
                self.canvas.create_oval(
                    x0 - r, y0 - r, x0 + r, y0 + r,
                    outline=color, width=grosor, dash=dash,
                    tags=("forma_guardada", f"forma_{i}"))
                r_r = math.dist(p0, p1) * self.pixel_ratio
                area_r = math.pi * (r_r ** 2)
                tx, ty = x0 + r + 10, y0
                texto = f"R: {r_r:.2f} {u}  Diám: {r_r * 2:.2f} {u}\nÁrea: {area_r:.2f} {u}²"
            self.canvas.create_text(
                tx, ty, text=texto, fill=color if seleccionada else "#39FF14",
                font=F_MED, anchor="w", tags=("forma_guardada", f"forma_{i}"))
            if seleccionada:
                rh = self.RADIO_HANDLE
                for hx, hy in ((x0, y0), (x1, y1)):
                    self.canvas.create_rectangle(
                        hx - rh, hy - rh, hx + rh, hy + rh,
                        fill="#FFD700", outline="black",
                        tags=("forma_handle", f"forma_{i}"))

    # ─────────────────────────────────────────────
    #  EDICIÓN DIRECTA: un clic = seleccionar y mover; doble clic = ajustes
    #  (clic izquierdo o derecho, sobre figuras, trazos y textos)
    # ─────────────────────────────────────────────
    @staticmethod
    def _dist_punto_segmento(px, py, a, b):
        ax, ay = a
        bx, by = b
        dx, dy = bx - ax, by - ay
        l2 = dx * dx + dy * dy
        if l2 == 0:
            return math.hypot(px - ax, py - ay)
        t = max(0.0, min(1.0, ((px - ax) * dx + (py - ay) * dy) / l2))
        return math.hypot(px - (ax + t * dx), py - (ay + t * dy))

    def _dist_a_forma(self, f, x_c, y_c):
        z = self.zoom_level
        x0, y0 = f["p0"][0] * z, f["p0"][1] * z
        x1, y1 = f["p1"][0] * z, f["p1"][1] * z
        if f["tipo"] == "rect":
            xmin, xmax = sorted((x0, x1))
            ymin, ymax = sorted((y0, y1))
            dx = max(xmin - x_c, 0, x_c - xmax)
            dy = max(ymin - y_c, 0, y_c - ymax)
            if dx or dy:
                return math.hypot(dx, dy)
            return min(x_c - xmin, xmax - x_c, y_c - ymin, ymax - y_c)
        r = math.hypot(x1 - x0, y1 - y0)
        return abs(math.hypot(x_c - x0, y_c - y0) - r)

    def _dist_a_trazo(self, tr, x_c, y_c):
        z = self.zoom_level
        real = tr["puntos"]
        pts = [(p[0] * z, p[1] * z) for p in real]
        if not pts:
            return 1e9
        mejor = min(math.hypot(x_c - p[0], y_c - p[1]) for p in pts)
        tipo = tr.get("tipo")
        segs = []
        if tipo == "distancia":
            if len(pts) >= 2:
                segs.append((pts[0], pts[1]))
            if len(real) >= 3:
                p1, p2, p3 = real[0], real[1], real[2]
                dx, dy = p2[0] - p1[0], p2[1] - p1[1]
                mag = math.hypot(dx, dy)
                if mag:
                    nx, ny = -dy / mag, dx / mag
                    d = (p3[0] - p1[0]) * nx + (p3[1] - p1[1]) * ny
                    p4 = ((p1[0] + nx * d) * z, (p1[1] + ny * d) * z)
                    p5 = ((p2[0] + nx * d) * z, (p2[1] + ny * d) * z)
                    segs.append((p4, p5))
        elif tipo == "ang":
            segs = [(pts[i], pts[i + 1]) for i in range(min(len(pts), 3) - 1)]
        else:
            segs = [(pts[i], pts[i + 1]) for i in range(len(pts) - 1)]
        for a, b in segs:
            mejor = min(mejor, self._dist_punto_segmento(x_c, y_c, a, b))
        return mejor

    def _obj(self, kind, idx):
        lista = {"forma": self.formas_guardadas, "trazo": self.trazos_guardados,
                 "texto": self.textos_interactivos, "dibujo": self.dibujos_guardados}.get(kind)
        if lista is None or idx is None or not (0 <= idx < len(lista)):
            return None
        return lista[idx]

    def _hit_objeto(self, x_c, y_c, tol=9, solo_dibujos=False):
        """Busca bajo el cursor: asas del objeto seleccionado, textos, figuras y trazos.
        Devuelve (tipo, índice, asa) o None."""
        if solo_dibujos:                  # herramienta de dibujo activa: solo cuentan los dibujos
            return self._hit_dibujo_asa(x_c, y_c) or self._hit_dibujo_cuerpo(x_c, y_c, tol)
        z = self.zoom_level
        rh = self.RADIO_HANDLE + 4
        i = self.forma_sel_idx
        if i is not None and 0 <= i < len(self.formas_guardadas):
            f = self.formas_guardadas[i]
            for h, p in ((0, f["p0"]), (1, f["p1"])):
                if abs(x_c - p[0] * z) <= rh and abs(y_c - p[1] * z) <= rh:
                    return ("forma", i, h)
        i = self.trazo_sel_idx
        if i is not None and 0 <= i < len(self.trazos_guardados):
            for h, p in enumerate(self.trazos_guardados[i]["puntos"]):
                if abs(x_c - p[0] * z) <= rh and abs(y_c - p[1] * z) <= rh:
                    return ("trazo", i, h)
        _ha = self._hit_dibujo_asa(x_c, y_c)
        if _ha is not None:
            return _ha
        i = self.texto_seleccionado_idx
        if i is not None and 0 <= i < len(self.textos_interactivos):
            bb = self.canvas.bbox(f"txt_{i}")
            if bb and abs(x_c - (bb[2] + 3)) <= rh and abs(y_c - (bb[3] + 3)) <= rh:
                return ("texto", i, "size")
        lab = self._hit_id_label(x_c, y_c)
        if lab is not None:
            return (lab[0], lab[1], None)
        for i in range(len(self.textos_interactivos) - 1, -1, -1):
            bb = self.canvas.bbox(f"txt_{i}")
            if bb and bb[0] - 3 <= x_c <= bb[2] + 3 and bb[1] - 3 <= y_c <= bb[3] + 3:
                return ("texto", i, None)
        for i in range(len(self.formas_guardadas) - 1, -1, -1):
            if self._dist_a_forma(self.formas_guardadas[i], x_c, y_c) <= tol:
                return ("forma", i, None)
        for i in range(len(self.trazos_guardados) - 1, -1, -1):
            if self._dist_a_trazo(self.trazos_guardados[i], x_c, y_c) <= tol:
                return ("trazo", i, None)
        return self._hit_dibujo_cuerpo(x_c, y_c, tol)      # los dibujos quedan debajo de todo lo demás

    def _deseleccionar(self):
        self.forma_sel_idx = None
        self.forma_sel_handle = None
        self.trazo_sel_idx = None
        self.texto_seleccionado_idx = None
        self.dibujo_sel_idx = None
        self._drag = None
        self._auto_sel_idx = None
        self._resaltar_fila_seleccion()

    def _hay_seleccion(self):
        return (self.forma_sel_idx is not None or self.trazo_sel_idx is not None
                or self.texto_seleccionado_idx is not None or self.dibujo_sel_idx is not None)

    def _seleccionar(self, kind, idx):
        self._deseleccionar()
        if kind == "forma":
            self.forma_sel_idx = idx
        elif kind == "trazo":
            self.trazo_sel_idx = idx
        elif kind == "dibujo":
            self.dibujo_sel_idx = idx
        else:
            self.texto_seleccionado_idx = idx
        self._resaltar_fila_seleccion()

    def _presionar_objeto(self, event, solo_dibujos=False):
        """Clic (izquierdo o derecho) sobre una figura/trazo/texto: lo selecciona y prepara
        el arrastre. Devuelve True si tomó el clic."""
        if not self.img_original:
            return False
        x_c = self.canvas.canvasx(event.x)
        y_c = self.canvas.canvasy(event.y)
        try:
            self.canvas.focus_set()
        except Exception:
            pass
        hit = self._hit_objeto(x_c, y_c, solo_dibujos=solo_dibujos)
        if hit is None:
            if self._hay_seleccion():
                self._deseleccionar()
                self.update_view()
            return False
        kind, idx, handle = hit
        self._seleccionar(kind, idx)
        z = self.zoom_level
        self._drag = {"kind": kind, "idx": idx, "handle": handle,
                      "last": (x_c / z, y_c / z), "press": (event.x, event.y), "moved": False}
        if kind == "dibujo" and handle == "rot":
            _o = self.dibujos_guardados[idx]
            _c = self._dib_centro(_o)
            self._drag["c"] = _c
            self._drag["a0"] = math.atan2(y_c / z - _c[1], x_c / z - _c[0])
            self._drag["rot0"] = float(_o.get("rot", 0) or 0)
            self._drag["p0"] = _o.get("p0")
            self._drag["p1"] = _o.get("p1")
            self._drag["pts0"] = [tuple(p) for p in (_o.get("puntos") or [])]
        elif kind == "dibujo" and handle is not None:
            _o = self.dibujos_guardados[idx]
            _tp = _DIB_CAT[_o["forma"]]["tipo"]
            if _tp == "box":
                self._drag["fijo"] = self._dib_handles(_o)[(handle + 2) % 4]   # esquina opuesta (fija)
            elif _tp == "line":
                self._drag["fijo"] = self._dib_handles(_o)[1 - handle]         # otro extremo (fijo)
        if kind == "texto" and handle == "size":
            bb = self.canvas.bbox(f"txt_{idx}")
            self._drag["size0"] = self.textos_interactivos[idx]["size"]
            self._drag["x0"] = bb[0]
            self._drag["w0"] = max(1.0, bb[2] - bb[0])
        self.update_view()
        return True

    def _limitar_a_imagen(self, x, y):
        """Recorta un punto (coordenadas de imagen) al área de la imagen."""
        W, H = self.img_original.size
        return (min(max(x, 0.0), float(W)), min(max(y, 0.0), float(H)))

    def _caja_medida(self, obj):
        """Caja (xmin, ymin, xmax, ymax) de una figura/trazo de medición."""
        if "puntos" in obj:
            pts = obj["puntos"]
            xs, ys = [p[0] for p in pts], [p[1] for p in pts]
            return min(xs), min(ys), max(xs), max(ys)
        p0, p1 = obj["p0"], obj["p1"]
        if obj.get("tipo") == "circ":
            r = math.dist(p0, p1)
            return p0[0] - r, p0[1] - r, p0[0] + r, p0[1] + r
        return min(p0[0], p1[0]), min(p0[1], p1[1]), max(p0[0], p1[0]), max(p0[1], p1[1])

    def _arrastrar_objeto(self, event):
        d = self._drag
        if not d:
            return False
        z = self.zoom_level
        x_c = self.canvas.canvasx(event.x)
        x_real = x_c / z
        y_real = self.canvas.canvasy(event.y) / z
        if not d["moved"]:
            if math.hypot(event.x - d["press"][0], event.y - d["press"][1]) < 3:
                return True
            self._push_points_undo()          # estado ANTES del primer cambio
            d["moved"] = True
        dx, dy = x_real - d["last"][0], y_real - d["last"][1]
        d["last"] = (x_real, y_real)
        kind, idx, h = d["kind"], d["idx"], d["handle"]
        obj = self._obj(kind, idx)
        if obj is None:
            return True
        if kind in ("forma", "trazo"):               # las mediciones no salen de la imagen
            if h is None:
                try:
                    W_i, H_i = self.img_original.size
                    x0b, y0b, x1b, y1b = self._caja_medida(obj)
                    dx = max(-x0b, min(W_i - x1b, dx))
                    dy = max(-y0b, min(H_i - y1b, dy))
                except Exception:
                    pass
            else:
                x_real, y_real = self._limitar_a_imagen(x_real, y_real)
        if kind == "forma":
            if h is None:
                obj["p0"] = (obj["p0"][0] + dx, obj["p0"][1] + dy)
                obj["p1"] = (obj["p1"][0] + dx, obj["p1"][1] + dy)
            else:
                obj["p0" if h == 0 else "p1"] = (x_real, y_real)
            obj.pop("ov", None)
        elif kind == "trazo":
            if h is None:
                obj["puntos"] = [(p[0] + dx, p[1] + dy) for p in obj["puntos"]]
            else:
                obj["puntos"][h] = (x_real, y_real)
            obj.pop("ov", None)
        elif kind == "dibujo":
            d["shift"] = bool(getattr(event, "state", 0) & 0x1)
            self._dib_mover(obj, h, dx, dy, x_real, y_real, d)
        else:
            if h == "size":
                ancho = max(4.0, x_c - d["x0"])
                obj["size"] = int(max(6, min(300, round(d["size0"] * ancho / d["w0"]))))
            else:
                obj["pos"] = (obj["pos"][0] + dx, obj["pos"][1] + dy)
        self.update_view()
        return True

    def _soltar_objeto(self):
        d = self._drag
        self._drag = None
        if d and d["moved"]:
            self._sync_tabla()
            self.update_view()

    def _on_click_der(self, event):
        if getattr(self, "_modo_mano", False) or getattr(self, "_roi_modo", False):
            return
        self._presionar_objeto(event)

    def _on_drag_der(self, event):
        self._arrastrar_objeto(event)

    def _on_release_der(self, event):
        self._soltar_objeto()

    def _on_doble(self, event):
        """Doble clic: sobre una figura/texto abre sus ajustes; sobre un trazo en curso lo termina."""
        if (getattr(self, "_modo_mano", False) or getattr(self, "_roi_modo", False)
                or not self.img_original):
            return self.on_click(event)
        x_c = self.canvas.canvasx(event.x)
        y_c = self.canvas.canvasy(event.y)
        lab = self._hit_id_label(x_c, y_c)
        if lab is not None:                       # doble clic sobre el ID del trazo: editarlo
            self._seleccionar(*lab)
            self.update_view()
            self._editar_id_obj(*lab)
            return "break"
        if self._dib_forma and self._dib_pts:      # polilínea / forma libre en curso: doble clic = terminar
            self._dib_finalizar_en_curso()
            return "break"
        hit = self._hit_objeto(x_c, y_c)
        if hit is not None:
            kind, idx, _ = hit
            self._seleccionar(kind, idx)
            self.update_view()
            self._abrir_ajustes_objeto(kind, idx, event)
            return "break"
        if self.modo.get() in ("puntos", "mano_alzada") and len(self.points) >= 2:
            self._finalizar_trazo_actual()
            return "break"
        return self.on_click(event)

    def _enlazar_edicion(self):
        c = self.canvas
        c.bind("<Double-Button-1>", self._on_doble)
        c.bind("<Button-3>", self._on_click_der)
        c.bind("<B3-Motion>", self._on_drag_der)
        c.bind("<ButtonRelease-3>", self._on_release_der)
        c.bind("<Double-Button-3>", self._on_doble)
        c.bind("<Delete>", self._eliminar_seleccion)

    def _tr(self, es, en):
        return es if self.idioma == "ES" else en

    def _abrir_ajustes_objeto(self, kind, idx, event):
        """Doble clic: texto -> editor de texto; figura/trazo -> menú flotante de ajustes."""
        if kind == "texto":
            self._abrir_editor_texto(idx=idx)
            return
        if kind == "dibujo":
            self._dib_menu_ajustes(idx, event)
            return
        menu = tk.Menu(self.canvas, tearoff=0)
        menu.add_command(label=self._tr("Cambiar ID…", "Change ID…"),
                         command=lambda: self._editar_id_obj(kind, idx))
        menu.add_command(label=self._tr("Cambiar nombre…", "Rename…"),
                         command=lambda: self._renombrar_obj(kind, idx))
        menu.add_command(label=self._tr("Grosor de línea…", "Line width…"),
                         command=lambda: self._cambiar_grosor_obj(kind, idx))
        menu.add_command(label=self._tr("Color de línea…", "Line color…"),
                         command=lambda: self._cambiar_color_obj(kind, idx))
        menu.add_command(label=self._tr("Alternar línea sólida / punteada", "Toggle solid / dashed line"),
                         command=lambda: self._alternar_estilo_obj(kind, idx))
        menu.add_separator()
        menu.add_command(label=self._tr("Eliminar", "Delete"), command=self._eliminar_seleccion)
        menu.tk_popup(event.x_root, event.y_root)

    def _renombrar_obj(self, kind, idx):
        o = self._obj(kind, idx)
        if o is None:
            return
        nuevo = simpledialog.askstring("Nanosystem", self._tr("Nombre de la medición:", "Measurement name:"),
                                       initialvalue=o.get("nombre", ""), parent=self.root)
        if nuevo is not None and nuevo.strip():
            self._push_points_undo()
            o["nombre"] = nuevo.strip()
            self._sync_tabla()

    def _cambiar_grosor_obj(self, kind, idx):
        o = self._obj(kind, idx)
        if o is None:
            return
        nuevo = simpledialog.askinteger("Nanosystem", self._tr("Grosor de línea (1-10 px):", "Line width (1-10 px):"),
                                        initialvalue=o.get("grosor", 2), minvalue=1, maxvalue=10,
                                        parent=self.root)
        if nuevo is not None:
            self._push_points_undo()
            o["grosor"] = nuevo
            self.update_view()

    def _cambiar_color_obj(self, kind, idx):
        o = self._obj(kind, idx)
        if o is None:
            return
        actual = o.get("color", "#00ff00" if kind == "forma" else "#00bfff")
        color = colorchooser.askcolor(color=actual, title=self._tr("Color de línea", "Line color"),
                                      parent=self.root)
        if color and color[1]:
            self._push_points_undo()
            o["color"] = color[1]
            self.update_view()

    def _alternar_estilo_obj(self, kind, idx):
        o = self._obj(kind, idx)
        if o is None:
            return
        self._push_points_undo()
        o["dash"] = None if o.get("dash") else (6, 4)
        self.update_view()

    def _eliminar_seleccion(self, event=None):
        """Suprimir / menú: elimina la figura, trazo o texto seleccionado (y su fila de la tabla)."""
        if self.forma_sel_idx is not None and 0 <= self.forma_sel_idx < len(self.formas_guardadas):
            self._push_points_undo()
            del self.formas_guardadas[self.forma_sel_idx]
        elif self.trazo_sel_idx is not None and 0 <= self.trazo_sel_idx < len(self.trazos_guardados):
            self._push_points_undo()
            del self.trazos_guardados[self.trazo_sel_idx]
        elif self.dibujo_sel_idx is not None and 0 <= self.dibujo_sel_idx < len(self.dibujos_guardados):
            self._push_points_undo()
            del self.dibujos_guardados[self.dibujo_sel_idx]
        elif (self.texto_seleccionado_idx is not None
              and 0 <= self.texto_seleccionado_idx < len(self.textos_interactivos)):
            self._push_points_undo()
            del self.textos_interactivos[self.texto_seleccionado_idx]
        else:
            return
        self._deseleccionar()
        self._sync_tabla()
        self.update_view()
        return "break"

    def eliminar_forma_seleccionada(self):
        self._eliminar_seleccion()

    # ═════════════════════════════════════════════════════════════════
    #  DIBUJO (Análisis > Dibujo): formas, líneas, flechas, llaves…
    #  Capa independiente: NO mide, NO lleva ID/nombre y NO entra a la
    #  tabla de mediciones. Se puede mover, redimensionar, recolorear,
    #  rellenar, cambiar de grosor, deshacer/rehacer y eliminar.
    # ═════════════════════════════════════════════════════════════════
    def _dib_modo_activo(self):
        try:
            m = self.modo.get()
        except Exception:
            return None
        return m[4:] if isinstance(m, str) and m.startswith("dib:") else None

    def _dib_elegir(self, forma):
        """Activa una herramienta de dibujo (desde el menú Análisis > Dibujo)."""
        self._set_modo_puntero("cursor")
        self.modo.set("dib:" + forma)
        self._aplicar_cursor_modo()

    def _cursor_modo(self):
        if getattr(self, "_modo_mano", False):
            return "hand2"
        return "crosshair" if self._dib_modo_activo() else ""

    # ── Geometría ────────────────────────────────────────────────────
    def _dib_partes(self, d, abierto=False):
        """Partes del dibujo en coordenadas de IMAGEN."""
        f = d.get("forma")
        info = _DIB_CAT.get(f)
        if not info:
            return []
        tipo = info["tipo"]
        if tipo in ("free", "poly"):
            pts = [tuple(p) for p in (d.get("puntos") or [])]
            return [{"pts": pts, "closed": (f == "poligono" and not abierto),
                     "smooth": False, "nofill": False, "arrow": None}]
        (x0, y0), (x1, y1) = d["p0"], d["p1"]
        giro = int(d.get("giro", 0)) % 4
        if tipo == "line":
            if f in ("codo", "codo_f", "curva", "curva_f"):
                if giro % 2:
                    ym = (y0 + y1) / 2
                    pts = [(x0, y0), (x0, ym), (x1, ym), (x1, y1)]
                else:
                    xm = (x0 + x1) / 2
                    pts = [(x0, y0), (xm, y0), (xm, y1), (x1, y1)]
            else:
                pts = [(x0, y0), (x1, y1)]
            arrow = "last" if f in ("flecha", "codo_f", "curva_f") else ("both" if f == "flecha2" else None)
            return self._dib_rotar_partes(d, [{"pts": pts, "closed": False, "smooth": f in ("curva", "curva_f"),
                                               "nofill": True, "arrow": arrow}])
        xa, xb = sorted((x0, x1))
        ya, yb = sorted((y0, y1))
        w, h = max(xb - xa, 1e-6), max(yb - ya, 1e-6)
        # si la imagen se giró (90°), la forma se gira con ella
        gw, gh = (h, w) if giro % 2 else (w, h)
        partes = []
        for p in info["gen"](gw, gh):
            q = dict(p)
            up = list(p["pts"])
            for _ in range(giro):
                up = [(1 - v, u) for u, v in up]     # 90° horario en el cuadro unitario
            q["pts"] = [(xa + u * w, ya + v * h) for u, v in up]
            partes.append(q)
        return self._dib_rotar_partes(d, partes)

    # ── Rotación libre (asa circular arriba del dibujo, como en Word) ──
    @staticmethod
    def _rot_pt(p, c, ang_deg):
        a = math.radians(ang_deg)
        ca, sa = math.cos(a), math.sin(a)
        dx, dy = p[0] - c[0], p[1] - c[1]
        return (c[0] + dx * ca - dy * sa, c[1] + dx * sa + dy * ca)

    @staticmethod
    def _dib_centro(d):
        """Centro de giro del dibujo (coordenadas de imagen)."""
        if d.get("p0") is not None and d.get("p1") is not None:
            return ((d["p0"][0] + d["p1"][0]) / 2.0, (d["p0"][1] + d["p1"][1]) / 2.0)
        pts = d.get("puntos") or []
        if not pts:
            return (0.0, 0.0)
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        return ((min(xs) + max(xs)) / 2.0, (min(ys) + max(ys)) / 2.0)

    def _dib_rotar_partes(self, d, partes):
        ang = float(d.get("rot", 0) or 0) % 360.0
        if abs(ang) < 1e-9:
            return partes
        c = self._dib_centro(d)
        for q in partes:
            q["pts"] = [self._rot_pt(p, c, ang) for p in q["pts"]]
        return partes

    def _dib_asa_rot(self, d):
        """Posición (imagen) del asa de rotación, o None si el dibujo no la tiene."""
        info = _DIB_CAT.get(d.get("forma"))
        if not info:
            return None
        z = max(self.zoom_level, 1e-6)
        sep = 28.0 / z                                   # separación fija en pantalla
        if info["tipo"] == "box":
            c = self._dib_centro(d)
            ya = min(d["p0"][1], d["p1"][1])
            return self._rot_pt((c[0], ya - sep), c, float(d.get("rot", 0) or 0))
        if info["tipo"] == "line":
            c = self._dib_centro(d)
            a, b = self._rot_pt(d["p0"], c, d.get("rot", 0) or 0), self._rot_pt(d["p1"], c, d.get("rot", 0) or 0)
            vx, vy = b[0] - a[0], b[1] - a[1]
            n = math.hypot(vx, vy) or 1.0
            nx, ny = vy / n, -vx / n                     # normal (hacia "arriba" de la línea)
            if ny > 0:
                nx, ny = -nx, -ny
            return (c[0] + nx * sep, c[1] + ny * sep)
        pts = d.get("puntos") or []
        if not pts:
            return None
        c = self._dib_centro(d)
        return (c[0], min(p[1] for p in pts) - sep)

    def _dib_handles(self, d):
        info = _DIB_CAT.get(d.get("forma"))
        if not info:
            return []
        if info["tipo"] == "box":
            xa, xb = sorted((d["p0"][0], d["p1"][0]))
            ya, yb = sorted((d["p0"][1], d["p1"][1]))
            c = self._dib_centro(d)
            ang = float(d.get("rot", 0) or 0)
            return [self._rot_pt(p, c, ang) for p in ((xa, ya), (xb, ya), (xb, yb), (xa, yb))]
        if info["tipo"] == "line":
            c = self._dib_centro(d)
            ang = float(d.get("rot", 0) or 0)
            return [self._rot_pt(tuple(d["p0"]), c, ang), self._rot_pt(tuple(d["p1"]), c, ang)]
        if d.get("forma") == "libre":
            return []
        return [tuple(p) for p in (d.get("puntos") or [])]

    @staticmethod
    def _pt_en_poligono(px, py, pts):
        dentro = False
        n = len(pts)
        j = n - 1
        for i in range(n):
            xi, yi = pts[i]
            xj, yj = pts[j]
            if (yi > py) != (yj > py) and px < (xj - xi) * (py - yi) / ((yj - yi) or 1e-12) + xi:
                dentro = not dentro
            j = i
        return dentro

    def _dist_a_dibujo(self, d, x_c, y_c):
        z = self.zoom_level
        mejor = 1e9
        rellena = bool(d.get("relleno"))
        for parte in self._dib_partes(d):
            pts = [(p[0] * z, p[1] * z) for p in parte["pts"]]
            if len(pts) < 2:
                continue
            cerrada = parte["closed"] and len(pts) >= 3
            if cerrada and rellena and not parte.get("nofill") and self._pt_en_poligono(x_c, y_c, pts):
                return 0.0
            for i in range(len(pts) - 1):
                mejor = min(mejor, self._dist_punto_segmento(x_c, y_c, pts[i], pts[i + 1]))
            if cerrada:
                mejor = min(mejor, self._dist_punto_segmento(x_c, y_c, pts[-1], pts[0]))
        return mejor

    def _hit_dibujo_asa(self, x_c, y_c):
        i = self.dibujo_sel_idx
        if i is None or not (0 <= i < len(self.dibujos_guardados)):
            return None
        z = self.zoom_level
        rh = self.RADIO_HANDLE + 4
        ar = self._dib_asa_rot(self.dibujos_guardados[i])
        if ar is not None and math.hypot(x_c - ar[0] * z, y_c - ar[1] * z) <= rh + 2:
            return ("dibujo", i, "rot")
        for h, p in enumerate(self._dib_handles(self.dibujos_guardados[i])):
            if abs(x_c - p[0] * z) <= rh and abs(y_c - p[1] * z) <= rh:
                return ("dibujo", i, h)
        return None

    def _hit_dibujo_cuerpo(self, x_c, y_c, tol=9):
        for i in range(len(self.dibujos_guardados) - 1, -1, -1):
            if self._dist_a_dibujo(self.dibujos_guardados[i], x_c, y_c) <= tol:
                return ("dibujo", i, None)
        return None

    # ── Pintado ──────────────────────────────────────────────────────
    def _dib_pintar(self, d, tag, sel=False, abierto=False):
        z = self.zoom_level
        col = "#FFD700" if sel else d.get("color", "#ff4d4d")
        relleno = d.get("relleno") or ""
        gr = max(1, int(d.get("grosor", 3)))
        dash = d.get("dash")
        for parte in self._dib_partes(d, abierto=abierto):
            pts = [(p[0] * z, p[1] * z) for p in parte["pts"]]
            if len(pts) < 2:
                continue
            plano = [c for p in pts for c in p]
            if parte["closed"] and len(pts) >= 3:
                self.canvas.create_polygon(
                    plano, outline=col, width=gr, dash=dash,
                    fill="" if parte.get("nofill") else relleno,
                    smooth=bool(parte["smooth"]), joinstyle="round", tags=tag)
            else:
                kw = {}
                if parte.get("arrow"):
                    kw["arrow"] = parte["arrow"]
                    kw["arrowshape"] = (8 + gr * 2, 10 + gr * 2, 3 + gr)
                self.canvas.create_line(
                    plano, fill=col, width=gr, dash=dash, smooth=bool(parte["smooth"]),
                    capstyle="round", joinstyle="round", tags=tag, **kw)

    def dibujar_dibujos_canvas(self):
        """Dibuja la capa de dibujos (debajo de las mediciones y los textos)."""
        self.canvas.delete("dibujo_guardado")
        self.canvas.delete("dibujo_handle")
        z = self.zoom_level
        rh = self.RADIO_HANDLE
        for i, d in enumerate(self.dibujos_guardados):
            sel = (i == self.dibujo_sel_idx)
            self._dib_pintar(d, "dibujo_guardado", sel)
            if sel:
                hs = self._dib_handles(d)
                ar = self._dib_asa_rot(d)
                if ar is not None:
                    info = _DIB_CAT[d["forma"]]
                    if info["tipo"] == "box" and len(hs) == 4:       # marco girado + línea al asa
                        self.canvas.create_polygon([c * z for p in hs for c in p], outline="#FFD700",
                                                   fill="", dash=(3, 3), tags=("dibujo_handle", "dibujo_guardado"))
                        base = ((hs[0][0] + hs[1][0]) / 2.0, (hs[0][1] + hs[1][1]) / 2.0)
                    else:
                        base = self._dib_centro(d)
                    self.canvas.create_line(base[0] * z, base[1] * z, ar[0] * z, ar[1] * z, fill="#FFD700",
                                            tags=("dibujo_handle", "dibujo_guardado"))
                    self.canvas.create_oval(ar[0] * z - rh, ar[1] * z - rh, ar[0] * z + rh, ar[1] * z + rh,
                                            fill="white", outline="#1f6feb", width=2,
                                            tags=("dibujo_handle", "dibujo_guardado"))
                    self.canvas.create_arc(ar[0] * z - rh + 2, ar[1] * z - rh + 2, ar[0] * z + rh - 2, ar[1] * z + rh - 2,
                                           start=40, extent=270, style="arc", outline="#1f6feb", width=2,
                                           tags=("dibujo_handle", "dibujo_guardado"))
                for hx, hy in hs:
                    self.canvas.create_rectangle(hx * z - rh, hy * z - rh, hx * z + rh, hy * z + rh,
                                                 fill="#FFD700", outline="black",
                                                 tags=("dibujo_handle", "dibujo_guardado"))

    def _dib_dibujar_preview(self):
        """Vista previa del dibujo en curso (tag 'trace')."""
        f = self._dib_modo_activo()
        info = _DIB_CAT.get(f) if f else None
        if not info:
            return
        d = None
        if self._dib_ini is not None and info["tipo"] in ("box", "line"):
            p0, p1 = self._dib_ajustar(f, self._dib_ini, self._dib_fin)
            d = self._dib_nuevo(f, p0=p0, p1=p1)
        elif self._dib_pts and self._dib_forma == f:
            d = self._dib_nuevo(f, puntos=list(self._dib_pts))
        if d is None:
            return
        self._dib_pintar(d, "trace", abierto=True)
        if info["tipo"] == "poly":
            z = self.zoom_level
            for p in self._dib_pts:
                self.canvas.create_oval(p[0] * z - 3, p[1] * z - 3, p[0] * z + 3, p[1] * z + 3,
                                        fill="#FFD700", outline="black", tags="trace")

    # ── Creación ─────────────────────────────────────────────────────
    def _dib_nuevo(self, forma, p0=None, p1=None, puntos=None):
        st = self.dib_estilo
        info = _DIB_CAT[forma]
        d = {"tipo": "dib", "forma": forma, "color": st["color"],
             "relleno": st["relleno"] if info["fill"] else None,
             "grosor": st["grosor"], "dash": st["dash"], "giro": 0, "rot": 0.0, "puntos": []}
        if p0 is not None:
            d["p0"], d["p1"] = tuple(p0), tuple(p1)
        if puntos is not None:
            d["puntos"] = [tuple(p) for p in puntos]
        return d

    def _dib_ajustar(self, forma, p0, p1):
        """Círculo y cuadrado mantienen proporción 1:1."""
        if _DIB_CAT[forma].get("cuadrado"):
            dx, dy = p1[0] - p0[0], p1[1] - p0[1]
            s = max(abs(dx), abs(dy))
            p1 = (p0[0] + math.copysign(s, dx if dx else 1), p0[1] + math.copysign(s, dy if dy else 1))
        return p0, p1

    def _dib_crear(self, forma, p0=None, p1=None, puntos=None):
        self._push_points_undo()
        d = self._dib_nuevo(forma, p0, p1, puntos)
        self.dibujos_guardados.append(d)
        self._seleccionar("dibujo", len(self.dibujos_guardados) - 1)
        return d

    def _dib_click(self, event, x_real, y_real):
        """Clic con una herramienta de dibujo activa."""
        # primero: ¿se tocó un dibujo existente (o sus asas)? -> seleccionar / mover / redimensionar
        if self._presionar_objeto(event, solo_dibujos=True):
            return
        f = self._dib_modo_activo()
        info = _DIB_CAT.get(f)
        if not info:
            return
        t = info["tipo"]
        if t == "poly":
            if self._dib_forma != f:
                self._dib_pts = []
            self._dib_forma = f
            self._dib_pts.append((x_real, y_real))
            self.update_view()
        elif t == "free":
            self._dib_forma = f
            self._dib_pts = [(x_real, y_real)]
        else:
            self._dib_ini = (x_real, y_real)
            self._dib_fin = (x_real, y_real)

    def _dib_drag(self, x_real, y_real):
        f = self._dib_modo_activo()
        info = _DIB_CAT.get(f) if f else None
        if not info:
            return
        if self._dib_ini is not None:
            self._dib_fin = (x_real, y_real)
            self.draw_trace()
        elif info["tipo"] == "free" and self._dib_pts:
            self._dib_pts.append((x_real, y_real))
            self.draw_trace()

    def _dib_release(self):
        f = self._dib_modo_activo()
        info = _DIB_CAT.get(f) if f else None
        if not info:
            return
        z = self.zoom_level or 1.0
        if self._dib_ini is not None:
            p0, p1 = self._dib_ini, self._dib_fin
            self._dib_ini = None
            if math.hypot((p1[0] - p0[0]) * z, (p1[1] - p0[1]) * z) < 4:
                s = 90.0 / z                       # un clic simple: tamaño estándar
                p1 = (p0[0] + s, p0[1] + (s if info["tipo"] == "box" else 0))
            p0, p1 = self._dib_ajustar(f, p0, p1)
            self._dib_crear(f, p0=p0, p1=p1)
            self.update_view()
        elif info["tipo"] == "free" and self._dib_pts:
            pts, self._dib_pts, self._dib_forma = self._dib_pts, [], None
            if len(pts) >= 2:
                self._dib_crear(f, puntos=pts)
            self.update_view()

    def _dib_finalizar_en_curso(self, refrescar=True):
        """Cierra la polilínea / forma libre pendiente (Enter, doble clic, Ctrl+X o cambio de herramienta).
        Devuelve True si había algo pendiente."""
        f, pts = self._dib_forma, list(self._dib_pts)
        self._dib_ini = None
        if not f or not pts:
            self._dib_pts, self._dib_forma = [], None
            return False
        self._dib_pts, self._dib_forma = [], None
        limpio = []
        for p in pts:
            if not limpio or math.dist(p, limpio[-1]) > 1e-6:
                limpio.append(p)
        if len(limpio) >= (3 if f == "poligono" else 2):
            self._dib_crear(f, puntos=limpio)
        if refrescar and self.canvas is not None and self.img_original is not None:
            self.update_view()
        return True

    def _dib_cancelar_en_curso(self):
        self._dib_ini, self._dib_pts, self._dib_forma = None, [], None

    # ── Estilo (menú Dibujo) ─────────────────────────────────────────
    def _dib_sel_obj(self):
        return self._obj("dibujo", self.dibujo_sel_idx)

    def _dib_menu_color(self):
        c = colorchooser.askcolor(color=self.dib_estilo["color"],
                                  title=self._tr("Color de línea", "Line color"), parent=self.root)
        if c and c[1]:
            self.dib_estilo["color"] = c[1]
            o = self._dib_sel_obj()
            if o is not None:
                self._push_points_undo()
                o["color"] = c[1]
                self.update_view()

    def _dib_menu_relleno(self):
        c = colorchooser.askcolor(color=self.dib_estilo["relleno"] or "#1e90ff",
                                  title=self._tr("Color de relleno", "Fill color"), parent=self.root)
        if c and c[1]:
            self.dib_estilo["relleno"] = c[1]
            o = self._dib_sel_obj()
            if o is not None and _DIB_CAT[o["forma"]]["fill"]:
                self._push_points_undo()
                o["relleno"] = c[1]
                self.update_view()

    def _dib_menu_sin_relleno(self):
        self.dib_estilo["relleno"] = None
        o = self._dib_sel_obj()
        if o is not None:
            self._push_points_undo()
            o["relleno"] = None
            self.update_view()

    def _dib_menu_grosor(self):
        n = simpledialog.askinteger("Nanosystem", self._tr("Grosor de línea (1-20 px):", "Line width (1-20 px):"),
                                    initialvalue=self.dib_estilo["grosor"], minvalue=1, maxvalue=20,
                                    parent=self.root)
        if n is not None:
            self.dib_estilo["grosor"] = n
            o = self._dib_sel_obj()
            if o is not None:
                self._push_points_undo()
                o["grosor"] = n
                self.update_view()

    def _dib_menu_estilo(self):
        self.dib_estilo["dash"] = None if self.dib_estilo["dash"] else (6, 4)
        o = self._dib_sel_obj()
        if o is not None:
            self._push_points_undo()
            o["dash"] = self.dib_estilo["dash"]
            self.update_view()

    def _dib_borrar_todo(self):
        if not self.dibujos_guardados:
            return
        if messagebox.askyesno("Nanosystem", self._tr("¿Borrar todos los dibujos de esta imagen?\n(Las mediciones no se tocan.)",
                                                      "Delete all drawings on this image?\n(Measurements are untouched.)")):
            self._push_points_undo()
            self.dibujos_guardados.clear()
            self._deseleccionar()
            self.update_view()

    def _dib_cambiar_relleno_obj(self, idx):
        o = self._obj("dibujo", idx)
        if o is None or not _DIB_CAT[o["forma"]]["fill"]:
            return
        c = colorchooser.askcolor(color=o.get("relleno") or "#1e90ff",
                                  title=self._tr("Color de relleno", "Fill color"), parent=self.root)
        if c and c[1]:
            self._push_points_undo()
            o["relleno"] = c[1]
            self.update_view()

    def _dib_quitar_relleno_obj(self, idx):
        o = self._obj("dibujo", idx)
        if o is not None:
            self._push_points_undo()
            o["relleno"] = None
            self.update_view()

    def _dib_duplicar_obj(self, idx):
        o = self._obj("dibujo", idx)
        if o is None:
            return
        self._push_points_undo()
        n = dict(o, puntos=list(o.get("puntos") or []))
        off = 20.0 / (self.zoom_level or 1.0)
        if n.get("p0") is not None:
            n["p0"] = (n["p0"][0] + off, n["p0"][1] + off)
            n["p1"] = (n["p1"][0] + off, n["p1"][1] + off)
        n["puntos"] = [(p[0] + off, p[1] + off) for p in n["puntos"]]
        self.dibujos_guardados.append(n)
        self._seleccionar("dibujo", len(self.dibujos_guardados) - 1)
        self.update_view()

    def _dib_orden_obj(self, idx, al_frente):
        if not (0 <= idx < len(self.dibujos_guardados)):
            return
        self._push_points_undo()
        o = self.dibujos_guardados.pop(idx)
        if al_frente:
            self.dibujos_guardados.append(o)
            nuevo = len(self.dibujos_guardados) - 1
        else:
            self.dibujos_guardados.insert(0, o)
            nuevo = 0
        self._seleccionar("dibujo", nuevo)
        self.update_view()

    def _dib_girar_obj(self, idx, grados):
        o = self._obj("dibujo", idx)
        if o is None:
            return
        self._push_points_undo()
        if _DIB_CAT[o["forma"]]["tipo"] in ("box", "line"):
            o["rot"] = 0.0 if grados is None else (float(o.get("rot", 0) or 0) + grados) % 360.0
        elif grados is not None:
            c = self._dib_centro(o)
            o["puntos"] = [self._rot_pt(p, c, grados) for p in (o.get("puntos") or [])]
        self.update_view()

    def _dib_menu_ajustes(self, idx, event):
        """Doble clic sobre un dibujo: menú de ajustes."""
        o = self._obj("dibujo", idx)
        if o is None:
            return
        menu = tk.Menu(self.canvas, tearoff=0)
        menu.add_command(label=self._tr("Color de línea…", "Line color…"),
                         command=lambda: self._cambiar_color_obj("dibujo", idx))
        if _DIB_CAT[o["forma"]]["fill"]:
            menu.add_command(label=self._tr("Color de relleno…", "Fill color…"),
                             command=lambda: self._dib_cambiar_relleno_obj(idx))
            menu.add_command(label=self._tr("Sin relleno", "No fill"),
                             command=lambda: self._dib_quitar_relleno_obj(idx))
        menu.add_command(label=self._tr("Grosor de línea…", "Line width…"),
                         command=lambda: self._cambiar_grosor_obj("dibujo", idx))
        menu.add_command(label=self._tr("Alternar línea sólida / punteada", "Toggle solid / dashed line"),
                         command=lambda: self._alternar_estilo_obj("dibujo", idx))
        menu.add_separator()
        menu.add_command(label=self._tr("Girar 90° a la derecha", "Rotate 90° clockwise"),
                         command=lambda: self._dib_girar_obj(idx, 90))
        menu.add_command(label=self._tr("Girar 90° a la izquierda", "Rotate 90° counter-clockwise"),
                         command=lambda: self._dib_girar_obj(idx, -90))
        menu.add_command(label=self._tr("Quitar giro", "Reset rotation"),
                         command=lambda: self._dib_girar_obj(idx, None))
        menu.add_separator()
        menu.add_command(label=self._tr("Duplicar", "Duplicate"), command=lambda: self._dib_duplicar_obj(idx))
        menu.add_command(label=self._tr("Traer al frente", "Bring to front"),
                         command=lambda: self._dib_orden_obj(idx, True))
        menu.add_command(label=self._tr("Enviar al fondo", "Send to back"),
                         command=lambda: self._dib_orden_obj(idx, False))
        menu.add_separator()
        menu.add_command(label=self._tr("Eliminar", "Delete"), command=self._eliminar_seleccion)
        menu.tk_popup(event.x_root, event.y_root)

    def _dib_mover(self, o, h, dx, dy, x, y, drag):
        tipo = _DIB_CAT[o["forma"]]["tipo"]
        if h == "rot":                                  # ── girar con el asa circular ──
            c = drag["c"]
            delta = math.degrees(math.atan2(y - c[1], x - c[0]) - drag["a0"])
            if tipo in ("box", "line"):
                nuevo = (drag["rot0"] + delta) % 360.0
                if drag.get("shift"):
                    nuevo = round(nuevo / 15.0) * 15.0 % 360.0
                o["rot"] = nuevo
            else:                                       # polilínea / forma libre: se giran los puntos
                if drag.get("shift"):
                    delta = round(delta / 15.0) * 15.0
                o["puntos"] = [self._rot_pt(p, c, delta) for p in drag["pts0"]]
            return
        if h is None:
            if o.get("p0") is not None:
                o["p0"] = (o["p0"][0] + dx, o["p0"][1] + dy)
                o["p1"] = (o["p1"][0] + dx, o["p1"][1] + dy)
            if o.get("puntos"):
                o["puntos"] = [(p[0] + dx, p[1] + dy) for p in o["puntos"]]
        elif tipo in ("box", "line"):
            # redimensionar con el dibujo girado: se trabaja en el marco local (sin girar)
            ang = float(o.get("rot", 0) or 0)
            F = drag.get("fijo", o["p0"])
            c = ((F[0] + x) / 2.0, (F[1] + y) / 2.0)
            Fl, Ml = self._rot_pt(F, c, -ang), self._rot_pt((x, y), c, -ang)
            if tipo == "box":
                o["p0"], o["p1"] = Fl, Ml
            elif h == 0:
                o["p0"], o["p1"] = Ml, Fl
            else:
                o["p0"], o["p1"] = Fl, Ml
        elif 0 <= h < len(o["puntos"]):
            o["puntos"][h] = (x, y)

    # ── MOVER IMAGEN / LOGO (pan) ──────────────────────────────────
    def _set_modo_puntero(self, modo):
        """'mano' = explorar la imagen (mover y zoom, sin trazos); 'cursor' = trazar y usar herramientas."""
        anterior = getattr(self, "_modo_mano", False)
        self._modo_mano = (modo == "mano")
        if self._modo_mano != anterior:
            self._olvidar_trazo_en_curso()      # al cambiar de botón no se sigue trazando lo anterior
        self._aplicar_cursor_modo()

    def _zoom_desde_slider(self, v):
        """Control deslizante del zoom (abajo a la derecha): 100 % = imagen ajustada a la ventana."""
        if not self.img_original or not self.zoom_level:
            return
        try:
            objetivo = self._ref_zoom() * math.exp(float(v))
            self.change_zoom(objetivo / self.zoom_level)
        except Exception as e:
            print(f"[zoom slider] {e}")

    def _sync_slider_zoom(self):
        try:
            ratio = self.zoom_level / self._ref_zoom()
            v = max(math.log(0.1), min(math.log(5.0), math.log(max(ratio, 1e-6))))
            self._slider_zoom.set(v)
        except Exception:
            pass

    def _olvidar_trazo_en_curso(self):
        """Al cambiar entre mano y cursor: guarda la línea en curso (si ya tiene 2+ puntos),
        descarta lo incompleto y limpia el arrastre y la selección."""
        try:
            self._roi_cancelar()
        except Exception:
            pass
        self._dib_finalizar_en_curso(refrescar=False)
        self._drag = None
        self._deseleccionar()
        if self.points:
            if len(self.points) >= 2 and self.modo.get() in ("puntos", "mano_alzada"):
                self._finalizar_trazo_actual()      # se guarda como con Ctrl+X
            else:
                self._vaciar_puntos()               # trazo incompleto de un solo punto: se descarta
        try:
            self.update_view()
        except Exception:
            pass

    def _aplicar_cursor_modo(self):
        mano = getattr(self, "_modo_mano", False)
        try:
            self.canvas.configure(cursor=self._cursor_modo())
        except Exception:
            pass
        try:
            self.btn_modo_mano.configure(fg_color="#16a34a" if mano else "#1e4d8c")
            self.btn_modo_cursor.configure(fg_color="#1e4d8c" if mano else "#16a34a")
        except Exception:
            pass

    def _pan_inicio(self, event):
        try:
            self.canvas.scan_mark(event.x, event.y)
            self.canvas.configure(cursor="fleur")
        except Exception:
            pass
        return "break"

    def _pan_mover(self, event):
        try:
            self.canvas.scan_dragto(event.x, event.y, gain=1)
        except Exception:
            pass
        return "break"

    def _pan_fin(self, event=None):
        try:
            self.canvas.configure(cursor=self._cursor_modo())
        except Exception:
            pass
        return "break"

    def _enlazar_pan(self):
        """Mover imagen/logo: botón central, o Ctrl + clic izquierdo (touchpad)."""
        for seq, fn in (("<Button-2>", self._pan_inicio), ("<B2-Motion>", self._pan_mover),
                        ("<ButtonRelease-2>", self._pan_fin),
                        ("<Control-Button-1>", self._pan_inicio),
                        ("<Control-B1-Motion>", self._pan_mover),
                        ("<Control-ButtonRelease-1>", self._pan_fin)):
            self.canvas.bind(seq, fn)

    def on_click(self, event):
        if getattr(self, "_modo_mano", False):      # modo mano: solo mover/explorar, sin trazos
            self._pan_inicio(event)
            return
        if not self.img_original:
            # Sin imagen cargada: arrastrar con clic izquierdo mueve el logo
            self._pan_inicio(event)
            return
        x_c = self.canvas.canvasx(event.x)
        y_c = self.canvas.canvasy(event.y)
        x_real = x_c / self.zoom_level
        y_real = y_c / self.zoom_level
        if getattr(self, "_roi_modo", False):       # trazando el cuadro de auto detección
            self._roi_ini = (x_real, y_real)
            return
        if self._dib_modo_activo():            # herramienta de DIBUJO (no mide)
            self._dib_click(event, x_real, y_real)
            return
        if self._presionar_objeto(event):      # un clic sobre una figura / texto: seleccionar y mover
            return
        m = self.modo.get()
        W_i, H_i = self.img_original.size
        if not (0 <= x_real <= W_i and 0 <= y_real <= H_i):
            return                                   # no se mide fuera de la imagen
        self._push_points_undo()
        self.points.append((x_real, y_real))
        self._programar_autoguardado()
        if m in ("rect", "circ") and len(self.points) >= 2:
            self._guardar_forma_persistente(m, self.points[0], self.points[-1])
            self._vaciar_puntos()
        elif m == "recta" and len(self.points) >= 2:        # línea recta: punto a punto
            self._guardar_trazo_persistente("puntos", self.points[:2])
            self._vaciar_puntos()
        elif m in ("ang", "distancia") and len(self.points) >= 3:
            self._guardar_trazo_persistente(m, self.points)
            self._vaciar_puntos()
        self.update_view()

    def _cancelar_autoguardado(self):
        job = getattr(self, "_autosave_job", None)
        if job is not None:
            try:
                self.root.after_cancel(job)
            except Exception:
                pass
            self._autosave_job = None

    def _programar_autoguardado(self):
        """Si pasan 2 s sin nuevos puntos, la línea en curso se guarda sola (como Ctrl+X)."""
        self._cancelar_autoguardado()
        if self.modo.get() == "puntos" and len(self.points) >= 2:
            self._autosave_job = self.root.after(2000, self._autoguardar_trazo)

    def _autoguardar_trazo(self):
        self._autosave_job = None
        try:
            if (self.img_original and self.modo.get() == "puntos" and len(self.points) >= 2
                    and not getattr(self, "_roi_modo", False)):
                self._finalizar_trazo_actual()
        except Exception as e:
            print(f"[autoguardado] {e}")

    def _vaciar_puntos(self):
        self._cancelar_autoguardado()
        self.points = []
        if hasattr(self, "_tab_activa") and self._tab_activa in self._tabs:
            self._tabs[self._tab_activa]["points"] = self.points

    def on_drag(self, event):
        if getattr(self, "_modo_mano", False):
            self._pan_mover(event)
            return
        if not self.img_original:
            self._pan_mover(event)
            return
        if getattr(self, "_roi_modo", False):
            self._roi_arrastre(event)
            return
        if self._arrastrar_objeto(event):
            return
        x_real = self.canvas.canvasx(event.x) / self.zoom_level
        y_real = self.canvas.canvasy(event.y) / self.zoom_level
        if self._dib_modo_activo():
            self._dib_drag(x_real, y_real)
            return
        if self.modo.get() == "mano_alzada":
            x_real, y_real = self._limitar_a_imagen(x_real, y_real)   # el trazo no sale de la imagen
            self.points.append((x_real, y_real))
            self.update_view()

    def on_release(self, event):
        if getattr(self, "_modo_mano", False):
            self._pan_fin(event)
            return
        if not self.img_original:
            self._pan_fin(event)
            return
        if getattr(self, "_roi_modo", False):
            self._roi_finalizar(event)
            return
        if self._drag:
            self._soltar_objeto()
            return
        if self._dib_modo_activo():
            self._dib_release()
            return
        if self.modo.get() == "mano_alzada" and len(self.points) >= 2:
            self._finalizar_trazo_actual()      # cada pincelada queda como una figura editable

    # ─────────────────────────────────────────────
    #  MAPA DE ESPESOR 3D
    # ─────────────────────────────────────────────
    def generar_mapa_espesor_3d(self):
        if self.img_original is None:
            messagebox.showwarning("Error", "Debe cargar una imagen primero")
            return
        try:
            img_np = np.array(self.img_original.convert('L'))
            I = img_np.astype(float) / 255.0
            I0 = np.max(I) if np.max(I) > 0 else 1.0
            espesor = -np.log(I / I0 + 1e-6)
            fig = plt.figure(figsize=(10, 8))
            ax = fig.add_subplot(111, projection='3d')
            h, w = espesor.shape
            x, y = np.meshgrid(np.arange(w), np.arange(h))
            surf = ax.plot_surface(x, y, espesor, cmap='viridis', edgecolor='none')
            fig.colorbar(surf, ax=ax, shrink=0.5, aspect=5, label='Espesor Relativo')
            ax.set_title(f"Mapa de Espesor 3D - {self.nombre_muestra_actual.get()}")
            plt.show()
        except Exception as e:
            print(f"[espesor_3d] {e}")
            messagebox.showerror("Error - Mapa de Espesor", str(e))

    # ─────────────────────────────────────────────
    #  ANÁLISIS DE POROSIDAD
    # ─────────────────────────────────────────────
    def analizar_porosidad(self):
        """Detecta huecos/poros (regiones oscuras dentro de la matriz) y
        calcula porcentaje de porosidad, tamaño promedio de poro y su
        distribución. Útil para membranas, scaffolds y materiales porosos."""
        if self.img_original is None:
            messagebox.showwarning("HJ", "Cargue una imagen primero.")
            return
        if self.pixel_ratio == 1.0:
            self._notificar_no_calibrado()
            return
        try:
            img_cv = cv2.cvtColor(np.array(self.img_original), cv2.COLOR_RGB2BGR)
            gris   = cv2.cvtColor(img_cv, cv2.COLOR_BGR2GRAY)

            # Preprocesamiento: suavizar ruido sin perder bordes de poro
            suavizado = cv2.bilateralFilter(gris, 9, 75, 75)

            # Los poros son regiones oscuras → Otsu directo (sin invertir)
            _, mask_poros = cv2.threshold(
                suavizado, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
            # THRESH_BINARY deja blanco lo claro; los poros oscuros quedan en 0,
            # así que invertimos para que los poros sean la región blanca (255)
            mask_poros = cv2.bitwise_not(mask_poros)

            # Limpieza morfológica: quitar ruido puntual, rellenar huecos pequeños
            kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
            mask_poros = cv2.morphologyEx(mask_poros, cv2.MORPH_OPEN, kernel, iterations=1)
            mask_poros = cv2.morphologyEx(mask_poros, cv2.MORPH_CLOSE, kernel, iterations=1)

            contornos, _ = cv2.findContours(
                mask_poros, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

            area_total_img = gris.shape[0] * gris.shape[1]
            area_min_poro = max(4, area_total_img * 0.000005)

            areas_poros_px = []
            for c in contornos:
                a = cv2.contourArea(c)
                if a >= area_min_poro:
                    areas_poros_px.append(a)

            if not areas_poros_px:
                messagebox.showinfo(
                    "Porosidad", "No se detectaron poros con los parámetros actuales.")
                return

            area_poros_total_px = sum(areas_poros_px)
            porosidad_pct = (area_poros_total_px / area_total_img) * 100

            u = self.unidad_actual.get()
            areas_poros_reales = [a * (self.pixel_ratio ** 2) for a in areas_poros_px]
            diam_equiv = [2 * math.sqrt(a / math.pi) for a in areas_poros_reales]

            media_area = statistics.mean(areas_poros_reales)
            media_diam = statistics.mean(diam_equiv)
            desv_diam  = statistics.stdev(diam_equiv) if len(diam_equiv) >= 2 else 0

            # Visualización: imagen original + máscara de poros resaltada
            fig, axes = plt.subplots(1, 3, figsize=(15, 5))
            fig.suptitle(f"Análisis de Porosidad — {self.nombre_muestra_actual.get()}",
                        fontsize=13, fontweight='bold')

            axes[0].imshow(gris, cmap='gray')
            axes[0].set_title("Imagen Original")
            axes[0].axis('off')

            overlay = cv2.cvtColor(gris, cv2.COLOR_GRAY2RGB)
            cv2.drawContours(overlay, contornos, -1, (255, 0, 80), 2)
            axes[1].imshow(overlay)
            axes[1].set_title(f"Poros Detectados (n={len(areas_poros_px)})")
            axes[1].axis('off')

            axes[2].hist(diam_equiv, bins='auto', color='mediumpurple',
                        edgecolor='black', alpha=0.85)
            axes[2].axvline(media_diam, color='red', linestyle='--',
                            label=f"Diám. medio: {media_diam:.2f} {u}")
            axes[2].set_title("Distribución de Tamaño de Poro")
            axes[2].set_xlabel(f"Diámetro equivalente ({u})")
            axes[2].set_ylabel("Frecuencia")
            axes[2].legend(fontsize=8)

            resumen = (
                f"Porosidad: {porosidad_pct:.2f}%  |  "
                f"Poros detectados: {len(areas_poros_px)}  |  "
                f"Diám. medio: {media_diam:.2f}±{desv_diam:.2f} {u}  |  "
                f"Área media: {media_area:.2f} {u}²"
            )
            fig.text(0.5, 0.02, resumen, ha='center', fontsize=10,
                     bbox=dict(facecolor='lavender', edgecolor='gray'))
            plt.tight_layout(rect=[0, 0.05, 1, 0.93])
            plt.show()

        except Exception as e:
            print(f"[analizar_porosidad] {e}")
            messagebox.showerror("Error - Porosidad", str(e))

    # ─────────────────────────────────────────────
    #  RECONSTRUCCIÓN TOMOGRÁFICA
    # ─────────────────────────────────────────────
    # ─────────────────────────────────────────────
    #  PHANTOMS SINTÉTICOS Y ANÁLISIS DE CUÑA FALTANTE
    # ─────────────────────────────────────────────
    def _phantom_sphere(self, size=256, radius=80, intensity=1.0):
        """Nanopartícula esférica homogénea (ej. metálica)."""
        img = np.zeros((size, size), dtype=np.float64)
        from skimage.draw import disk
        rr, cc = disk((size // 2, size // 2), radius, shape=img.shape)
        img[rr, cc] = intensity
        return img

    def _phantom_core_shell(self, size=256, r_core=40, r_shell=80,
                             i_core=1.0, i_shell=0.5):
        """Nanopartícula core-shell (ej. Ag@SiO2, rGO/ZnO)."""
        img = np.zeros((size, size), dtype=np.float64)
        from skimage.draw import disk
        rr, cc = disk((size // 2, size // 2), r_shell, shape=img.shape)
        img[rr, cc] = i_shell
        rr, cc = disk((size // 2, size // 2), r_core, shape=img.shape)
        img[rr, cc] = i_core
        return img

    def _phantom_faceted(self, size=256, radius=80, n_facetas=6, intensity=1.0):
        """Partícula faceteada (polígono regular, típica de cristales nanotecnológicos)."""
        img = np.zeros((size, size), dtype=np.float64)
        center = size // 2
        theta = np.linspace(0, 2 * np.pi, n_facetas, endpoint=False)
        poly_r = center + radius * np.sin(theta)
        poly_c = center + radius * np.cos(theta)
        from skimage.draw import polygon
        rr, cc = polygon(poly_r, poly_c, shape=img.shape)
        img[rr, cc] = intensity
        return img

    def _simular_tilt_series(self, phantom, ang_min=-60, ang_max=60,
                              n_angles=61, dose=5000.0, add_noise=True, seed=0):
        """Sinograma con rango de inclinación limitado y ruido Poisson realista."""
        from skimage.transform import radon as radon_fn
        rng = np.random.default_rng(seed)
        thetas = np.linspace(ang_min, ang_max, n_angles)
        sinogram = radon_fn(phantom, theta=thetas, circle=True)
        if add_noise:
            sinogram_pos = np.clip(sinogram, 0, None)
            scale = dose / (sinogram_pos.max() + 1e-8)
            noisy = rng.poisson(sinogram_pos * scale)
            sinogram = noisy / (scale + 1e-8)
        return sinogram, thetas

    def _measured_diameter_phantom(self, img, thr=0.5):
        area = np.sum(img > thr * img.max())
        return 2 * np.sqrt(area / np.pi)

    def _evaluar_reconstruccion(self, original, rec, label=""):
        from skimage.metrics import structural_similarity as ssim_fn
        from skimage.metrics import peak_signal_noise_ratio as psnr_fn
        dr = original.max() - original.min()
        s = ssim_fn(original, rec, data_range=dr)
        p = psnr_fn(original, rec, data_range=dr)
        d_true = self._measured_diameter_phantom(original)
        d_rec  = self._measured_diameter_phantom(rec)
        d_err  = 100 * abs(d_rec - d_true) / d_true if d_true > 0 else float("nan")
        return dict(label=label, ssim=s, psnr=p,
                    d_true=d_true, d_rec=d_rec, d_err=d_err)

    def analisis_cuna_faltante(self):
        """Genera phantoms sintéticos, simula la cuña faltante (TEM -60/+60)
        y compara con FBP ideal (180). Muestra métricas SSIM, PSNR y error de diámetro."""
        phantoms = {
            "Esfera":     self._phantom_sphere(),
            "Core-Shell": self._phantom_core_shell(),
            "Faceteada":  self._phantom_faceted(),
        }
        try:
            fig, axes = plt.subplots(3, 3, figsize=(13, 11))
            fig.suptitle(
                "Análisis de Cuña Faltante (Missing Wedge) — Simulación Tomográfica",
                fontsize=13, fontweight="bold")

            resultados_txt = ""
            for row, (name, ph) in enumerate(phantoms.items()):
                size = ph.shape[0]
                sino_full, th_full = self._simular_tilt_series(
                    ph, ang_min=-90, ang_max=90, n_angles=181)
                rec_full = iradon(sino_full, theta=th_full, circle=True,
                                   filter_name="ramp", output_size=size)
                sino_wedge, th_wedge = self._simular_tilt_series(ph)
                rec_wedge = iradon(sino_wedge, theta=th_wedge, circle=True,
                                    filter_name="ramp", output_size=size)
                m_full  = self._evaluar_reconstruccion(ph, rec_full,  "180°")
                m_wedge = self._evaluar_reconstruccion(ph, rec_wedge, "-60°/+60°")
                resultados_txt += (
                    f"\n── {name} ──\n"
                    f"  FBP 180°:      SSIM={m_full['ssim']:.4f}  "
                    f"PSNR={m_full['psnr']:.2f} dB  "
                    f"Error-Ø={m_full['d_err']:.2f}%\n"
                    f"  Cuña -60/60°:  SSIM={m_wedge['ssim']:.4f}  "
                    f"PSNR={m_wedge['psnr']:.2f} dB  "
                    f"Error-Ø={m_wedge['d_err']:.2f}%"
                )
                axes[row, 0].imshow(ph, cmap="gray")
                axes[row, 0].set_title(f"{name}\nPhantom original")
                axes[row, 0].axis("off")
                axes[row, 1].imshow(rec_full, cmap="gray")
                axes[row, 1].set_title(
                    f"FBP 180° (ideal)\n"
                    f"SSIM={m_full['ssim']:.3f} | PSNR={m_full['psnr']:.1f}dB")
                axes[row, 1].axis("off")
                axes[row, 2].imshow(rec_wedge, cmap="gray")
                axes[row, 2].set_title(
                    f"FBP -60°/+60° (cuña faltante)\n"
                    f"SSIM={m_wedge['ssim']:.3f} | Error-Ø={m_wedge['d_err']:.2f}%")
                axes[row, 2].axis("off")
            plt.tight_layout(rect=[0, 0, 1, 0.96])
            plt.show()
            messagebox.showinfo("Resultados — Cuña Faltante", resultados_txt)
        except Exception as e:
            print(f"[analisis_cuna_faltante] {e}")
            messagebox.showerror("Error — Cuña Faltante", str(e))

    # ─────────────────────────────────────────────
    #  VOLUMEN 3D REAL — apilar slices + render isométrico
    # ─────────────────────────────────────────────
    def _phantom_3d_sphere(self, size=96, radius=30, intensity=1.0):
        """Esfera sólida en 3D real (no un corte 2D)."""
        zz, yy, xx = np.ogrid[:size, :size, :size]
        c = size // 2
        dist2 = (zz - c) ** 2 + (yy - c) ** 2 + (xx - c) ** 2
        vol = np.zeros((size, size, size), dtype=np.float64)
        vol[dist2 <= radius ** 2] = intensity
        return vol

    def _phantom_3d_core_shell(self, size=96, r_core=14, r_shell=30,
                                i_core=1.0, i_shell=0.5):
        """Esfera core-shell en 3D real."""
        zz, yy, xx = np.ogrid[:size, :size, :size]
        c = size // 2
        dist2 = (zz - c) ** 2 + (yy - c) ** 2 + (xx - c) ** 2
        vol = np.zeros((size, size, size), dtype=np.float64)
        vol[dist2 <= r_shell ** 2] = i_shell
        vol[dist2 <= r_core ** 2] = i_core
        return vol

    def _phantom_3d_faceted(self, size=96, radius=30, intensity=1.0):
        """Aproximación de partícula faceteada en 3D (octaedro truncado simple
        vía intersección de planos, típico de cristales facetados)."""
        zz, yy, xx = np.ogrid[:size, :size, :size]
        c = size // 2
        zc, yc, xc = zz - c, yy - c, xx - c
        vol = np.zeros((size, size, size), dtype=np.float64)
        # Combinación de norma euclidiana + norma L1 → caras planas (facetas)
        cond = (np.sqrt(zc**2 + yc**2 + xc**2) <= radius) & \
               (np.abs(zc) + np.abs(yc) + np.abs(xc) <= radius * 1.5)
        vol[cond] = intensity
        return vol

    def _reconstruir_volumen_desde_phantom(self, phantom_3d, ang_min=-60,
                                            ang_max=60, n_angles=61,
                                            dose=5000.0, progreso_cb=None):
        """Reconstruye cada slice Z del volumen con FBP y los apila,
        simulando la cuña faltante en cada uno (proyecciones → FBP → volumen)."""
        size_z = phantom_3d.shape[0]
        size_xy = phantom_3d.shape[1]
        volumen_rec = np.zeros_like(phantom_3d)
        for z in range(size_z):
            slice_2d = phantom_3d[z]
            if slice_2d.max() <= 0:
                continue  # slice vacío, ahorra cómputo
            sino, thetas = self._simular_tilt_series(
                slice_2d, ang_min=ang_min, ang_max=ang_max,
                n_angles=n_angles, dose=dose, seed=z)
            rec = iradon(sino, theta=thetas, circle=True,
                          filter_name="ramp", output_size=size_xy)
            volumen_rec[z] = rec
            if progreso_cb:
                progreso_cb(z + 1, size_z)
        return volumen_rec

    def generar_volumen_3d(self):
        """Pipeline completo: Phantom 3D → proyecciones → FBP por slice →
        apilar en volumen → visor 3D interactivo (cortes + superficie)."""
        win_sel = ctk.CTkToplevel(self.root)
        win_sel.title("Generar Volumen 3D")
        win_sel.geometry("380x300")
        win_sel.grab_set()
        win_sel.attributes("-topmost", True)
        win_sel.after(200, win_sel.lift)
        ctk.CTkLabel(win_sel, text="🧊 Volumen 3D — Phantom → Slices → Render",
                     font=ctk.CTkFont("Arial", 13, "bold"),
                     text_color="#39FF14", wraplength=320).pack(pady=(18, 10))
        ctk.CTkLabel(win_sel, text="Selecciona la morfología:",
                     text_color="#e0e0e0").pack(pady=(0, 8))

        def _lanzar(tipo):
            win_sel.destroy()
            self._ejecutar_pipeline_volumen(tipo)

        for tipo, label, color in [
            ("esfera", "⚪ Esfera", "#1e4d8c"),
            ("core_shell", "🎯 Core-Shell", "#7c3aed"),
            ("faceteada", "💎 Faceteada", "#b45309"),
        ]:
            ctk.CTkButton(win_sel, text=label,
                          command=lambda t=tipo: _lanzar(t),
                          fg_color=color, hover_color=color,
                          corner_radius=8, height=38).pack(fill="x", padx=28, pady=4)
        ctk.CTkLabel(win_sel,
                     text="Genera volumen 96³, reconstruye con\ncuña -60°/+60° y muestra render isométrico",
                     text_color="#93c5fd",
                     font=ctk.CTkFont("Arial", 9)).pack(pady=(10, 0))

    def _ejecutar_pipeline_volumen(self, tipo):
        try:
            generadores = {
                "esfera": self._phantom_3d_sphere,
                "core_shell": self._phantom_3d_core_shell,
                "faceteada": self._phantom_3d_faceted,
            }
            phantom_3d = generadores[tipo]()

            # Ventana de progreso simple (la reconstrucción slice-por-slice toma tiempo)
            win_prog = ctk.CTkToplevel(self.root)
            win_prog.title("Reconstruyendo volumen...")
            win_prog.geometry("340x100")
            win_prog.grab_set()
            win_prog.attributes("-topmost", True)
            lbl_prog = ctk.CTkLabel(win_prog, text="Reconstruyendo slice 0 / 0",
                                     text_color="#e0e0e0")
            lbl_prog.pack(pady=(20, 8))
            barra = ctk.CTkProgressBar(win_prog, width=280)
            barra.pack(pady=4)
            barra.set(0)
            win_prog.update()

            def _cb(actual, total):
                lbl_prog.configure(text=f"Reconstruyendo slice {actual} / {total}")
                barra.set(actual / total)
                win_prog.update()

            volumen_rec = self._reconstruir_volumen_desde_phantom(
                phantom_3d, progreso_cb=_cb)
            win_prog.destroy()

            self._mostrar_visor_volumen_3d(phantom_3d, volumen_rec, tipo)
        except Exception as e:
            print(f"[pipeline_volumen] {e}")
            messagebox.showerror("Error — Volumen 3D", str(e))

    def _mostrar_visor_volumen_3d(self, vol_original, vol_reconstruido, tipo):
        """Visor 3D: cortes ortogonales navegables (XY/XZ/YZ) del volumen
        reconstruido + superficie isométrica vía Marching Cubes."""
        from skimage.measure import marching_cubes
        from mpl_toolkits.mplot3d import Axes3D  # noqa: F401 (registro de proyección 3d)

        size = vol_reconstruido.shape[0]
        mid = size // 2

        fig = plt.figure(figsize=(14, 9))
        fig.suptitle(f"Volumen 3D Reconstruido — {tipo} (cuña -60°/+60°)",
                    fontsize=13, fontweight="bold")

        # ── Cortes ortogonales del volumen RECONSTRUIDO ──────────────
        ax1 = fig.add_subplot(2, 3, 1)
        ax1.imshow(vol_reconstruido[mid, :, :], cmap="gray")
        ax1.set_title(f"Corte XY (Z={mid})")
        ax1.axis("off")

        ax2 = fig.add_subplot(2, 3, 2)
        ax2.imshow(vol_reconstruido[:, mid, :], cmap="gray")
        ax2.set_title(f"Corte XZ (Y={mid})")
        ax2.axis("off")

        ax3 = fig.add_subplot(2, 3, 3)
        ax3.imshow(vol_reconstruido[:, :, mid], cmap="gray")
        ax3.set_title(f"Corte YZ (X={mid})")
        ax3.axis("off")

        # ── Corte equivalente del phantom ORIGINAL para comparar ─────
        ax4 = fig.add_subplot(2, 3, 4)
        ax4.imshow(vol_original[mid, :, :], cmap="gray")
        ax4.set_title("Original XY (referencia)")
        ax4.axis("off")

        # ── Render isométrico de superficie (Marching Cubes) ─────────
        ax5 = fig.add_subplot(2, 3, (5, 6), projection="3d")
        try:
            nivel = vol_reconstruido.max() * 0.4
            if nivel > 0 and vol_reconstruido.max() > nivel:
                verts, faces, _, _ = marching_cubes(vol_reconstruido, level=nivel)
                ax5.plot_trisurf(verts[:, 0], verts[:, 1], faces, verts[:, 2],
                                 cmap="viridis", lw=0, alpha=0.95)
                ax5.set_title("Render Isométrico 3D (Marching Cubes)")
            else:
                ax5.text2D(0.5, 0.5, "Sin suficiente contraste\npara superficie 3D",
                          ha="center", transform=ax5.transAxes)
        except Exception as e_mc:
            ax5.text2D(0.5, 0.5, f"No se pudo generar superficie:\n{e_mc}",
                      ha="center", transform=ax5.transAxes, fontsize=8)
        ax5.set_xlabel("X"); ax5.set_ylabel("Y"); ax5.set_zlabel("Z")

        plt.tight_layout(rect=[0, 0, 1, 0.95])
        plt.show()

    # ═════════════════════════════════════════════════════════════════
    #  BENCHMARK DE VALIDACIÓN — Detección y Calibración Automática
    # ═════════════════════════════════════════════════════════════════
    def _bench_generar_imagen_sintetica(self, size=800, n_particulas=15,
                                         radio_min=8, radio_max=25,
                                         barra_px=120, barra_valor_nm=200,
                                         barra_y_frac=0.93, ruido_std=8, seed=0):
        """Genera una imagen sintética tipo SEM con partículas circulares de
        radio CONOCIDO y una barra de escala de longitud y valor CONOCIDOS
        (línea sólida delgada, el mismo formato que tu calibración
        automática detecta). Es el "ground truth" contra el cual se mide
        el error real del sistema."""
        rng = np.random.default_rng(seed)
        img = np.full((size, size), 40, dtype=np.uint8)
        ruido = rng.normal(0, ruido_std, (size, size))
        img = np.clip(img.astype(np.float64) + ruido, 0, 255).astype(np.uint8)

        particulas_gt = []
        intentos = 0
        limite_y = int(size * barra_y_frac) - 40
        while len(particulas_gt) < n_particulas and intentos < n_particulas * 25:
            intentos += 1
            r = int(rng.integers(radio_min, radio_max))
            cx = int(rng.integers(r + 10, size - r - 10))
            cy = int(rng.integers(r + 10, max(r + 11, limite_y - r)))
            solapa = any(math.hypot(cx - px, cy - py) < (r + pr) * 0.9
                         for px, py, pr in particulas_gt)
            if solapa:
                continue
            intensidad = int(rng.integers(180, 230))
            cv2.circle(img, (cx, cy), r, intensidad, -1)
            cv2.circle(img, (cx, cy), r, max(0, intensidad - 60), 2)
            particulas_gt.append((cx, cy, r))

        # Línea sólida delgada: el único formato que tu
        # calibrar_escala_automatica detecta actualmente.
        by = int(size * barra_y_frac)
        bx0 = 40
        bx1 = bx0 + barra_px
        cv2.line(img, (bx0, by), (bx1, by), 255, 6)

        return img, particulas_gt, barra_px, barra_valor_nm

    def _bench_detectar_barra(self, img_gray):
        """Réplica EXACTA de la lógica actual de calibrar_escala_automatica
        (búsqueda de la línea horizontal sólida más larga, blanca o negra,
        en el 15% inferior de la imagen), aislada para poder correrla en
        lote sin tocar la UI. Si cambias el algoritmo real, actualiza
        también esta copia para que el benchmark siga siendo representativo."""
        h, w = img_gray.shape
        franja_y0 = int(h * 0.85)
        franja = img_gray[franja_y0:h, :]

        mejor_long = 0
        for umbral, modo in [(200, "blanco"), (50, "negro")]:
            if modo == "blanco":
                mask = (franja > umbral).astype(np.uint8) * 255
            else:
                mask = (franja < umbral).astype(np.uint8) * 255
            kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (15, 1))
            mask = cv2.morphologyEx(mask, cv2.MORPH_OPEN, kernel)
            contornos, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL,
                                             cv2.CHAIN_APPROX_SIMPLE)
            for c in contornos:
                x, y, cw, ch = cv2.boundingRect(c)
                if cw > mejor_long and ch < 25 and cw / max(ch, 1) > 5:
                    mejor_long = cw
        return mejor_long

    def _bench_detectar_particulas(self, img_gray):
        """Réplica del pipeline de detección automática (método 'auto'),
        aislada para correr en lote sin UI ni hilos."""
        metodo_usado = self._elegir_metodo_auto(img_gray)
        gris_proc = self._preprocesar(img_gray)
        gris_cl   = self._preprocesar_clahe(img_gray)
        if metodo_usado == "watershed_multi":
            contornos = self._detectar_watershed_multi(gris_proc, gris_cl)
        elif metodo_usado == "multi":
            contornos = self._detectar_multi_umbral(gris_proc, gris_cl)
        elif metodo_usado == "canny":
            contornos = self._detectar_canny(gris_proc)
        else:
            contornos = self._detectar_adaptativo(gris_cl)
        contornos = self._fusionar_contornos(contornos)

        h_img, w_img = img_gray.shape
        area_imagen = h_img * w_img
        area_min_px = max(20, area_imagen * 0.00005)
        area_max_px = area_imagen * 0.30
        detecciones = []
        for c in contornos:
            area_px = cv2.contourArea(c)
            if area_px < area_min_px or area_px > area_max_px:
                continue
            peri_px = cv2.arcLength(c, True)
            circ = self._calcular_circularidad(area_px, peri_px)
            if circ < 0.12:
                continue
            hull = cv2.convexHull(c)
            area_hull = cv2.contourArea(hull)
            solidez = area_px / area_hull if area_hull > 0 else 0
            if solidez < 0.45:
                continue
            M = cv2.moments(c)
            if M["m00"] == 0:
                continue
            cX = M["m10"] / M["m00"]
            cY = M["m01"] / M["m00"]
            radio_equiv = math.sqrt(area_px / math.pi)
            detecciones.append((cX, cY, radio_equiv))
        return detecciones, metodo_usado

    def _bench_evaluar_deteccion(self, particulas_gt, detecciones, tol_centro_px=15):
        """Empareja detecciones con ground truth por proximidad de centro.
        Calcula Recall, Precision y error % de tamaño (radio) en los
        emparejamientos correctos (verdaderos positivos)."""
        gt_usados = set()
        det_usados = set()
        errores_radio = []

        for di, (dx, dy, dr) in enumerate(detecciones):
            mejor_dist = tol_centro_px
            mejor_gi = None
            for gi, (gx, gy, gr) in enumerate(particulas_gt):
                if gi in gt_usados:
                    continue
                dist = math.hypot(dx - gx, dy - gy)
                if dist < mejor_dist:
                    mejor_dist = dist
                    mejor_gi = gi
            if mejor_gi is not None:
                gt_usados.add(mejor_gi)
                det_usados.add(di)
                gr_real = particulas_gt[mejor_gi][2]
                err_r = 100 * abs(dr - gr_real) / gr_real if gr_real > 0 else 0
                errores_radio.append(err_r)

        tp = len(gt_usados)
        fp = len(detecciones) - len(det_usados)
        fn = len(particulas_gt) - len(gt_usados)
        recall = tp / len(particulas_gt) if particulas_gt else 0
        precision = tp / len(detecciones) if detecciones else 0
        error_medio_radio = statistics.mean(errores_radio) if errores_radio else float("nan")
        return dict(tp=tp, fp=fp, fn=fn, recall=recall, precision=precision,
                    error_radio_pct=error_medio_radio)

    def ejecutar_benchmark_validacion(self):
        """Corre el benchmark completo: genera N casos sintéticos con ground
        truth conocido, mide Recall/Precision/Error% de detección, error de
        calibración de escala, y tiempo por imagen."""
        win_cfg = ctk.CTkToplevel(self.root)
        win_cfg.title("Benchmark de Validación")
        win_cfg.geometry("400x300")
        win_cfg.grab_set()
        win_cfg.attributes("-topmost", True)
        win_cfg.after(200, win_cfg.lift)

        ctk.CTkLabel(win_cfg, text="🎯 Benchmark de Validación",
                     font=ctk.CTkFont("Arial", 14, "bold"),
                     text_color="#39FF14").pack(pady=(20, 4))
        ctk.CTkLabel(win_cfg,
                     text="Mide Recall, Precision, Error % de detección\ny error % de calibración con casos sintéticos\nde ground truth conocido.",
                     text_color="#e0e0e0", font=ctk.CTkFont("Arial", 10),
                     justify="center").pack(pady=(0, 14))

        ctk.CTkLabel(win_cfg, text="Número de imágenes de prueba:",
                     text_color="#93c5fd").pack()
        combo_n = ttk.Combobox(win_cfg, values=["10", "20", "30", "50"],
                                state="readonly", width=10)
        combo_n.set("20")
        combo_n.pack(pady=8)

        def _ejecutar():
            n = int(combo_n.get())
            win_cfg.destroy()
            self._correr_benchmark(n)

        ctk.CTkButton(win_cfg, text="▶️ Ejecutar Benchmark",
                      command=_ejecutar,
                      fg_color="#166534", hover_color="#15803d",
                      corner_radius=8, height=38).pack(fill="x", padx=30, pady=10)
        ctk.CTkLabel(win_cfg,
                     text="Toma ~1-3 segundos por imagen, sin afectar\ntu sesión de trabajo actual.",
                     text_color="#93c5fd", font=ctk.CTkFont("Arial", 9),
                     justify="center").pack()

    def _correr_benchmark(self, n_imagenes):
        win_prog = ctk.CTkToplevel(self.root)
        win_prog.title("Ejecutando Benchmark...")
        win_prog.geometry("360x110")
        win_prog.grab_set()
        win_prog.attributes("-topmost", True)
        lbl = ctk.CTkLabel(win_prog, text=f"Procesando imagen 0 / {n_imagenes}",
                            text_color="#e0e0e0")
        lbl.pack(pady=(20, 8))
        barra = ctk.CTkProgressBar(win_prog, width=300)
        barra.pack(pady=4)
        barra.set(0)
        win_prog.update()

        resultados_deteccion = []
        errores_calibracion_pct = []
        tiempos = []
        valores_barra_posibles = [50, 100, 200, 500, 1000, 2000]

        for i in range(n_imagenes):
            seed = i
            rng_local = np.random.default_rng(seed)
            barra_px_gt = int(rng_local.integers(60, 200))
            barra_nm_gt = int(rng_local.choice(valores_barra_posibles))
            n_part = int(rng_local.integers(8, 25))

            t0 = time.time()
            img, particulas_gt, barra_px_real, barra_nm_real = \
                self._bench_generar_imagen_sintetica(
                    n_particulas=n_part, barra_px=barra_px_gt,
                    barra_valor_nm=barra_nm_gt, seed=seed)

            barra_detectada_px = self._bench_detectar_barra(img)
            if barra_detectada_px > 0:
                pixel_ratio_calculado = barra_nm_real / barra_detectada_px
                pixel_ratio_real = barra_nm_real / barra_px_real
                error_escala_pct = 100 * abs(pixel_ratio_calculado - pixel_ratio_real) / pixel_ratio_real
            else:
                error_escala_pct = None
            if error_escala_pct is not None:
                errores_calibracion_pct.append(error_escala_pct)

            detecciones, metodo = self._bench_detectar_particulas(img)
            ev = self._bench_evaluar_deteccion(particulas_gt, detecciones)
            resultados_deteccion.append(ev)

            tiempos.append(time.time() - t0)

            lbl.configure(text=f"Procesando imagen {i+1} / {n_imagenes}")
            barra.set((i + 1) / n_imagenes)
            win_prog.update()

        win_prog.destroy()
        self._mostrar_reporte_benchmark(resultados_deteccion,
                                         errores_calibracion_pct, tiempos,
                                         n_imagenes)

    def _mostrar_reporte_benchmark(self, resultados_deteccion,
                                    errores_calibracion_pct, tiempos, n_imagenes):
        recalls = [r["recall"] for r in resultados_deteccion]
        precisions = [r["precision"] for r in resultados_deteccion]
        errores_radio = [r["error_radio_pct"] for r in resultados_deteccion
                          if not math.isnan(r["error_radio_pct"])]
        tp_total = sum(r["tp"] for r in resultados_deteccion)
        fp_total = sum(r["fp"] for r in resultados_deteccion)
        fn_total = sum(r["fn"] for r in resultados_deteccion)

        recall_medio = statistics.mean(recalls) if recalls else 0
        precision_media = statistics.mean(precisions) if precisions else 0
        error_radio_medio = statistics.mean(errores_radio) if errores_radio else float("nan")

        if errores_calibracion_pct:
            error_calib_medio = statistics.mean(errores_calibracion_pct)
            error_calib_max = max(errores_calibracion_pct)
            tasa_calibracion_exitosa = 100 * len(errores_calibracion_pct) / n_imagenes
        else:
            error_calib_medio = float("nan")
            error_calib_max = float("nan")
            tasa_calibracion_exitosa = 0

        tiempo_medio = statistics.mean(tiempos)

        win = ctk.CTkToplevel(self.root)
        win.title("Reporte de Benchmark")
        win.geometry("560x620")
        win.grab_set()
        win.attributes("-topmost", True)
        win.after(200, win.lift)

        ctk.CTkLabel(win, text="📊 Reporte de Validación de NANOSYSTEM",
                     font=ctk.CTkFont("Arial", 15, "bold"),
                     text_color="#39FF14").pack(pady=(16, 4))
        ctk.CTkLabel(win, text=f"{n_imagenes} imágenes sintéticas con ground truth conocido",
                     text_color="#93c5fd", font=ctk.CTkFont("Arial", 10)).pack(pady=(0, 12))

        texto_reporte = (
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            "  DETECCIÓN AUTOMÁTICA DE PARTÍCULAS\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            f"  Recall (sensibilidad):      {recall_medio*100:5.1f}%\n"
            f"  Precision:                  {precision_media*100:5.1f}%\n"
            f"  Error de tamaño (radio):    {error_radio_medio:5.2f}%\n"
            f"  Verdaderos positivos:       {tp_total}\n"
            f"  Falsos positivos:           {fp_total}\n"
            f"  Falsos negativos:           {fn_total}\n"
            "\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            "  CALIBRACIÓN AUTOMÁTICA DE ESCALA\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            f"  Tasa de detección de barra: {tasa_calibracion_exitosa:5.1f}%\n"
            f"  Error de escala (medio):    {error_calib_medio:5.2f}%\n"
            f"  Error de escala (máximo):   {error_calib_max:5.2f}%\n"
            "\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            "  VELOCIDAD\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            f"  Tiempo medio por imagen:    {tiempo_medio:5.3f} s\n"
            f"  Total ({n_imagenes} imágenes):           {sum(tiempos):5.2f} s\n"
        )

        txt = tk.Text(win, height=22, width=60, font=("Consolas", 10),
                       bg="#0a1628", fg="#e0e0e0", insertbackground="white",
                       relief="flat")
        txt.pack(padx=16, pady=4, fill="both", expand=True)
        txt.insert("1.0", texto_reporte)
        txt.configure(state="disabled")

        nota = ("Nota: el benchmark usa el mismo algoritmo de línea sólida\nque tu calibración automática real. El error de escala asume\nque el usuario selecciona el valor correcto en el diálogo de\nconfirmación — el riesgo de error humano (elegir 20nm en vez\nde 200nm) NO está cubierto por este número.")
        ctk.CTkLabel(win, text=nota, text_color="#fbbf24",
                     font=ctk.CTkFont("Arial", 9), justify="left").pack(pady=(4, 10), padx=16)

        ctk.CTkButton(win, text="Cerrar", command=win.destroy,
                      fg_color="#1e4d8c", hover_color="#2563ab",
                      corner_radius=8).pack(pady=(0, 14))

    def reconstruccion_3d_tomografica(self):
        """Ventana de elección: imágenes reales o phantoms sintéticos."""
        win = ctk.CTkToplevel(self.root)
        win.title("Reconstrucción Tomográfica")
        win.geometry("420x340")
        win.grab_set()
        win.attributes("-topmost", True)
        win.after(200, win.lift)
        ctk.CTkLabel(win, text="🧊 Reconstrucción Tomográfica",
                     font=ctk.CTkFont("Arial", 14, "bold"),
                     text_color="#39FF14").pack(pady=(20, 6))
        ctk.CTkLabel(win, text="Elige el modo de análisis:",
                     text_color="#e0e0e0",
                     font=ctk.CTkFont("Arial", 11)).pack(pady=(0, 14))

        def _reales():
            win.destroy()
            self._reconstruccion_imagenes_reales()

        def _phantoms():
            win.destroy()
            self.analisis_cuna_faltante()

        def _volumen3d():
            win.destroy()
            self.generar_volumen_3d()

        ctk.CTkButton(win, text="📷  Imágenes Reales (Tilt Series)",
                      command=_reales,
                      fg_color="#1e4d8c", hover_color="#2563ab",
                      corner_radius=8, height=40).pack(fill="x", padx=28, pady=6)
        ctk.CTkButton(win, text="🔬  Phantoms 2D + Cuña Faltante (SSIM/PSNR)",
                      command=_phantoms,
                      fg_color="#7c3aed", hover_color="#6d28d9",
                      corner_radius=8, height=40).pack(fill="x", padx=28, pady=6)
        ctk.CTkButton(win, text="🧊  Volumen 3D Completo (Slices → Render)",
                      command=_volumen3d,
                      fg_color="#166534", hover_color="#15803d",
                      corner_radius=8, height=40).pack(fill="x", padx=28, pady=6)
        ctk.CTkLabel(win,
                     text="Volumen 3D: apila todos los slices reconstruidos\ny renderiza la superficie isométrica del objeto",
                     text_color="#93c5fd",
                     font=ctk.CTkFont("Arial", 9)).pack(pady=(8, 0))

    def _reconstruccion_imagenes_reales(self):
        """Reconstrucción FBP con imágenes TEM/SEM reales (flujo original)."""
        archivos = filedialog.askopenfilenames(
            title="Seleccionar Serie de Imágenes (Tilt Series)",
            filetypes=[("Imágenes", "*.jpg *.jpeg *.png *.tif *.tiff *.bmp"), ("Todos", "*.*")]
        )
        if not archivos:
            return
        if len(archivos) < 3:
            messagebox.showwarning("Aviso", "Se requieren al menos 3 imágenes.")
            return
        ang_input = simpledialog.askstring(
            "Ángulos", "Introduce los ángulos separados por coma (ej: -60,-30,0,30,60):")
        if not ang_input:
            return
        try:
            angulos = [float(a.strip()) for a in ang_input.split(",")]
        except Exception as e:
            messagebox.showerror("Error", f"Ángulos inválidos: {e}")
            return
        if len(angulos) != len(archivos):
            messagebox.showerror("Error", "Número de ángulos no coincide con imágenes.")
            return
        try:
            serie = []
            for f in archivos:
                img = cv2.imread(f, cv2.IMREAD_GRAYSCALE)
                if img is None:
                    continue
                img = cv2.GaussianBlur(img, (3, 3), 0)
                img = cv2.resize(img, (256, 256))
                serie.append(img)
            if len(serie) < 3:
                messagebox.showerror("Error", "Error cargando imágenes.")
                return
            serie = np.array(serie)
            sinograma = np.array([img.sum(axis=0) for img in serie]).T
            rec = iradon(sinograma, theta=angulos, filter_name="ramp",
                          circle=True, interpolation="cubic")
            fig, axes = plt.subplots(1, 3, figsize=(14, 5))
            axes[0].imshow(sinograma, cmap="gray", aspect="auto")
            axes[0].set_title("Sinograma"); axes[0].axis("off")
            axes[1].imshow(rec, cmap="gray")
            axes[1].set_title("Reconstrucción FBP"); axes[1].axis("off")
            mid = rec.shape[0] // 2
            axes[2].plot(rec[mid, :], color="cyan")
            axes[2].set_title(f"Perfil Central (y={mid})")
            axes[2].set_xlabel("Pixel"); axes[2].set_ylabel("Intensidad")
            plt.tight_layout()
            plt.show()
        except Exception as e:
            print(f"[tomografia_real] {e}")
            messagebox.showerror("Error — Reconstrucción 3D", str(e))

    # ─────────────────────────────────────────────
    def abrir_ajustes_asistente(self):
        """Ventana de configuración del asistente Feynman (modelo, nombre, etc.)."""
        win = tk.Toplevel(self.root)
        win.title("⚙️ Ajustes del Asistente Feynman")
        win.geometry("380x320")
        win.configure(bg="#1a1a2e")
        win.resizable(False, False)
        win.grab_set()
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        win.geometry(f"+{(sw-380)//2}+{(sh-320)//2}")

        tk.Label(win, text="⚙️ Ajustes del Asistente Feynman",
                 font=("Arial", 13, "bold"), bg="#1a1a2e", fg="#39FF14").pack(pady=(16, 6))

        # Nombre de usuario
        frm_n = tk.Frame(win, bg="#1a1a2e")
        frm_n.pack(fill="x", padx=24, pady=6)
        tk.Label(frm_n, text="Tu nombre:", bg="#1a1a2e", fg="white",
                 font=("Arial", 9)).pack(anchor="w")
        var_nombre = tk.StringVar(value=self._ia_nombre_usuario)
        ent_nombre = tk.Entry(frm_n, textvariable=var_nombre, bg="#0f3460", fg="white",
                               insertbackground="white", font=("Arial", 10), relief="flat")
        ent_nombre.pack(fill="x", pady=4)

        # Modelo Ollama
        frm_m = tk.Frame(win, bg="#1a1a2e")
        frm_m.pack(fill="x", padx=24, pady=6)
        tk.Label(frm_m, text="Modelo Ollama:", bg="#1a1a2e", fg="white",
                 font=("Arial", 9)).pack(anchor="w")
        var_modelo = tk.StringVar(value=self._ia_modelo_ollama)
        cb = ttk.Combobox(frm_m, textvariable=var_modelo,
                          values=["llama3.2:1b", "llama3.2", "llama3.1", "mistral", "gemma2", "phi3", "qwen2.5"],
                          state="readonly", width=18)
        cb.pack(anchor="w", pady=4)

        # Estado Ollama
        estado_txt = "🟢 Ollama conectado" if self._ia_ollama_ok else "🟡 Modo básico activo"
        lbl_estado = tk.Label(win, text=estado_txt,
                              font=("Arial", 9, "bold"), bg="#1a1a2e",
                              fg="#39FF14" if self._ia_ollama_ok else "#FFD700")
        lbl_estado.pack(pady=4)

        def reconectar():
            threading.Thread(target=self._ia_verificar_ollama, daemon=True).start()
            win.after(3500, lambda: lbl_estado.config(
                text="🟢 Ollama conectado" if self._ia_ollama_ok else "🟡 Modo básico activo",
                fg="#39FF14" if self._ia_ollama_ok else "#FFD700"))

        tk.Button(win, text="🔄 Reconectar Ollama", command=reconectar,
                  bg="#5a5a5a", fg="black", font=("Arial", 9, "bold"),
                  relief="raised", padx=10, pady=3, cursor="hand2").pack(pady=4)

        def guardar():
            self._ia_nombre_usuario = var_nombre.get().strip()
            self._ia_modelo_ollama  = var_modelo.get()
            self._ia_guardar_nombre(self._ia_nombre_usuario)
            win.destroy()

        tk.Button(win, text="💾 Guardar", command=guardar,
                  bg="#39FF14", fg="black", font=("Arial", 10, "bold"),
                  relief="raised", padx=14, pady=5, cursor="hand2").pack(pady=10)

    # ─────────────────────────────────────────────
    #  VENTANA DE AJUSTES
    # ─────────────────────────────────────────────
    # ─────────────────────────────────────────────
    #  TAMAÑO DE LETRA (Ajustes)
    # ─────────────────────────────────────────────
    def _ruta_ajustes_usuario(self):
        base = os.getenv("APPDATA") or os.path.expanduser("~")
        carpeta = os.path.join(base, "NANOSYSTEM")
        try:
            os.makedirs(carpeta, exist_ok=True)
        except Exception:
            pass
        return os.path.join(carpeta, "nanosystem_ajustes.json")

    def _cargar_escala_letra(self):
        esc = 1.0
        try:
            with open(self._ruta_ajustes_usuario(), "r", encoding="utf-8") as fh:
                esc = float(json.load(fh).get("escala_letra", 1.0))
        except Exception:
            esc = 1.0
        self.escala_letra = max(0.8, min(1.3, esc))
        if abs(self.escala_letra - 1.0) > 0.001:
            self.root.after(400, lambda: self.aplicar_escala_letra(self.escala_letra, guardar=False))

    def aplicar_escala_letra(self, escala, guardar=True):
        """Cambia el tamaño de letra de toda la interfaz (barra, menús, panel, tabla y pestañas)."""
        import tkinter.font as tkfont
        try:
            escala = max(0.8, min(1.3, float(escala)))
        except Exception:
            return
        self.escala_letra = escala
        contenedores = (ctk.CTkFrame, ctk.CTkScrollableFrame)
        tipos_tk = (tk.Label, tk.Button, tk.Menubutton, tk.Menu, tk.Text, tk.Entry,
                    tk.Checkbutton, tk.Radiobutton, tk.Listbox)

        def visitar(w):
            try:
                if isinstance(w, ctk.CTkBaseClass):
                    try:
                        f = w.cget("font")
                    except Exception:
                        f = None
                    if isinstance(f, ctk.CTkFont):
                        if not hasattr(f, "_nano_base"):
                            f._nano_base = abs(f.cget("size"))
                        f.configure(size=max(6, round(f._nano_base * escala)))
                elif isinstance(w, tipos_tk):
                    m = w.master
                    if isinstance(m, ctk.CTkBaseClass) and not isinstance(m, contenedores):
                        return      # widget interno de un control CTk: lo maneja CTk
                    if not hasattr(w, "_nano_base"):
                        a = tkfont.Font(root=self.root, font=w.cget("font")).actual()
                        w._nano_base = (a["family"], abs(a["size"]), a["weight"], a["slant"])
                    fam, sz, wt, sl = w._nano_base
                    estilo = [x for x in (("bold" if wt == "bold" else None),
                                          ("italic" if sl == "italic" else None)) if x]
                    w.configure(font=(fam, max(6, round(sz * escala)), *estilo))
            except Exception:
                pass

        def recorrer(w):
            visitar(w)
            for h in w.winfo_children():
                recorrer(h)

        recorrer(self.root)
        try:
            st = ttk.Style()
            st.configure("Nano.Treeview", font=("Arial", max(6, round(9 * escala))),
                         rowheight=max(16, round(22 * escala)))
            st.configure("Nano.Treeview.Heading", font=("Arial", max(6, round(9 * escala)), "bold"))
            st.configure("Nano.TNotebook.Tab", font=("Arial", max(6, round(10 * escala))))
        except Exception:
            pass
        try:
            self.root.update_idletasks()
            self._reubicar_pestañas_plegables()
        except Exception:
            pass
        if guardar:
            try:
                with open(self._ruta_ajustes_usuario(), "w", encoding="utf-8") as fh:
                    json.dump({"escala_letra": round(escala, 2)}, fh)
            except Exception as e:
                print(f"[ajustes] no se pudo guardar el tamaño de letra: {e}")

    def ventana_ajustes(self):
        ajustes_win = ctk.CTkToplevel(self.root)
        self._ajustes_win_ref = ajustes_win  # SOLUCIÓN: permite refrescarla si cambia el idioma
        ajustes_win.title(self.textos[self.idioma]["ajustes_t"])
        ajustes_win.geometry("360x540")
        ajustes_win.grab_set()
        ctk.CTkLabel(ajustes_win, text=("CONFIGURACIÓN GENERAL" if self.idioma == "ES" else "GENERAL SETTINGS"),
                     font=ctk.CTkFont("Arial", 13, "bold"),
                     text_color="#93c5fd").pack(pady=12)
        ctk.CTkLabel(ajustes_win, text="Idioma / Language:",
                     text_color="#e0e0e0").pack()
        combo_id = ttk.Combobox(ajustes_win, values=["Español", "English"],
                                state="readonly", width=18)
        combo_id.set("Español" if self.idioma == "ES" else "English")
        combo_id.pack(pady=6)
        combo_id.bind("<<ComboboxSelected>>",
                      lambda e: self.cambiar_idioma(combo_id.get()))
        # ── Tamaño de letra ─────────────────────────────────────
        ctk.CTkLabel(ajustes_win, text=("Tamaño de letra:" if self.idioma == "ES" else "Font size:"),
                     text_color="#e0e0e0").pack(pady=(10, 0))
        frm_fs = ctk.CTkFrame(ajustes_win, fg_color="transparent")
        frm_fs.pack(pady=4)
        _esc_ini = getattr(self, "escala_letra", 1.0)
        var_fs = tk.DoubleVar(value=_esc_ini)
        lbl_fs = ctk.CTkLabel(frm_fs, text=f"{round(_esc_ini * 100)}%", width=48,
                              text_color="#39FF14")
        sld_fs = ctk.CTkSlider(frm_fs, from_=0.8, to=1.3, number_of_steps=10,
                               variable=var_fs, width=170,
                               command=lambda v: lbl_fs.configure(text=f"{round(float(v) * 100)}%"),
                               button_color="#39FF14", progress_color="#1e4d8c")
        sld_fs.bind("<ButtonRelease-1>",
                    lambda e: self.aplicar_escala_letra(var_fs.get()))
        sld_fs.pack(side="left", padx=(0, 6))
        lbl_fs.pack(side="left")

        def _fs_restablecer():
            var_fs.set(1.0)
            lbl_fs.configure(text="100%")
            self.aplicar_escala_letra(1.0)
        ctk.CTkButton(ajustes_win, text=("Restablecer tamaño" if self.idioma == "ES" else "Reset size"),
                      command=_fs_restablecer, width=140, height=26,
                      fg_color="#1e4d8c", hover_color="#2563ab", corner_radius=8).pack(pady=(0, 4))
        # ── Separador ──────────────────────────────────────────
        ctk.CTkFrame(ajustes_win, height=2, fg_color="#334155").pack(fill="x", padx=20, pady=14)
        # ── Información del Programa ────────────────────────────
        ctk.CTkLabel(ajustes_win, text=("ℹ️  Información del Programa" if self.idioma == "ES" else "ℹ️  Program Information"),
                     font=ctk.CTkFont("Arial", 12, "bold"),
                     text_color="#93c5fd").pack(pady=(0, 8))
        if self.idioma == "ES":
            info_lines = [
                ("Nombre",        "Software Nanosystem"),
                ("Versión",       VERSION_PROGRAMA),
                ("Desarrollador", "Henry Alejandro Jurado Muñoz (HJ)"),
                ("Asesores",      "Dr. Khirbet López Velázquez"),
                ("",               "Dr. Adolfo López Sánchez"),
                ("Institución",   "Universidad Politécnica de Tapachula"),
                ("Licencia",      "Uso académico / investigación"),
            ]
        else:
            info_lines = [
                ("Name",        "Software Nanosystem"),
                ("Version",     VERSION_PROGRAMA),
                ("Developer",   "Henry Alejandro Jurado Muñoz (HJ)"),
                ("Advisors",    "Dr. Khirbet López Velázquez"),
                ("",            "Dr. Adolfo López Sánchez"),
                ("Institution", "Universidad Politécnica de Tapachula"),
                ("License",     "Academic / research use"),
            ]

        frm_info = ctk.CTkFrame(ajustes_win, fg_color="#1e293b", corner_radius=8)
        frm_info.pack(fill="x", padx=20, pady=2)
        for etiqueta, valor in info_lines:
            fila = ctk.CTkFrame(frm_info, fg_color="transparent")
            fila.pack(fill="x", padx=10, pady=2)
            ctk.CTkLabel(fila, text=(f"{etiqueta}:" if etiqueta else ""),
                         font=ctk.CTkFont("Arial", 10, "bold"),
                         text_color="#94a3b8", width=100, anchor="w").pack(side="left")
            ctk.CTkLabel(fila, text=valor,
                         font=ctk.CTkFont("Arial", 10),
                         text_color="#e2e8f0", anchor="w").pack(side="left")
        ctk.CTkButton(ajustes_win, text=("Cerrar" if self.idioma == "ES" else "Close"),
                      command=ajustes_win.destroy,
                      fg_color="#dc2626", hover_color="#b91c1c",
                      corner_radius=8).pack(pady=14)

    def undo_last_point(self):
        if self.points:
            self.points.pop()
            self.update_view()

    def _finalizar_trazo_actual(self, event=None):
        """SOLICITADO: Ctrl+X. Cierra/fija el trazo en curso (línea recta,
        mano alzada, ángulo, distancia, rectángulo o círculo) tal como está
        en ese momento y lo deja guardado en el lienzo como una figura
        independiente, para luego empezar un trazo totalmente nuevo y
        separado con la misma herramienta, sin necesidad de cambiar de
        herramienta ni de perder el trazo anterior."""
        self._cancelar_autoguardado()
        if self._dib_finalizar_en_curso():      # polilínea / forma libre de Dibujo
            return
        if not self.points or len(self.points) < 2:
            return
        m = self.modo.get()
        self._push_points_undo()
        if m in ("rect", "circ"):
            self._guardar_forma_persistente(m, self.points[0], self.points[-1])
        elif m == "recta":
            self._guardar_trazo_persistente("puntos", self.points[:2])
        elif m in ("puntos", "mano_alzada", "ang", "distancia"):
            self._guardar_trazo_persistente(m, self.points)
        else:
            return
        self.points = []
        if hasattr(self, "_tab_activa") and self._tab_activa in self._tabs:
            self._tabs[self._tab_activa]["points"] = self.points
        self.update_view()

    # ─────────────────────────────────────────────
    #  EXPORTAR CSV
    # ─────────────────────────────────────────────
    def export_to_csv(self):
        if not self.historial:
            messagebox.showwarning("HJ", "No hay datos para exportar.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")])
        if path:
            try:
                with open(path, mode='w', newline='', encoding='utf-8') as f:
                    writer = csv.writer(f)
                    writer.writerow(["ID", "Nombre", "Area", "Perimetro", "Circularidad", "Unidad"])
                    writer.writerows(self.historial)
                messagebox.showinfo("HJ", "Datos exportados con éxito.")
            except Exception as e:
                print(f"[export_csv] {e}")
                messagebox.showerror("Error al exportar CSV", str(e))

    def _on_modo_changed(self, *args):
        """Al cambiar de herramienta, el trazo en progreso de la herramienta
        anterior queda obsoleto para seguir dibujando con la nueva
        herramienta (sus puntos no significan lo mismo), así que se saca
        de self.points. CORRECCIÓN: antes solo se conservaba visualmente
        si la herramienta anterior era rect/circ; cualquier otra
        (línea recta, mano alzada, ángulo, distancia) simplemente se
        borraba del lienzo al cambiar de herramienta. Ahora TODAS las
        herramientas guardan su trazo como una figura/trazo persistente
        antes de limpiar self.points, así el dibujo no desaparece.
        El trazo anterior también queda disponible en 'Deshacer' por si
        el cambio de herramienta fue accidental."""
        modo_anterior = getattr(self, "_modo_previo", None)
        self._modo_previo = self.modo.get()
        self._dib_finalizar_en_curso(refrescar=False)   # lo pendiente de Dibujo se guarda al cambiar de herramienta
        self._aplicar_cursor_modo()
        if not self.points:
            return
        if modo_anterior in ("rect", "circ") and len(self.points) >= 2:
            self._guardar_forma_persistente(modo_anterior, self.points[0], self.points[-1])
        elif modo_anterior in ("puntos", "mano_alzada", "ang", "distancia") and len(self.points) >= 2:
            self._guardar_trazo_persistente(modo_anterior, self.points)
        self._push_points_undo()
        self.points = []
        if hasattr(self, "_tab_activa") and self._tab_activa in self._tabs:
            self._tabs[self._tab_activa]["points"] = self.points
        if self.canvas is not None and self.img_original is not None:
            self.update_view()

    # ─────────────────────────────────────────────
    #  EDICIÓN DE LA TABLA DE MEDIDAS (doble clic sobre una celda)
    # ─────────────────────────────────────────────
    _TREE_COLS = ("ID", "Nombre", "Área", "Perím.", "Feret_Max", "Feret_Min", "Circ.", "U")
    _TREE_COLS_NUMERICAS = {"Área", "Perím.", "Feret_Max", "Feret_Min", "Circ."}

    def _tree_iniciar_edicion(self, event):
        """Doble clic sobre una celda de la tabla de medidas la vuelve
        editable (nombre, área, perímetro, Feret, circularidad o unidad).
        Al confirmar (Enter o clic fuera), el cambio se refleja tanto en
        la tabla visible como en self.historial (usado por exportar/estadísticas).
        DEPURACIÓN: todo el cuerpo va en try/except y muestra el error en una
        ventana emergente, porque un error dentro de un callback de Tkinter
        normalmente solo se imprime en la consola y pasa inadvertido si no
        hay una terminal abierta."""
        try:
            region = self.tree.identify_region(event.x, event.y)
            if region != "cell":
                return
            row_id = self.tree.identify_row(event.y)
            col_id = self.tree.identify_column(event.x)  # ej. '#2'
            if not row_id or not col_id:
                return
            col_idx = int(col_id.replace("#", "")) - 1
            if col_idx < 0 or col_idx >= len(self._TREE_COLS):
                return
            nombre_col = self._TREE_COLS[col_idx]
            bbox = self.tree.bbox(row_id, col_id)
            if not bbox:
                return
            x, y, w, h = bbox
            valor_actual = self.tree.set(row_id, col_id)

            entry = tk.Entry(self.tree, font=("Arial", 9))
            entry.place(x=x, y=y, width=w, height=h)
            entry.insert(0, valor_actual)
            entry.select_range(0, "end")
            entry.focus_force()
        except Exception as e:
            import traceback
            messagebox.showerror("HJ - Error al editar tabla", traceback.format_exc())
            return

        def _guardar(evt=None):
            try:
                if not entry.winfo_exists():
                    return
                nuevo_valor = entry.get().strip()
                if col_idx == 0:                      # ID (letras): se cambia también en el trazo
                    fila_id = self.tree.index(row_id)
                    entry.destroy()
                    self._set_id_fila(fila_id, nuevo_valor)
                    return
                if nombre_col in self._TREE_COLS_NUMERICAS:
                    try:
                        float(nuevo_valor.replace(",", "."))
                    except ValueError:
                        messagebox.showwarning(
                            "HJ", f"'{nombre_col}' debe ser un número. Se mantiene el valor anterior.")
                        entry.destroy()
                        return
                idx_fila = self.tree.index(row_id)
                base = self._historial_base
                if col_idx == 0:
                    pass
                elif 0 <= idx_fila < len(base):
                    fila = list(base[idx_fila])
                    while len(fila) <= col_idx:
                        fila.append("")
                    fila[col_idx] = nuevo_valor
                    base[idx_fila] = tuple(fila)
                    if hasattr(self, "_tab_activa") and self._tab_activa in self._tabs:
                        self._tabs[self._tab_activa]["historial"] = list(base)
                else:
                    figs = self._filas_figuras()
                    k = idx_fila - len(base)
                    if 0 <= k < len(figs):
                        sh = figs[k][0]
                        if nombre_col == "Nombre":
                            sh["nombre"] = nuevo_valor
                        else:
                            sh.setdefault("ov", {})[str(col_idx)] = nuevo_valor
                entry.destroy()
                self._sync_tabla()
            except Exception:
                import traceback
                messagebox.showerror("HJ - Error al guardar edición", traceback.format_exc())

        def _cancelar(evt=None):
            if entry.winfo_exists():
                entry.destroy()

        entry.bind("<Return>", _guardar)
        entry.bind("<KP_Enter>", _guardar)
        entry.bind("<FocusOut>", _guardar)
        entry.bind("<Escape>", _cancelar)

    def clear_history(self):
        if messagebox.askyesno("HJ", "¿Borrar todo el historial de medidas?\n"
                                     "(También se quitarán del lienzo las figuras medidas.)"):
            self.historial = []
            self.formas_guardadas.clear()
            self.trazos_guardados.clear()
            self._deseleccionar()
            self.detecciones_auto = []  # CORRECCIÓN: limpiar también las marcas de auto-detección
            if hasattr(self, "_tab_activa") and self._tab_activa in self._tabs:
                self._tabs[self._tab_activa]["detecciones_auto"] = []
                self._tabs[self._tab_activa]["roi_auto"] = None   # también se quita el cuadro de análisis
            self.roi_auto = None
            self._roi_cancelar()
            try:
                self.canvas.delete("roi_auto")
            except Exception:
                pass
            for item in self.tree.get_children():
                self.tree.delete(item)
            self.update_statistics()
            if self.canvas is not None and self.img_original is not None:
                self.update_view()

    # ─────────────────────────────────────────────
    #  DESHACER / REHACER (trazo actual, punto por punto)
    # ─────────────────────────────────────────────
    def _snapshot_formas(self):
        return [dict(f) for f in self.formas_guardadas]

    def _snapshot_trazos(self):
        return [dict(t, puntos=list(t["puntos"])) for t in self.trazos_guardados]

    def _snapshot_textos(self):
        return [dict(t) for t in self.textos_interactivos]

    def _snapshot_dibujos(self):
        return [dict(d, puntos=list(d.get("puntos") or [])) for d in self.dibujos_guardados]

    def _estado_para_undo(self):
        return (list(self.points), self._snapshot_formas(),
                self._snapshot_trazos(), self._snapshot_textos(), self._snapshot_dibujos())

    def _restaurar_estado(self, est):
        self.points, self.formas_guardadas, self.trazos_guardados = est[0], est[1], est[2]
        if len(est) > 3:
            self.textos_interactivos = est[3]
        if len(est) > 4:
            self.dibujos_guardados = est[4]
        data = self._tabs[self._tab_activa]
        data["dibujos"] = self.dibujos_guardados
        data["points"] = self.points
        data["formas"] = self.formas_guardadas
        data["trazos"] = self.trazos_guardados
        data["textos_interactivos"] = self.textos_interactivos
        self._deseleccionar()
        self._sync_tabla()
        self.update_view()

    def _push_points_undo(self):
        """Guarda el estado (puntos, figuras, trazos y textos) ANTES de un cambio,
        para poder deshacerlo / rehacerlo."""
        if not hasattr(self, "_tab_activa") or self._tab_activa not in self._tabs:
            return
        data = self._tabs[self._tab_activa]
        pila_deshacer = data.setdefault("points_undo", [])
        pila_deshacer.append(self._estado_para_undo())
        if len(pila_deshacer) > 200:
            pila_deshacer.pop(0)
        data["points_redo"] = []

    def deshacer_historial(self):
        """Revierte el último paso: punto, figura creada/movida/editada/eliminada o texto.
        La tabla de medidas se actualiza sola."""
        if not hasattr(self, "_tab_activa") or self._tab_activa not in self._tabs:
            return
        data = self._tabs[self._tab_activa]
        pila_deshacer = data.setdefault("points_undo", [])
        if not pila_deshacer:
            return
        data.setdefault("points_redo", []).append(self._estado_para_undo())
        self._restaurar_estado(pila_deshacer.pop())

    def rehacer_historial(self):
        """Vuelve a aplicar el último paso deshecho (y actualiza la tabla)."""
        if not hasattr(self, "_tab_activa") or self._tab_activa not in self._tabs:
            return
        data = self._tabs[self._tab_activa]
        pila_rehacer = data.setdefault("points_redo", [])
        if not pila_rehacer:
            return
        data.setdefault("points_undo", []).append(self._estado_para_undo())
        self._restaurar_estado(pila_rehacer.pop())

    # ────────────────────────────────────────────────
    #  LUPA
    # ────────────────────────────────────────────────
    def _escape_general(self, event=None):
        """SOLUCIÓN: la tecla Esc ahora apaga la lupa si está activa
        (equivalente a volver a pulsar el botón 'Lupa')."""
        if getattr(self, "_roi_modo", False):
            self._roi_cancelar()
            return
        if self._dib_ini is not None or self._dib_pts:      # cancelar el dibujo en curso
            self._dib_cancelar_en_curso()
            try:
                self.update_view()
            except Exception:
                pass
            return
        if self.lupa_activa:
            self.toggle_lupa()

    def toggle_lupa(self):
        self.lupa_activa = not self.lupa_activa
        self.btn_lupa_top.configure(
            fg_color="#0f3460" if self.lupa_activa else "#1e4d8c")
        if self.lupa_activa:
            # Ventana flotante sin decoración, siempre encima
            self.lupa_window = tk.Toplevel(self.root)
            self.lupa_window.overrideredirect(True)
            self.lupa_window.attributes("-topmost", True)
            self.lupa_window.configure(bg="#000000")
            # Marco verde neón
            borde = tk.Frame(self.lupa_window, bg="#39FF14", padx=2, pady=2)
            borde.pack()

            # SOLUCIÓN: barra de control de zoom de la lupa (editable)
            barra_zoom = tk.Frame(borde, bg="#0a0a0a")
            barra_zoom.pack(fill="x")
            tk.Button(barra_zoom, text="−", command=lambda: self._lupa_cambiar_zoom(-1),
                      font=("Arial", 10, "bold"), bg="#1a1a2e", fg="#39FF14",
                      relief="flat", width=2, cursor="hand2").pack(side="left")
            self.lbl_lupa_zoom = tk.Label(
                barra_zoom, text=f"{self.lupa_zoom_factor:.1f}x",
                font=("Arial", 9, "bold"), bg="#0a0a0a", fg="#39FF14")
            self.lbl_lupa_zoom.pack(side="left", expand=True)
            tk.Button(barra_zoom, text="+", command=lambda: self._lupa_cambiar_zoom(1),
                      font=("Arial", 10, "bold"), bg="#1a1a2e", fg="#39FF14",
                      relief="flat", width=2, cursor="hand2").pack(side="right")

            self.lupa_canvas = tk.Canvas(borde, width=self.LUPA_TAM_CANVAS,
                                          height=self.LUPA_TAM_CANVAS,
                                          bg="black", highlightthickness=0)
            self.lupa_canvas.pack()
            # Rueda del mouse sobre la lupa también ajusta el zoom
            self.lupa_canvas.bind("<MouseWheel>", self._lupa_wheel_zoom)
            self.lupa_canvas.bind("<Button-4>", lambda e: self._lupa_cambiar_zoom(1))
            self.lupa_canvas.bind("<Button-5>", lambda e: self._lupa_cambiar_zoom(-1))

            # Posición inicial: esquina superior derecha del canvas principal
            cx = self.canvas.winfo_rootx() + self.canvas.winfo_width() - 280
            cy = self.canvas.winfo_rooty() + 10
            self.lupa_window.geometry(f"+{cx}+{cy}")
            self.lupa_window.bind("<Escape>", self._escape_general)  # refuerzo directo
            self.canvas.config(cursor="crosshair")
            self.canvas.bind("<Motion>", self.actualizar_lupa)
            self._lupa_ultimo_evento = None
        else:
            if self.lupa_window and self.lupa_window.winfo_exists():
                self.lupa_window.destroy()
            self.lupa_window = None
            self.canvas.config(cursor="")
            self.canvas.unbind("<Motion>")
            self.canvas.delete("lens")

    def _lupa_wheel_zoom(self, event):
        self._lupa_cambiar_zoom(1 if event.delta > 0 else -1)

    def _lupa_cambiar_zoom(self, direccion):
        """SOLUCIÓN: permite editar el zoom de la lupa (antes fijo en ~4.3x).
        direccion = +1 acerca, -1 aleja. Rango permitido: 2x a 12x."""
        paso = 0.5
        nuevo = self.lupa_zoom_factor + direccion * paso
        self.lupa_zoom_factor = max(2.0, min(12.0, nuevo))
        if hasattr(self, "lbl_lupa_zoom"):
            self.lbl_lupa_zoom.config(text=f"{self.lupa_zoom_factor:.1f}x")
        # Refresca la vista de inmediato con la última posición conocida
        if getattr(self, "_lupa_ultimo_evento", None) is not None:
            self.actualizar_lupa(self._lupa_ultimo_evento)

    def _lupa_dibujar_overlay(self, box, sx, sy):
        """SOLUCIÓN: dibuja sobre la lupa el trazo en curso (líneas/ángulos/
        rectángulo/círculo que estás midiendo) y las figuras persistentes
        guardadas, para que la lupa 'respete' lo que ya trazaste en la
        imagen principal en vez de mostrar solo los píxeles de la foto."""
        def mapear(px, py):
            return (px - box[0]) * sx, (py - box[1]) * sy

        # 1) Figuras persistentes (rect/circ guardados)
        for forma in self.formas_guardadas:
            p0, p1 = forma["p0"], forma["p1"]
            x0, y0 = mapear(*p0)
            x1, y1 = mapear(*p1)
            color = forma.get("color", "#00ff00")
            grosor = max(1, forma.get("grosor", 2))
            if forma["tipo"] == "rect":
                self.lupa_canvas.create_rectangle(
                    x0, y0, x1, y1, outline=color, width=grosor, tags="lupa_overlay")
            else:
                r_forma = math.dist((x0, y0), (x1, y1))
                self.lupa_canvas.create_oval(
                    x0 - r_forma, y0 - r_forma, x0 + r_forma, y0 + r_forma,
                    outline=color, width=grosor, tags="lupa_overlay")

        # 2) Trazo actual en progreso (línea/ángulo/mano alzada/rect/circ)
        if self.points:
            m = self.modo.get()
            pts_map = [mapear(*p) for p in self.points]
            if m == "rect" and len(pts_map) >= 2:
                self.lupa_canvas.create_rectangle(
                    *pts_map[0], *pts_map[-1], outline="#00ff00", width=2, tags="lupa_overlay")
            elif m == "circ" and len(pts_map) >= 2:
                r_forma = math.dist(pts_map[0], pts_map[-1])
                self.lupa_canvas.create_oval(
                    pts_map[0][0] - r_forma, pts_map[0][1] - r_forma,
                    pts_map[0][0] + r_forma, pts_map[0][1] + r_forma,
                    outline="#00ff00", width=2, tags="lupa_overlay")
            else:
                if len(pts_map) >= 2:
                    self.lupa_canvas.create_line(pts_map, fill="#39FF14", width=2, tags="lupa_overlay")
                for px, py in pts_map:
                    self.lupa_canvas.create_oval(
                        px - 3, py - 3, px + 3, py + 3,
                        fill="#39FF14", outline="white", tags="lupa_overlay")

    def actualizar_lupa(self, event):
        if not self.lupa_activa or not self.img_original:
            return
        # SOLUCIÓN: mantener Ctrl presionado "congela" la lupa (no se mueve
        # ni se redibuja), para poder llevar el mouse hasta los botones
        # +/- de zoom sin que la ventana se aleje persiguiendo el cursor.
        if event.state & 0x0004:
            return
        try:
            self._lupa_ultimo_evento = event
            x = self.canvas.canvasx(event.x) / self.zoom_level
            y = self.canvas.canvasy(event.y) / self.zoom_level
            # Rectángulo de selección en el canvas
            self.canvas.delete("lens")
            # SOLUCIÓN: el radio ahora depende del zoom editable de la lupa
            # (zoom mayor => radio de recorte menor => más "acercado")
            r = self.LUPA_TAM_CANVAS / (2 * self.lupa_zoom_factor)
            lx0 = (x - r) * self.zoom_level
            ly0 = (y - r) * self.zoom_level
            lx1 = (x + r) * self.zoom_level
            ly1 = (y + r) * self.zoom_level
            self.canvas.create_rectangle(lx0, ly0, lx1, ly1,
                                          outline="#39FF14", width=2, tags="lens")
            # Recorte y zoom
            box = (max(0, x - r), max(0, y - r),
                   min(self.img_filtrada.width,  x + r),
                   min(self.img_filtrada.height, y + r))
            crop = self.img_filtrada.crop(box)
            crop = crop.resize((self.LUPA_TAM_CANVAS, self.LUPA_TAM_CANVAS), Image.Resampling.LANCZOS)
            self.lupa_img_tk = ImageTk.PhotoImage(crop)
            self.lupa_canvas.delete("all")
            self.lupa_canvas.create_image(0, 0, anchor="nw", image=self.lupa_img_tk)
            # Escala real usada para mapear líneas/figuras (por eje, robusto
            # cerca de los bordes de la imagen donde el recorte se achica)
            ancho_box = max(1e-6, box[2] - box[0])
            alto_box  = max(1e-6, box[3] - box[1])
            sx = self.LUPA_TAM_CANVAS / ancho_box
            sy = self.LUPA_TAM_CANVAS / alto_box
            self._lupa_dibujar_overlay(box, sx, sy)
            # Cruz central
            cxm, cym = self.LUPA_TAM_CANVAS / 2, self.LUPA_TAM_CANVAS / 2
            self.lupa_canvas.create_line(cxm, cym - 15, cxm, cym + 15, fill="#39FF14", width=1)
            self.lupa_canvas.create_line(cxm - 15, cym, cxm + 15, cym, fill="#39FF14", width=1)
            # Mover ventana lupa junto al cursor (offset para no tapar)
            rx = event.x_root + 20
            ry = event.y_root - 140
            if self.lupa_window and self.lupa_window.winfo_exists():
                self.lupa_window.geometry(f"+{rx}+{ry}")
        except Exception as e:
            print(f"[lupa] {e}")

    # ─────────────────────────────────────────────
    #  CAPTURA DE PANTALLA
    # ─────────────────────────────────────────────
    def abrir_camara(self):
        # PUNTO 7: Guard para plataformas donde ImageGrab no está disponible
        if not _IMAGEGRAB_DISPONIBLE:
            messagebox.showwarning(
                "Captura no disponible",
                "La captura de pantalla no está soportada en este sistema.\n"
                "En Linux instala 'scrot' y reinstala Pillow."
            )
            return
        try:
            x, y = self.root.winfo_rootx(), self.root.winfo_rooty()
            w, h = self.root.winfo_width(), self.root.winfo_height()
            captura = ImageGrab.grab(bbox=(x, y, x + w, y + h))
            file_path = filedialog.asksaveasfilename(
                defaultextension=".png",
                filetypes=[("PNG", "*.png"), ("JPG", "*.jpg")],
                initialfile=f"Captura_{self.nombre_muestra_actual.get()}.png"
            )
            if file_path:
                captura.save(file_path)
                messagebox.showinfo("NANOSYSTEM", "Captura guardada con éxito.")
        except Exception as e:
            print(f"[camara] {e}")
            messagebox.showerror("Error", f"No se pudo realizar la captura: {e}")

    # ─────────────────────────────────────────────
    #  AUTO DETECCIÓN INTELIGENTE
    # ─────────────────────────────────────────────
    # ── Selección del cuadro (ROI) para la auto detección ─────────────
    def iniciar_autodeteccion_cuadro(self):
        """El usuario traza un cuadro sobre la imagen y la auto detección se hace solo dentro de él."""
        if self.img_original is None:
            messagebox.showwarning("HJ", "Cargue una imagen primero.")
            return
        if self.pixel_ratio == 1.0:
            self._notificar_no_calibrado()
            return
        if self.imagen_procesando:
            messagebox.showinfo("HJ", "Ya hay un proceso en curso, espere.")
            return
        self._set_modo_puntero("cursor")
        self._roi_cancelar()
        self.roi_auto = None
        _tid = getattr(self, "_tab_activa", None)
        if _tid in getattr(self, "_tabs", {}):
            self._tabs[_tid]["roi_auto"] = None
        self.canvas.delete("roi_auto")
        self._roi_modo = True
        self._roi_ini = None
        self.canvas.configure(cursor="crosshair")
        es = self.idioma == "ES"
        hint = tk.Frame(self.canvas, bg="#1e293b", highlightbackground="#fde047", highlightthickness=1)
        tk.Label(hint, text=("Traza un cuadro sobre la zona a analizar" if es
                             else "Draw a box over the area to analyze"),
                 bg="#1e293b", fg="#fde047", font=("Arial", 10, "bold")).pack(side="left", padx=8, pady=4)
        tk.Button(hint, text=("Imagen completa" if es else "Whole image"), command=self._roi_imagen_completa,
                  bg="#1e4d8c", fg="white", relief="flat", bd=0, padx=8, cursor="hand2").pack(side="left", padx=2, pady=4)
        tk.Button(hint, text=("Cancelar" if es else "Cancel"), command=self._roi_cancelar,
                  bg="#dc2626", fg="white", relief="flat", bd=0, padx=8, cursor="hand2").pack(side="left", padx=(2, 6), pady=4)
        hint.place(relx=0.5, y=8, anchor="n")
        self._hint_roi = hint

    def _auto_desde_ventana(self):
        """Botón AUTO DETECCIÓN de la ventana: oculta la ventana para ver la imagen y lanza la detección."""
        if self.img_original is None:
            messagebox.showwarning("HJ", "Cargue una imagen primero.", parent=self.ad_frame)
            return
        if self.pixel_ratio == 1.0 and self.ad_modo.get() == "medir":
            self._notificar_no_calibrado()
            return
        self.ad_frame.withdraw()
        if self.ad_usar_cuadro.get():
            self.iniciar_autodeteccion_cuadro()
        else:
            self.detectar_particulas_auto(roi=None)

    def _roi_cancelar(self):
        self._roi_modo = False
        self._roi_ini = None
        try:
            self.canvas.delete("roi_tmp")
            self.canvas.configure(cursor="")
        except Exception:
            pass
        h = getattr(self, "_hint_roi", None)
        if h is not None:
            try:
                h.destroy()
            except Exception:
                pass
            self._hint_roi = None

    def _roi_imagen_completa(self):
        self._roi_cancelar()
        self.detectar_particulas_auto(roi=None)

    def _roi_arrastre(self, event):
        ini = getattr(self, "_roi_ini", None)
        if not ini:
            return
        z = self.zoom_level
        self.canvas.delete("roi_tmp")
        self.canvas.create_rectangle(ini[0] * z, ini[1] * z,
                                     self.canvas.canvasx(event.x), self.canvas.canvasy(event.y),
                                     outline="#fde047", width=2, dash=(6, 4), tags="roi_tmp")

    def _roi_finalizar(self, event):
        ini = getattr(self, "_roi_ini", None)
        if not ini:
            return
        z = self.zoom_level
        xe = self.canvas.canvasx(event.x) / z
        ye = self.canvas.canvasy(event.y) / z
        W, H = self.img_original.size
        x0, x1 = sorted((max(0, min(W, ini[0])), max(0, min(W, xe))))
        y0, y1 = sorted((max(0, min(H, ini[1])), max(0, min(H, ye))))
        if (x1 - x0) < 20 or (y1 - y0) < 20:      # cuadro demasiado pequeño: se vuelve a trazar
            self.canvas.delete("roi_tmp")
            self._roi_ini = None
            return
        self.roi_auto = (x0, y0, x1, y1)
        _tid = getattr(self, "_tab_activa", None)
        if _tid in getattr(self, "_tabs", {}):
            self._tabs[_tid]["roi_auto"] = self.roi_auto
        self._roi_cancelar()
        self.update_view()
        self.detectar_particulas_auto(roi=self.roi_auto)

    def _dibujar_roi_auto(self):
        try:
            self.canvas.delete("roi_auto")
            r = getattr(self, "roi_auto", None)
            if not r:
                return
            z = self.zoom_level
            self.canvas.create_rectangle(r[0] * z, r[1] * z, r[2] * z, r[3] * z,
                                         outline="#fde047", width=2, dash=(6, 4), tags="roi_auto")
        except Exception:
            pass

    def detectar_particulas_auto(self, roi=None):
        if self.img_original is None:
            messagebox.showwarning("HJ", "Cargue una imagen primero.")
            return
        self._ad_modo_run = self.ad_modo.get() if hasattr(self, "ad_modo") else "medir"
        if self.pixel_ratio == 1.0 and self._ad_modo_run == "medir":
            self._notificar_no_calibrado()
            return
        if self.imagen_procesando:
            messagebox.showinfo("HJ", "Ya hay un proceso en curso, espere.")
            return
        self.imagen_procesando = True
        metodo = self.metodo_deteccion.get()
        hilo = threading.Thread(target=self._detectar_hilo, args=(metodo, roi), daemon=True)
        hilo.start()

    # ══════════════════════════════════════════════════════════════════
    #  ANÁLISIS DE IMAGEN — métricas para selección de pipeline
    # ══════════════════════════════════════════════════════════════════
    def _analizar_imagen(self, gris):
        """Calcula métricas cuantitativas de la imagen para elegir el pipeline óptimo."""
        contraste   = float(np.std(gris))
        mediana_int = float(np.median(gris))

        # Densidad de bordes con umbrales adaptativos (más preciso que fijos 50/150)
        bajo_c  = int(max(0,   0.67 * mediana_int))
        alto_c  = int(min(255, 1.33 * mediana_int))
        edges   = cv2.Canny(gris, bajo_c, alto_c)
        dens_bordes = float(np.sum(edges > 0)) / edges.size

        # Ratio de agrupamiento: cuántas partículas están tocándose
        blur7 = cv2.GaussianBlur(gris, (7, 7), 0)
        _, thresh_otsu = cv2.threshold(blur7, 0, 255,
                                       cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
        k3 = np.ones((3, 3), np.uint8)
        erosion  = cv2.erode(thresh_otsu, k3, iterations=2)
        n_sep, _ = cv2.connectedComponents(erosion)
        n_jun, _ = cv2.connectedComponents(thresh_otsu)
        ratio_agrup = n_jun / max(n_sep, 1)

        # Entropía de Laplaciano — mide textura y ruido
        entropia = float(np.std(cv2.Laplacian(gris, cv2.CV_64F)))

        # Bimodalidad del histograma (objetos vs fondo bien separados)
        hist      = cv2.calcHist([gris], [0], None, [256], [0, 256]).flatten()
        hist_norm = hist / hist.sum()
        picos     = np.where(
            (hist_norm[1:-1] > hist_norm[:-2]) &
            (hist_norm[1:-1] > hist_norm[2:])  &
            (hist_norm[1:-1] > 0.005)
        )[0]
        bimodal = len(picos) >= 2

        # Gradiente medio — indica si hay iluminación desigual
        grad_x    = cv2.Sobel(gris, cv2.CV_64F, 1, 0, ksize=3)
        grad_y    = cv2.Sobel(gris, cv2.CV_64F, 0, 1, ksize=3)
        grad_mag  = np.sqrt(grad_x**2 + grad_y**2)
        grad_mean = float(np.mean(grad_mag))

        return {
            "contraste":    contraste,
            "dens_bordes":  dens_bordes,
            "ratio_agrup":  ratio_agrup,
            "entropia":     entropia,
            "bimodal":      bimodal,
            "mediana":      mediana_int,
            "grad_mean":    grad_mean,
        }

    def _elegir_metodo_auto(self, gris):
        """Selección de pipeline basada en métricas cuantitativas de la imagen."""
        m = self._analizar_imagen(gris)
        # Imagen casi plana o muy oscura → CLAHE + adaptativo
        if m["contraste"] < 20:
            return "adaptativo"
        # Partículas muy pegadas → watershed multi-escala
        if m["ratio_agrup"] > 1.8:
            return "watershed_multi"
        # Imagen limpia bimodal con bordes → multi-umbral
        if m["bimodal"] and m["dens_bordes"] > 0.04:
            return "multi"
        # Bordes muy marcados → canny refinado
        if m["dens_bordes"] > 0.08:
            return "canny"
        # Mucha textura/ruido → adaptativo con CLAHE
        if m["entropia"] > 15:
            return "adaptativo"
        # Default sólido: watershed multi-escala
        return "watershed_multi"

    # ══════════════════════════════════════════════════════════════════
    #  PREPROCESAMIENTO — dos variantes según tipo de imagen
    # ══════════════════════════════════════════════════════════════════
    def _preprocesar(self, gris):
        """Preprocesamiento universal: bilateral + normalización + eliminación de fondo."""
        suavizado   = cv2.bilateralFilter(gris, 9, 75, 75)
        normalizado = cv2.normalize(suavizado, None, 0, 255, cv2.NORM_MINMAX)
        kernel_bg   = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (21, 21))
        fondo       = cv2.morphologyEx(normalizado, cv2.MORPH_OPEN, kernel_bg)
        sin_fondo   = cv2.subtract(normalizado, fondo)
        return cv2.normalize(sin_fondo, None, 0, 255, cv2.NORM_MINMAX)

    def _preprocesar_clahe(self, gris):
        """Preprocesamiento para bajo contraste: CLAHE + top-hat morfológico."""
        clahe   = cv2.createCLAHE(clipLimit=3.0, tileGridSize=(8, 8))
        eq      = clahe.apply(gris)
        # Top-hat: realza estructuras brillantes sobre fondo oscuro
        kb      = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (25, 25))
        tophat  = cv2.morphologyEx(eq, cv2.MORPH_TOPHAT, kb)
        result  = cv2.add(eq, tophat)
        return cv2.normalize(result, None, 0, 255, cv2.NORM_MINMAX)

    # ══════════════════════════════════════════════════════════════════
    #  HILO PRINCIPAL DE DETECCIÓN
    # ══════════════════════════════════════════════════════════════════
    def _detectar_hilo(self, metodo, roi=None):
        try:
            img_cv   = cv2.cvtColor(np.array(self.img_original), cv2.COLOR_RGB2BGR)
            gris_raw = cv2.cvtColor(img_cv, cv2.COLOR_BGR2GRAY)

            # ── Cuadro de análisis: solo se detecta dentro de él ──
            ox = oy = 0
            area_ref = None
            if roi:
                ox, oy = int(round(roi[0])), int(round(roi[1]))
                ex, ey = int(round(roi[2])), int(round(roi[3]))
                gris_raw = np.ascontiguousarray(gris_raw[oy:ey, ox:ex])
                area_ref = max(1, (ex - ox) * (ey - oy))

            def _a_imagen_completa(cs):
                if not (ox or oy):
                    return cs
                return [c + np.array([[[ox, oy]]], dtype=c.dtype) for c in cs]

            metodo_usado = metodo
            self._auto_info = ""

            # ── MÉTODO AUTO: detector pro (blobs multi-escala + watershed + validación) ──
            if metodo == "auto":
                try:
                    contornos_pro, info_pro = detectar_blobs_pro(gris_raw, return_info=True)
                except Exception as e_pro:
                    print(f"[detector_pro] {e_pro}")
                    import traceback; traceback.print_exc()
                    contornos_pro, info_pro = [], {}
                if contornos_pro:
                    r_px = info_pro.get("radio_tipico_px", 0.0)
                    r_real = r_px * self.pixel_ratio
                    u = self.unidad_actual.get()
                    self._auto_info = (
                        f"Objetos: {info_pro.get('polaridad', '?')}\n"
                        f"Radio típico: {r_px:.1f} px (≈ {r_real:.3g} {u})\n"
                        f"Excluidos por tocar el borde: {info_pro.get('descartados_borde', 0)}"
                        + ("\nBarra de escala/texto ignorados" if info_pro.get("barra_escala") else ""))
                    self.root.after(0, lambda c=_a_imagen_completa(contornos_pro):
                                    self._procesar_contornos(c, "auto (pro)", ya_filtrado=True,
                                                             area_ref=area_ref))
                    return
                # Si el detector pro no encontró nada, se prueba el pipeline clásico
                metodo_usado = self._elegir_metodo_auto(gris_raw)
            elif metodo == "watershed":
                metodo_usado = "watershed_multi"

            # Caché: solo regenerar si cambió la imagen o los filtros
            filtros_actuales = (
                round(self.brillo_val.get(), 3),
                round(self.contraste_val.get(), 3),
                self.es_gris.get()
            )
            if roi:
                # Con cuadro no se usa la caché (es solo una porción de la imagen)
                gris    = self._preprocesar(gris_raw)
                gris_cl = self._preprocesar_clahe(gris_raw)
                self._cache_gris = None
            else:
                if (self._cache_ruta != self.ruta_imagen_actual
                        or self._cache_gris is None
                        or self._cache_filtros != filtros_actuales):
                    self._cache_gris       = self._preprocesar(gris_raw)
                    self._cache_gris_clahe = self._preprocesar_clahe(gris_raw)
                    self._cache_ruta       = self.ruta_imagen_actual
                    self._cache_filtros    = filtros_actuales
                gris    = self._cache_gris
                gris_cl = self._cache_gris_clahe

            # Despachar al pipeline correcto
            if metodo_usado == "watershed_multi":
                contornos = self._detectar_watershed_multi(gris, gris_cl)
            elif metodo_usado == "multi":
                contornos = self._detectar_multi_umbral(gris, gris_cl)
            elif metodo_usado == "canny":
                contornos = self._detectar_canny(gris)
            else:
                contornos = self._detectar_adaptativo(gris_cl)

            # Deduplicar contornos solapados entre pipelines
            contornos = _a_imagen_completa(self._fusionar_contornos(contornos))

            self.root.after(0, lambda: self._procesar_contornos(contornos, metodo_usado,
                                                                area_ref=area_ref))
        except Exception as e:
            print(f"[deteccion_hilo] {e}")
            import traceback; traceback.print_exc()
            self.root.after(0, lambda msg=str(e): messagebox.showerror("Error - Detección", msg))
        finally:
            self.imagen_procesando = False

    # ══════════════════════════════════════════════════════════════════
    #  PIPELINES DE DETECCIÓN
    # ══════════════════════════════════════════════════════════════════
    def _detectar_watershed_multi(self, gris, gris_cl):
        """Watershed multi-escala: combina imagen normalizada + CLAHE con dos
        umbrales de transformada de distancia para separar partículas pegadas."""
        todos = []
        for g, factor_dt in [(gris, 0.50), (gris_cl, 0.45)]:
            blur = cv2.GaussianBlur(g, (7, 7), 0)
            _, thresh = cv2.threshold(blur, 0, 255,
                                      cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
            kernel   = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (4, 4))
            opening  = cv2.morphologyEx(thresh, cv2.MORPH_OPEN,  kernel, iterations=2)
            sure_bg  = cv2.dilate(opening, kernel, iterations=4)
            dist     = cv2.distanceTransform(opening, cv2.DIST_L2, 5)
            if dist.max() == 0:
                continue
            _, sure_fg = cv2.threshold(dist, factor_dt * dist.max(), 255, 0)
            sure_fg    = np.uint8(sure_fg)
            unknown    = cv2.subtract(sure_bg, sure_fg)
            _, markers = cv2.connectedComponents(sure_fg)
            markers    = markers + 1
            markers[unknown == 255] = 0
            img_bgr = cv2.cvtColor(g, cv2.COLOR_GRAY2BGR)
            cv2.watershed(img_bgr, markers)
            mask = np.zeros_like(g)
            mask[markers > 1] = 255
            kc   = np.ones((3, 3), np.uint8)
            mask = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, kc, iterations=1)
            cnts, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
            todos.extend(cnts)
        return todos

    def _detectar_multi_umbral(self, gris, gris_cl):
        """Tres pases de umbralización para capturar partículas claras,
        oscuras y de bajo contraste local sobre fondos mixtos."""
        todos  = []
        ke     = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
        blur5  = cv2.GaussianBlur(gris, (5, 5), 0)

        # Pase 1: Otsu invertido — partículas oscuras sobre fondo claro
        _, t1 = cv2.threshold(blur5, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
        t1    = cv2.morphologyEx(t1, cv2.MORPH_OPEN,  ke, iterations=1)
        t1    = cv2.morphologyEx(t1, cv2.MORPH_CLOSE, ke, iterations=2)
        c1, _ = cv2.findContours(t1, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        todos.extend(c1)

        # Pase 2: Otsu directo — partículas claras sobre fondo oscuro
        _, t2 = cv2.threshold(blur5, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
        t2    = cv2.morphologyEx(t2, cv2.MORPH_OPEN,  ke, iterations=1)
        t2    = cv2.morphologyEx(t2, cv2.MORPH_CLOSE, ke, iterations=2)
        c2, _ = cv2.findContours(t2, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        todos.extend(c2)

        # Pase 3: Adaptativo Gaussiano con CLAHE — contraste local
        blur_cl = cv2.medianBlur(gris_cl, 5)
        t3 = cv2.adaptiveThreshold(blur_cl, 255,
                                    cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                                    cv2.THRESH_BINARY_INV, 21, 5)
        t3 = cv2.morphologyEx(t3, cv2.MORPH_OPEN,  ke, iterations=1)
        t3 = cv2.morphologyEx(t3, cv2.MORPH_CLOSE, ke, iterations=1)
        c3, _ = cv2.findContours(t3, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        todos.extend(c3)

        return todos

    def _detectar_canny(self, gris):
        """Canny con umbrales automáticos por mediana + doble cierre morfológico."""
        mediana = float(np.median(gris))
        sigma   = 0.33
        bajo    = int(max(0,   (1.0 - sigma) * mediana))
        alto    = int(min(255, (1.0 + sigma) * mediana))
        blur    = cv2.GaussianBlur(gris, (5, 5), 0)
        edges   = cv2.Canny(blur, bajo, alto)
        kernel  = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
        edges   = cv2.dilate(edges, kernel, iterations=2)
        edges   = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, kernel, iterations=3)
        contornos, _ = cv2.findContours(edges, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        return contornos

    def _detectar_adaptativo(self, gris):
        """Adaptativo con CLAHE + apertura dual (kernel fino y grueso)."""
        blur  = cv2.medianBlur(gris, 5)
        thresh = cv2.adaptiveThreshold(blur, 255,
                                        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                                        cv2.THRESH_BINARY_INV, 15, 4)
        k3 = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
        k5 = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (5, 5))
        thresh = cv2.morphologyEx(thresh, cv2.MORPH_OPEN,  k3, iterations=2)
        thresh = cv2.morphologyEx(thresh, cv2.MORPH_CLOSE, k5, iterations=1)
        contornos, _ = cv2.findContours(thresh, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        return contornos

    # ══════════════════════════════════════════════════════════════════
    #  DEDUPLICACIÓN DE CONTORNOS (IoU de bounding boxes)
    # ══════════════════════════════════════════════════════════════════
    def _fusionar_contornos(self, contornos):
        """Elimina duplicados de pipelines multi usando IoU > 0.5 en bounding boxes.
        El contorno de mayor área gana cuando dos se solapan."""
        if len(contornos) <= 1:
            return contornos
        boxes  = [cv2.boundingRect(c) for c in contornos]
        usados = [False] * len(contornos)
        orden  = sorted(range(len(contornos)),
                        key=lambda i: boxes[i][2] * boxes[i][3], reverse=True)
        elegidos = []
        for i in orden:
            if usados[i]:
                continue
            x1, y1, w1, h1 = boxes[i]
            elegidos.append(contornos[i])
            usados[i] = True
            for j in orden:
                if usados[j] or j == i:
                    continue
                x2, y2, w2, h2 = boxes[j]
                ix    = max(0, min(x1+w1, x2+w2) - max(x1, x2))
                iy    = max(0, min(y1+h1, y2+h2) - max(y1, y2))
                inter = ix * iy
                union = w1*h1 + w2*h2 - inter
                if union > 0 and inter / union > 0.50:
                    usados[j] = True
        return elegidos

    def _calcular_circularidad(self, area, perimetro):
        if perimetro == 0:
            return 0.0
        return (4 * math.pi * area) / (perimetro ** 2)

    # ══════════════════════════════════════════════════════════════════
    #  FILTRADO Y REGISTRO DE RESULTADOS
    # ══════════════════════════════════════════════════════════════════
    def _procesar_contornos(self, contornos, metodo_usado="", ya_filtrado=False, area_ref=None):
        """Filtra contornos por área, circularidad, solidez y excentricidad.
        Registra en tabla e historial. Muestra resumen estadístico completo."""
        total_agregadas = 0
        contar      = (getattr(self, "_ad_modo_run", "medir") == "contar")
        if contar:       # un nuevo conteo reemplaza al anterior
            self.detecciones_auto[:] = [d for d in self.detecciones_auto
                                        if not (len(d) > 4 and d[4] == "contar")]
        u           = self.unidad_actual.get()
        h_img       = self.img_original.height
        w_img       = self.img_original.width
        area_imagen = area_ref if area_ref else h_img * w_img
        area_min_px = 6 if ya_filtrado else max(20, area_imagen * 0.00005)
        area_max_px = area_imagen * 0.30

        for c in contornos:
            area_px = cv2.contourArea(c)
            if area_px < area_min_px or area_px > area_max_px:
                continue

            peri_px = cv2.arcLength(c, True)
            circ    = self._calcular_circularidad(area_px, peri_px)
            if not ya_filtrado and circ < 0.12:   # permisivo para partículas no perfectamente esféricas
                continue

            # Solidez: área real / área del casco convexo
            hull      = cv2.convexHull(c)
            area_hull = cv2.contourArea(hull)
            solidez   = area_px / area_hull if area_hull > 0 else 0
            if not ya_filtrado and solidez < 0.45:
                continue

            # Excentricidad por elipse ajustada — descarta filamentos y artefactos lineales
            if not ya_filtrado and len(c) >= 5:
                try:
                    (cx_e, cy_e), (ma, mb), angle = cv2.fitEllipse(c)
                    eje_mayor = max(ma, mb)
                    eje_menor = min(ma, mb)
                    if eje_mayor > 0:
                        excentricidad = math.sqrt(
                            max(0, 1 - (eje_menor / eje_mayor) ** 2))
                        if excentricidad > 0.97:   # demasiado alargado
                            continue
                except Exception:
                    pass

            M = cv2.moments(c)
            if M["m00"] == 0:
                continue
            cX = int(M["m10"] / M["m00"])
            cY = int(M["m01"] / M["m00"])

            if contar:                                   # solo contar: marca numerada, sin tabla
                total_agregadas += 1
                self.detecciones_auto.append((cX, cY, f"C{total_agregadas}", None, "contar"))
                continue

            # Antes se simplificaba con eps ≈ 0.3 % del perímetro, lo que convertía los
            # círculos en polígonos de ~12 lados. Ahora se conserva el contorno fino.
            if ya_filtrado:
                ap = c
            else:
                ap = cv2.approxPolyDP(c, 0.2, True)
            cont_pts = [(float(p[0][0]), float(p[0][1])) for p in ap]

            area_real      = area_px  * (self.pixel_ratio ** 2)
            perimetro_real = peri_px  * self.pixel_ratio
            feret_max, feret_min = self._calcular_feret_contorno(c)
            id_medida      = len(self._historial_base) + 1
            nombre         = f"Auto_{id_medida}"

            row = (self._nuevo_id(), nombre,
                   f"{area_real:.2f}", f"{perimetro_real:.2f}",
                   f"{feret_max:.2f}", f"{feret_min:.2f}",
                   f"{circ:.2f}", u)
            self.tree.insert("", "end", values=row)
            self._historial_base.append(row)

            # CORRECCIÓN: guardar la marca en coordenadas reales (sin zoom)
            # en una lista persistente, en vez de dibujarla una sola vez
            # directo en el canvas. Así se puede reconstruir en cualquier
            # nivel de zoom desde dibujar_detecciones_auto().
            self.detecciones_auto.append((cX, cY, id_medida, cont_pts, "medir"))
            total_agregadas += 1

        if hasattr(self, "_tab_activa") and self._tab_activa in self._tabs:
            self._tabs[self._tab_activa]["detecciones_auto"] = list(self.detecciones_auto)
        self.dibujar_detecciones_auto()  # CORRECCIÓN: pintar las marcas recién guardadas
        self._sync_tabla()

        if contar:
            messagebox.showinfo("HJ - Auto Detección",
                                (f"Método: {metodo_usado}\nPartículas contadas: {total_agregadas}"
                                 if total_agregadas else
                                 f"Método: {metodo_usado}\nNo se encontraron partículas válidas.\n"
                                 "Prueba ajustar el contraste o cambia el método.")
                                + (("\n\n" + self._auto_info) if getattr(self, "_auto_info", "") else ""))
            return
        if total_agregadas > 0:
            areas  = [float(r[2]) for r in self._historial_base[-total_agregadas:]]
            circs  = [float(r[6]) for r in self._historial_base[-total_agregadas:]]
            media  = statistics.mean(areas)
            c_med  = statistics.mean(circs)
            msg    = (f"Método: {metodo_usado}\n"
                      f"Partículas detectadas: {total_agregadas}\n"
                      f"Área media: {media:.2f} {u}²\n"
                      f"Circularidad media: {c_med:.3f}")
            if len(areas) >= 2:
                desv   = statistics.stdev(areas)
                cv_pct = desv / media * 100 if media > 0 else 0
                msg   += f"\nDesv. std: {desv:.2f}  |  CV: {cv_pct:.1f}%"
            if getattr(self, "_auto_info", ""):
                msg += "\n\n" + self._auto_info
        else:
            msg = (f"Método: {metodo_usado}\n"
                   f"No se encontraron partículas válidas.\n"
                   f"Prueba ajustar el contraste o cambia el método.")
        messagebox.showinfo("HJ - Auto Detección", msg)

    # ------------------------------------------------------------------
    #  HISTORIAL DE PROYECTOS
    # ------------------------------------------------------------------
    # CORRECCIÓN: antes se guardaba junto al .py/.exe (carpeta de
    # instalación). Si el instalador copia el programa a
    # "C:\Program Files\...", Windows NO deja escribir ahí sin permisos
    # de administrador, así que el historial se perdía en silencio.
    # Ahora se guarda en %APPDATA%\NANOSYSTEM, que siempre es escribible
    # por el usuario actual, tanto corriendo el .py como el .exe instalado.
    def _carpeta_datos_usuario():
        base = os.getenv("APPDATA") or os.path.expanduser("~")
        carpeta = os.path.join(base, "NANOSYSTEM")
        try:
            os.makedirs(carpeta, exist_ok=True)
        except Exception:
            pass
        return carpeta

    _HIST_FILE = os.path.join(_carpeta_datos_usuario(), "nanosystem_historial.json")

    def _cargar_historial(self):
        try:
            with open(self._HIST_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return []

    def _guardar_historial(self, proyectos):
        try:
            with open(self._HIST_FILE, "w", encoding="utf-8") as f:
                json.dump(proyectos, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _agregar_a_historial(self, nombre, ruta_img=""):
        import datetime
        proyectos = self._cargar_historial()
        entrada = {
            "nombre": nombre,
            "ruta_imagen": ruta_img,
            "fecha": datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
        }
        proyectos = [p for p in proyectos if p.get("nombre") != nombre]
        proyectos.insert(0, entrada)
        proyectos = proyectos[:30]
        self._guardar_historial(proyectos)

    # ------------------------------------------------------------------
    #  PANTALLA DE INICIO / MENU
    # ------------------------------------------------------------------
    def mostrar_menu_inicio(self):
        BG     = "#0d0d1a"
        BAR    = "#16213e"
        PANEL  = "#0f3460"
        BTN    = "#1e4d8c"
        HOVER  = "#2563ab"
        VERDE  = "#39FF14"
        BLANCO = "#e0e0e0"

        menu = tk.Toplevel(self.root)
        menu.title("NANOSYSTEM - Inicio")
        menu.configure(bg=BG)
        menu.overrideredirect(True)
        mw, mh = 820, 560
        sw, sh = menu.winfo_screenwidth(), menu.winfo_screenheight()
        menu.geometry(f"{mw}x{mh}+{(sw-mw)//2}+{(sh-mh)//2}")
        menu.lift()
        menu.focus_force()
        # CORRECCIÓN: se quitó "-topmost" — mantenía esta pantalla SIEMPRE
        # por encima de cualquier otra ventana (mensajes, diálogos, etc.),
        # que quedaban ocultos detrás sin que el usuario los pudiera ver.
        # menu.lift() + focus_force() ya la dejan al frente al abrir,
        # sin bloquear que ventanas posteriores se muestren por encima.

        # Barra superior
        bar = tk.Frame(menu, bg=BAR, height=48)
        bar.pack(fill="x")
        bar.pack_propagate(False)
        tk.Label(bar, text="  ◈  NANOSYSTEM", font=("Times", 15, "italic bold"),
                 fg=VERDE, bg=BAR).pack(side="left", padx=12, pady=10)
        tk.Label(bar, text="HJ Precision · UP Tapachula",
                 font=("Arial", 9), fg="#888", bg=BAR).pack(side="left")

        def _cerrar_app():
            try:
                menu.destroy()
            except Exception:
                pass
            self.root.destroy()

        btn_cerrar = tk.Label(bar, text="✕", font=("Arial", 13, "bold"),
                              fg="#888", bg=BAR, cursor="hand2")
        btn_cerrar.pack(side="right", padx=(0, 16), pady=10)
        btn_cerrar.bind("<Button-1>", lambda e: _cerrar_app())
        btn_cerrar.bind("<Enter>", lambda e: btn_cerrar.configure(fg="#ff4d4d"))
        btn_cerrar.bind("<Leave>", lambda e: btn_cerrar.configure(fg="#888"))

        def _start_drag(e): menu._dx, menu._dy = e.x, e.y
        def _drag(e): menu.geometry(f"+{menu.winfo_x()+e.x-menu._dx}+{menu.winfo_y()+e.y-menu._dy}")
        bar.bind("<ButtonPress-1>", _start_drag)
        bar.bind("<B1-Motion>", _drag)

        # Cuerpo
        body = tk.Frame(menu, bg=BG)
        body.pack(fill="both", expand=True, padx=20, pady=16)

        # Columna izquierda
        left = tk.Frame(body, bg=BG)
        left.pack(side="left", fill="y", padx=(0, 20))

        tk.Label(left, text="Inicio rápido", font=("Arial", 11, "bold"),
                 fg=VERDE, bg=BG).pack(anchor="w", pady=(0, 14))
        tk.Label(left, text="Nombre del proyecto:", font=("Arial", 9),
                 fg=BLANCO, bg=BG).pack(anchor="w")

        var_nombre = tk.StringVar()
        ent = tk.Entry(left, textvariable=var_nombre, font=("Arial", 11),
                       bg=PANEL, fg="white", insertbackground=VERDE,
                       relief="flat", bd=0, width=28)
        ent.pack(fill="x", ipady=7, pady=(3, 14))
        ent.focus()

        def _btn(parent, texto, cmd, color=BTN, hv=HOVER):
            b = tk.Button(parent, text=texto, command=cmd,
                          bg=color, fg="white", font=("Arial", 10, "bold"),
                          activebackground=hv, activeforeground="white",
                          relief="flat", bd=0, cursor="hand2")
            b.pack(fill="x", ipady=9, pady=4)
            b.bind("<Enter>", lambda e: b.configure(bg=hv))
            b.bind("<Leave>", lambda e: b.configure(bg=color))
            return b

        def _abrir_workspace(nombre, ruta_img=""):
            if not nombre.strip():
                nombre = "Proyecto sin nombre"
            self._agregar_a_historial(nombre.strip(), ruta_img)
            self.nombre_muestra_actual.set(nombre.strip())
            menu.destroy()
            self.root.deiconify()
            if ruta_img and os.path.isfile(ruta_img):
                self.root.after(200, lambda: self._abrir_imagen_ruta(ruta_img))

        def _nombre_disponible(base):
            existentes = {p.get("nombre", "") for p in self._cargar_historial()}
            if base not in existentes:
                return base
            i = 2
            while f"{base} ({i})" in existentes:
                i += 1
            return f"{base} ({i})"

        def _nuevo_proyecto():
            nombre = _nombre_disponible("Nuevo proyecto")
            self._agregar_a_historial(nombre)
            var_nombre.set("")
            _refrescar_lista()

        def _guardar_proyecto():
            nombre = var_nombre.get().strip()
            if not nombre:
                messagebox.showwarning("HJ", "Escribe un nombre de proyecto antes de guardar.")
                return
            self._agregar_a_historial(nombre)
            var_nombre.set("")
            _refrescar_lista()

        _btn(left, "➕  Nuevo Proyecto", _nuevo_proyecto, "#166534", "#15803d")

        btn_guardar = tk.Button(left, text="💾  Guardar", command=_guardar_proyecto,
                                bg="#b45309", fg="white", font=("Arial", 12, "bold"),
                                activebackground="#d97706", activeforeground="white",
                                relief="flat", bd=0, cursor="hand2")
        btn_guardar.pack(fill="x", ipady=14, pady=(4, 4))
        btn_guardar.bind("<Enter>", lambda e: btn_guardar.configure(bg="#d97706"))
        btn_guardar.bind("<Leave>", lambda e: btn_guardar.configure(bg="#b45309"))

        tk.Frame(left, bg="#2a2a4a", height=1).pack(fill="x", pady=12)

        # Columna derecha - historial
        right = tk.Frame(body, bg=BAR, bd=0)
        right.pack(side="left", fill="both", expand=True)

        tk.Label(right, text="  Historial de proyectos", font=("Arial", 11, "bold"),
                 fg=VERDE, bg=BAR).pack(anchor="w", padx=10, pady=(10, 6))

        list_frame = tk.Frame(right, bg=BAR)
        list_frame.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        scrollbar = tk.Scrollbar(list_frame, troughcolor=BG, bg=PANEL)
        scrollbar.pack(side="right", fill="y")

        lb = tk.Listbox(list_frame, bg="#111128", fg=BLANCO,
                        selectbackground=BTN, selectforeground="white",
                        font=("Arial", 10), relief="flat", bd=0,
                        yscrollcommand=scrollbar.set,
                        activestyle="none", cursor="hand2")
        lb.pack(fill="both", expand=True)
        scrollbar.config(command=lb.yview)

        proyectos = self._cargar_historial()

        def _refrescar_lista():
            nonlocal proyectos
            proyectos = self._cargar_historial()
            lb.config(state="normal")
            lb.delete(0, "end")
            if proyectos:
                for p in proyectos:
                    fecha = p.get("fecha", "")
                    nombre = p.get("nombre", "Sin nombre")
                    lb.insert("end", f"  {nombre}   —   {fecha}")
            else:
                lb.insert("end", "  Sin proyectos recientes")
                lb.config(state="disabled")

        _refrescar_lista()

        def _abrir_desde_historial(event=None):
            sel = lb.curselection()
            if not sel or not proyectos:
                return
            p = proyectos[sel[0]]
            _abrir_workspace(p.get("nombre", ""), p.get("ruta_imagen", ""))

        lb.bind("<Double-Button-1>", _abrir_desde_historial)

        # ── Menu contextual (clic derecho): cambiar nombre / eliminar ──────
        menu_ctx = tk.Menu(lb, tearoff=0, bg=PANEL, fg="white",
                           activebackground=HOVER, activeforeground="white")

        def _cambiar_nombre_seleccionado():
            sel = lb.curselection()
            if not sel or not proyectos:
                return
            p = proyectos[sel[0]]
            nuevo = simpledialog.askstring(
                "Cambiar nombre", "Nuevo nombre del proyecto:",
                initialvalue=p.get("nombre", ""), parent=menu)
            if nuevo and nuevo.strip():
                todos = self._cargar_historial()
                todos[sel[0]]["nombre"] = nuevo.strip()
                self._guardar_historial(todos)
                _refrescar_lista()

        def _eliminar_seleccionado():
            sel = lb.curselection()
            if not sel or not proyectos:
                return
            p = proyectos[sel[0]]
            if messagebox.askyesno(
                    "HJ", f"¿Eliminar el proyecto '{p.get('nombre','')}' del historial?"):
                todos = self._cargar_historial()
                del todos[sel[0]]
                self._guardar_historial(todos)
                _refrescar_lista()

        menu_ctx.add_command(label="✏️  Cambiar nombre", command=_cambiar_nombre_seleccionado)
        menu_ctx.add_command(label="🗑️  Eliminar", command=_eliminar_seleccionado)

        def _mostrar_menu_ctx(event):
            idx = lb.nearest(event.y)
            if idx >= 0 and proyectos:
                lb.selection_clear(0, "end")
                lb.selection_set(idx)
                lb.activate(idx)
                menu_ctx.tk_popup(event.x_root, event.y_root)

        lb.bind("<Button-3>", _mostrar_menu_ctx)

        tk.Label(right, text="  Doble clic para abrir proyecto",
                 font=("Arial", 8), fg="#555", bg=BAR).pack(anchor="w", padx=10, pady=(0, 4))

        tk.Button(right, text="▶  Abrir seleccionado",
                  command=_abrir_desde_historial,
                  bg=BTN, fg="white", font=("Arial", 9, "bold"),
                  activebackground=HOVER, activeforeground="white",
                  relief="flat", bd=0, cursor="hand2").pack(
                      fill="x", padx=6, ipady=7, pady=(0, 6))

        # Pie
        foot = tk.Frame(menu, bg="#0a0a14", height=36)
        foot.pack(fill="x", side="bottom")
        foot.pack_propagate(False)
        tk.Label(foot, text="NANOSYSTEM v2.0.0-HJ  ·  HJ Precision  ·  UP Tapachula",
                 font=("Arial", 8), fg="#444", bg="#0a0a14").pack(pady=10)


    # ─────────────────────────────────────────────
    #  ESCALA
    # ─────────────────────────────────────────────
    def set_scale(self):
        puntos_ref = list(self.points)
        trazo_ref = None
        if len(puntos_ref) < 2:
            # la línea pudo guardarse sola (2 s sin nuevos puntos): se usa la última línea guardada
            for t in reversed(self.trazos_guardados):
                if t.get("tipo") == "puntos" and len(t["puntos"]) >= 2:
                    trazo_ref, puntos_ref = t, list(t["puntos"])
                    break
        if len(puntos_ref) < 2:
            messagebox.showwarning("HJ", "Dibuja una línea de 2 puntos en la escala.")
            return
        try:
            d_px = math.dist(puntos_ref[0], puntos_ref[1])
            valor_real = float(self.ent_dist_real.get().replace(",", "."))
            if valor_real <= 0 or d_px <= 0:
                messagebox.showwarning("HJ", "Escribe la distancia real (mayor que 0) en la casilla "
                                             "y vuelve a aplicar la escala.")
                return
            self.pixel_ratio = valor_real / d_px
            self._vaciar_puntos()
            if trazo_ref is not None:       # la línea de calibración no es una medición
                self.trazos_guardados[:] = [t for t in self.trazos_guardados if t is not trazo_ref]
            self._sync_tabla()
            self.update_view()
            self._distancia_real_a_cero()
            messagebox.showinfo("HJ", f"Escala: 1px = {self.pixel_ratio:.4f} {self.unidad_actual.get()}")
        except Exception as e:
            print(f"[set_scale] {e}")
            messagebox.showerror("Error - Escala", str(e))

    # ─────────────────────────────────────────────
    #  ZOOM
    # ─────────────────────────────────────────────
    def change_zoom(self, factor, event=None):
        if not self.img_original:
            return
        mx = self.canvas.canvasx(event.x if event else self.canvas.winfo_width() / 2)
        my = self.canvas.canvasy(event.y if event else self.canvas.winfo_height() / 2)
        old_z = self.zoom_level
        self.zoom_level *= factor
        _ref = self._ref_zoom()
        if _ref and abs(self.zoom_level / _ref - 1.0) < 0.03:   # calibración: se ajusta exactamente a 100 %
            self.zoom_level = _ref
        _tid = getattr(self, "_tab_activa", None)
        if _tid in getattr(self, "_tabs", {}):
            self._tabs[_tid]["zoom_auto"] = False   # el usuario hizo zoom manual: ya no se reajusta solo
        self.zoom_porcentaje.set(self._pct_zoom())
        self.update_view(fast=True)
        if self._zoom_timer:
            self.root.after_cancel(self._zoom_timer)
        self._zoom_timer = self.root.after(200, lambda: self.update_view(fast=False))
        ratio = self.zoom_level / old_z
        ex = event.x if event else self.canvas.winfo_width() / 2
        ey = event.y if event else self.canvas.winfo_height() / 2
        try:
            # La región de desplazamiento puede tener márgenes (imagen centrada), por eso
            # se calcula la fracción respecto a la región REAL y no al tamaño de la imagen.
            x0, y0, x1, y1 = [float(v) for v in str(self.canvas.cget("scrollregion")).split()]
            cw_c, ch_c = self.canvas.winfo_width(), self.canvas.winfo_height()
            if (x1 - x0) > cw_c + 1:
                self.canvas.xview_moveto(((mx * ratio - ex) - x0) / (x1 - x0))
            else:
                self.canvas.xview_moveto(0)    # la imagen cabe: se queda centrada
            if (y1 - y0) > ch_c + 1:
                self.canvas.yview_moveto(((my * ratio - ey) - y0) / (y1 - y0))
            else:
                self.canvas.yview_moveto(0)
        except Exception as e:
            print(f"[change_zoom] {e}")

    def on_universal_wheel(self, event):
        if self.img_original:
            f = 1.1 if (event.num == 4 or event.delta > 0) else 1 / 1.1
            self.change_zoom(f, event)

    # ─────────────────────────────────────────────
    #  UPDATE VIEW
    # ─────────────────────────────────────────────
    def _obtener_fondo_hj(self):
        """SOLUCIÓN: busca un archivo llamado 'HJ' (HJ.png / HJ.jpg / HJ.jpeg)
        en la misma carpeta del programa y lo usa como imagen de fondo del
        lienzo mientras no haya ninguna imagen de microscopía cargada.
        Para activarlo, solo coloca tu foto en la carpeta de NANOSYSTEM con
        alguno de esos nombres. Se cachea para no releer el disco en cada
        refresco."""
        if hasattr(self, "_fondo_hj_pil"):
            return self._fondo_hj_pil
        base_dir = os.path.dirname(os.path.abspath(_sys.argv[0]))
        self._fondo_hj_pil = None
        for nombre in ("HJ.png", "HJ.jpg", "HJ.jpeg", "hj.png", "hj.jpg", "hj.jpeg"):
            ruta = os.path.join(base_dir, nombre)
            if os.path.isfile(ruta):
                try:
                    self._fondo_hj_pil = Image.open(ruta).convert("RGB")
                except Exception as e:
                    print(f"[fondo HJ] no se pudo abrir {ruta}: {e}")
                break
        return self._fondo_hj_pil

    def _aplicar_fondo_canvas(self, pil_img):
        """El fondo que rodea la imagen/logo toma el color negro del propio fondo
        de la imagen (muestreado en sus esquinas). Si la imagen es clara, usa negro."""
        try:
            if not getattr(self, "tema_oscuro", True) or pil_img is None:
                return
            mini = pil_img.convert("RGB").resize((32, 32), Image.Resampling.BILINEAR)
            esq = [mini.getpixel(p) for p in ((0, 0), (31, 0), (0, 31), (31, 31))]
            r = sum(c[0] for c in esq) // 4
            g = sum(c[1] for c in esq) // 4
            b = sum(c[2] for c in esq) // 4
            lum = 0.299 * r + 0.587 * g + 0.114 * b
            color = f"#{r:02x}{g:02x}{b:02x}" if lum <= 70 else "#000000"
            if getattr(self, "_fondo_canvas_actual", None) == color:
                return
            self._fondo_canvas_actual = color
            self.canvas.configure(bg=color)
            tid = getattr(self, "_tab_activa", None)
            if tid in getattr(self, "_tabs", {}):
                self._tabs[tid]["frame"].configure(bg=color)
        except Exception as e:
            print(f"[_aplicar_fondo_canvas] {e}")

    def _dibujar_fondo_hj(self):
        """Dibuja el fondo 'HJ' ajustado (contain, sin deformar) en el
        lienzo vacío, y un texto discreto 'NanosystemHJ' debajo."""
        fondo = self._obtener_fondo_hj()
        cw = max(1, self.canvas.winfo_width())
        ch = max(1, self.canvas.winfo_height())
        self.canvas.delete("all")
        _key_hj = ("hj", cw, ch)
        if _key_hj != getattr(self, "_pan_key", None):
            self.canvas.config(scrollregion=(0, 0, cw, ch))
            self.canvas.xview_moveto(0)
            self.canvas.yview_moveto(0)
            self._pan_key = _key_hj
        if fondo is not None:
            self._aplicar_fondo_canvas(fondo)
            escala = min(cw / fondo.width, ch / fondo.height)
            nw, nh = max(1, int(fondo.width * escala)), max(1, int(fondo.height * escala))
            self._fondo_hj_tk = ImageTk.PhotoImage(fondo.resize((nw, nh), Image.Resampling.LANCZOS))
            self.canvas.create_image(cw // 2, ch // 2, image=self._fondo_hj_tk, anchor="center")
        # PARCHE: se quitó el texto "NanosystemHJ" que aparecía bajo el fondo

    def update_view(self, fast=True):
        if not self.img_original:
            self._dibujar_fondo_hj()
            return
        base = self.img_filtrada if self.img_filtrada else self.img_original
        self._aplicar_fondo_canvas(base)
        self.zoom_porcentaje.set(self._pct_zoom())   # la etiqueta siempre refleja el zoom real
        self._sync_slider_zoom()
        w, h = int(base.width * self.zoom_level), int(base.height * self.zoom_level)
        res = Image.Resampling.BILINEAR if fast else Image.Resampling.LANCZOS
        self.tk_img = ImageTk.PhotoImage(base.resize((w, h), res))
        cw_c, ch_c = self.canvas.winfo_width(), self.canvas.winfo_height()
        mx_c = max(0, (cw_c - w) // 2) if cw_c > 50 else 0
        my_c = max(0, (ch_c - h) // 2) if ch_c > 50 else 0
        self.canvas.config(scrollregion=(-mx_c, -my_c, w + mx_c, h + my_c))
        _key_pan = (w, h, cw_c, ch_c)
        if (mx_c or my_c) and _key_pan != getattr(self, "_pan_key", None):
            self.canvas.xview_moveto(0)
            self.canvas.yview_moveto(0)
        self._pan_key = _key_pan
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, anchor="nw", image=self.tk_img)
        self.dibujar_dibujos_canvas()    # capa de dibujos (debajo de mediciones y textos)
        self.draw_trace()
        self.dibujar_detecciones_auto()  # CORRECCIÓN: repintar marcas de auto-detección al hacer zoom/redibujar
        self._dibujar_roi_auto()         # cuadro de análisis de la auto detección
        self.redibujar_textos_canvas()
        self.dibujar_formas_canvas()
        self.dibujar_trazos_canvas()
        self._dibujar_ids_figuras()      # ID en letras pegado a cada trazo
        if self.mostrar_grid.get():
            self._dibujar_grid()
        if self.mostrar_barra_escala.get():
            self._dibujar_barra_escala()

    # ─────────────────────────────────────────────
    #  GRID
    # ─────────────────────────────────────────────
    def _dibujar_grid(self):
        cw = self.canvas.winfo_width()
        ch = self.canvas.winfo_height()
        paso = 50
        for x in range(0, cw, paso):
            self.canvas.create_line(x, 0, x, ch, fill="#444444", dash=(2, 4), tags="grid")
        for y in range(0, ch, paso):
            self.canvas.create_line(0, y, cw, y, fill="#444444", dash=(2, 4), tags="grid")

    # ─────────────────────────────────────────────
    #  BARRA DE ESCALA
    # ─────────────────────────────────────────────
    def _dibujar_barra_escala(self):
        if self.pixel_ratio == 1.0:
            return
        cw = self.canvas.winfo_width()
        ch = self.canvas.winfo_height()
        barra_real = 100
        barra_px = (barra_real / self.pixel_ratio) * self.zoom_level
        if barra_px > cw * 0.4:
            barra_real = 50
            barra_px = (barra_real / self.pixel_ratio) * self.zoom_level
        x0, y0 = 20, ch - 35
        x1 = x0 + barra_px
        self.canvas.create_rectangle(x0 - 2, y0 - 8, x1 + 2, y0 + 8,
                                      fill="white", outline="white", tags="escala_barra")
        self.canvas.create_rectangle(x0, y0 - 6, x1, y0 + 6,
                                      fill="#39FF14", outline="black", tags="escala_barra")
        self.canvas.create_text((x0 + x1) / 2, y0,
                                 text=f"{barra_real} {self.unidad_actual.get()}",
                                 fill="black", font=("Arial", 8, "bold"), tags="escala_barra")

    # ─────────────────────────────────────────────
    #  DRAW TRACE
    # ─────────────────────────────────────────────
    def draw_trace(self):
        self.canvas.delete("trace")
        self._dib_dibujar_preview()          # vista previa de la herramienta de Dibujo
        if not self.points:
            return
        pts = [(p[0] * self.zoom_level, p[1] * self.zoom_level) for p in self.points]
        m = self.modo.get()
        u = self.unidad_actual.get()
        F_MED = ("Arial", 10, "bold")
        if m == "rect" and len(pts) >= 2:
            self.canvas.create_rectangle(pts[0][0], pts[0][1], pts[-1][0], pts[-1][1],
                                          outline="#00ff00", width=2, tags="trace")
            w_r = abs(self.points[-1][0] - self.points[0][0]) * self.pixel_ratio
            h_r = abs(self.points[-1][1] - self.points[0][1]) * self.pixel_ratio
            area_r = w_r * h_r
            self.canvas.create_text(
                pts[-1][0] + 10, pts[-1][1],
                text=f"{w_r:.2f} × {h_r:.2f} {u}\nÁrea: {area_r:.2f} {u}²",
                fill="#39FF14", font=F_MED, anchor="w", tags="trace")
        elif m == "circ" and len(pts) >= 2:
            r = math.dist(pts[0], pts[-1])
            self.canvas.create_oval(pts[0][0] - r, pts[0][1] - r,
                                     pts[0][0] + r, pts[0][1] + r,
                                     outline="#00ff00", width=2, tags="trace")
            r_r = math.dist(self.points[0], self.points[-1]) * self.pixel_ratio
            area_r = math.pi * (r_r ** 2)
            self.canvas.create_text(
                pts[0][0] + r + 10, pts[0][1],
                text=f"R: {r_r:.2f} {u}  Diám: {r_r * 2:.2f} {u}\nÁrea: {area_r:.2f} {u}²",
                fill="#39FF14", font=F_MED, anchor="w", tags="trace")
        elif m == "ang" and len(pts) >= 2:
            self.canvas.create_line(pts[:3], fill="#00ff00", width=2, tags="trace")
            if len(self.points) >= 3:
                p1, p2, p3 = self.points[0], self.points[1], self.points[2]
                a = math.atan2(p1[1] - p2[1], p1[0] - p2[0])
                b = math.atan2(p3[1] - p2[1], p3[0] - p2[0])
                deg = abs(math.degrees(a - b))
                if deg > 180:
                    deg = 360 - deg
                self.canvas.create_text(
                    pts[1][0] + 12, pts[1][1] - 12,
                    text=f"Ángulo: {deg:.2f}°",
                    fill="#39FF14", font=F_MED, anchor="w", tags="trace")
        elif m == "distancia":
            for p in pts:
                self.canvas.create_oval(p[0] - 3, p[1] - 3, p[0] + 3, p[1] + 3,
                                         fill="#39FF14", outline="white", tags="trace")
            if len(pts) >= 2:
                self.canvas.create_line(pts[0], pts[1], fill="#39FF14", width=2, tags="trace")
                if len(pts) == 3:
                    p1, p2, p3 = self.points
                    dx, dy = p2[0] - p1[0], p2[1] - p1[1]
                    mag = math.sqrt(dx ** 2 + dy ** 2)
                    if mag != 0:
                        nx, ny = -dy / mag, dx / mag
                        dist_px = (p3[0] - p1[0]) * nx + (p3[1] - p1[1]) * ny
                        p4 = (p1[0] + nx * dist_px, p1[1] + ny * dist_px)
                        p5 = (p2[0] + nx * dist_px, p2[1] + ny * dist_px)
                        self.canvas.create_line(
                            p4[0] * self.zoom_level, p4[1] * self.zoom_level,
                            p5[0] * self.zoom_level, p5[1] * self.zoom_level,
                            fill="#39FF14", width=2, tags="trace")
                        mid1 = ((p1[0] + p2[0]) / 2 * self.zoom_level,
                                (p1[1] + p2[1]) / 2 * self.zoom_level)
                        mid2 = ((p4[0] + p5[0]) / 2 * self.zoom_level,
                                (p4[1] + p5[1]) / 2 * self.zoom_level)
                        self.canvas.create_line(mid1, mid2, fill="yellow", width=1,
                                                 dash=(4, 2), tags="trace")
                        dist_real = abs(dist_px) * self.pixel_ratio
                        self.canvas.create_text(
                            mid2[0] + 10, mid2[1],
                            text=f"{dist_real:.2f} {u}",
                            fill="#39FF14", font=F_MED,
                            anchor="w", tags="trace")
        else:
            if len(pts) >= 2:
                self.canvas.create_line(pts, fill="#00ff00", width=2, tags="trace")
                p_r = sum(math.dist(self.points[i], self.points[i + 1])
                          for i in range(len(self.points) - 1)) * self.pixel_ratio
                self.canvas.create_text(
                    pts[-1][0] + 10, pts[-1][1],
                    text=f"Long: {p_r:.2f} {u}",
                    fill="#39FF14", font=F_MED, anchor="w", tags="trace")
        for p in pts:
            self.canvas.create_oval(p[0] - 2, p[1] - 2, p[0] + 2, p[1] + 2,
                                     fill="red", outline="white", tags="trace")

    # ─────────────────────────────────────────────
    #  MARCAS DE AUTO-DETECCIÓN
    # ─────────────────────────────────────────────
    def dibujar_detecciones_auto(self):
        """Redibuja los círculos con el ID (letras) de la auto detección, con el zoom actual.
        self.detecciones_auto guarda coordenadas reales (sin escalar). La fila elegida
        en la tabla se resalta en amarillo."""
        self._asegurar_ids()
        base = getattr(self, "_historial_base", None) or []
        sel = getattr(self, "_auto_sel_idx", None)
        for det in self.detecciones_auto:
            cX, cY, id_medida = det[0], det[1], det[2]
            cont = det[3] if len(det) > 3 else None
            es_conteo = len(det) > 4 and det[4] == "contar"
            vx, vy = cX * self.zoom_level, cY * self.zoom_level
            k = id_medida - 1 if isinstance(id_medida, int) else -1
            texto = str(base[k][0]) if 0 <= k < len(base) else str(id_medida)
            radio = 7 + 4 * max(0, len(texto) - 1)
            resaltada = (k == sel)
            if cont and len(cont) >= 3:                  # contorno de lo medido (como un trazo)
                z = self.zoom_level
                # +0.5: los contornos están en coordenadas de centro de píxel y el lienzo
                # pinta el píxel i entre i*z y (i+1)*z; sin esto el trazo se corre medio píxel.
                pts = [c for p in cont for c in ((p[0] + 0.5) * z, (p[1] + 0.5) * z)]
                pts += [(cont[0][0] + 0.5) * z, (cont[0][1] + 0.5) * z]
                self.canvas.create_line(*pts, fill="#FFD700" if resaltada else "#39FF14",
                                         width=3 if resaltada else 2, tags="trace")
            self.canvas.create_oval(vx - radio, vy - radio, vx + radio, vy + radio,
                                     fill="#FFD700" if resaltada else ("#00E5FF" if es_conteo else "#39FF14"),
                                     outline="#ef4444" if resaltada else "black",
                                     width=3 if resaltada else 1, tags="trace")
            for dx, dy in ((-1, -1), (-1, 1), (1, -1), (1, 1),
                           (-1, 0), (1, 0), (0, -1), (0, 1)):
                self.canvas.create_text(vx + dx, vy + dy, text=texto,
                                         fill="white", font=("Arial", 8, "bold"), tags="trace")
            self.canvas.create_text(vx, vy, text=texto,
                                     fill="black", font=("Arial", 8, "bold"), tags="trace")

    # ─────────────────────────────────────────────
    #  AYUDA FLOTANTE
    # ─────────────────────────────────────────────
    def _tip_contenido(self, key):
        info = _TIPS_UI.get(key)
        if not info:
            return None
        es = self.idioma == "ES"
        desc = info[0] if es else info[1]
        atajo = None
        if len(info) > 2 and info[2]:
            atajo = info[2] if (es or len(info) < 4) else info[3]
        return (desc, atajo)

    def _tip(self, widget, key):
        """Muestra la ayuda al dejar el mouse sobre el widget."""
        if key not in _TIPS_UI:
            return
        fn = lambda k=key: self._tip_contenido(k)
        widget.bind("<Enter>", lambda e: self._tipper.programar(fn), add="+")
        widget.bind("<Leave>", lambda e: self._tipper.ocultar(), add="+")
        widget.bind("<ButtonPress>", lambda e: self._tipper.ocultar(), add="+")

    def _tip_menu(self, menu, mapa):
        """Ayuda para las entradas de un menú desplegable (mapa: índice -> clave)."""
        def al_seleccionar(e=None):
            self._tipper.ocultar()
            try:
                idx = menu.index("active")
            except Exception:
                idx = None
            if idx is None or idx not in mapa:
                return
            try:
                if menu.type(idx) == "cascade":
                    return
            except Exception:
                pass
            key = mapa[idx]
            try:
                ancho = menu.winfo_width()
                if ancho > 20:
                    x = menu.winfo_rootx() + ancho + 6
                    y = menu.winfo_rooty() + menu.yposition(idx)
                else:
                    raise ValueError
            except Exception:
                x = self.root.winfo_pointerx() + 60
                y = self.root.winfo_pointery() + 4
            self._tipper.programar(lambda k=key: self._tip_contenido(k), x, y, retraso=0)
        menu.bind("<<MenuSelect>>", al_seleccionar, add="+")
        menu.bind("<Unmap>", lambda e: self._tipper.ocultar(), add="+")

    def _instalar_tooltips(self):
        if not hasattr(self, "_tipper"):
            self._tipper = _Tip(self.root)
        menus = {}
        for e in self._i18n_botones:
            try:
                if e[0] in ("btn", "menubtn", "chk"):
                    self._tip(e[1], e[2])
                elif e[0] == "menuitem":
                    menus.setdefault(e[1], {})[e[2]] = e[3]
            except Exception as ex:
                print(f"[tooltip] {ex}")
        for w, k in getattr(self, "_tip_manual", []):
            self._tip(w, k)
        self._tip(self.btn_deshacer, "deshacer_btn")
        self._tip(self.btn_rehacer, "rehacer_btn")
        self._tip(self._zoom_lbl, "zoom_lbl")
        for m, mapa in menus.items():
            self._tip_menu(m, mapa)

    def _atajo_deshacer(self, event=None):
        """Ctrl+Z: deshace el último paso; si no hay historial, quita el último punto."""
        data = self._tabs.get(getattr(self, "_tab_activa", None), {})
        if data.get("points_undo"):
            self.deshacer_historial()
        else:
            self.undo_last_point()

    # ─────────────────────────────────────────────
    #  SETUP UI
    # ─────────────────────────────────────────────
    def setup_ui(self):
        # ── Colores base del tema oscuro ──────────────────────────────
        C_BG        = "#1a1a2e"   # fondo principal profundo
        C_BAR       = "#16213e"   # barra superior
        C_PANEL     = "#0f3460"   # panel lateral
        C_BTN       = "#1e4d8c"   # botones normales
        C_BTN_HVR   = "#2563ab"   # hover botones
        C_BTN_TXT   = "#e0e0e0"   # texto botones
        C_ACCENT    = "#39FF14"   # verde neón (acento)
        C_IA        = "#7c3aed"   # violeta IA
        C_DANGER    = "#dc2626"   # rojo peligro
        C_SUCCESS   = "#166534"   # verde oscuro auto-detección
        C_CANVAS    = "#0d0d1a"   # fondo canvas

        # Guardar colores para aplicar_colores_tema
        self._c = {"bg": C_BG, "bar": C_BAR, "panel": C_PANEL, "canvas": C_CANVAS}

        t = self.textos[self.idioma]
        self._i18n_botones = []  # SOLUCIÓN: registro de widgets a re-traducir
        self._tip_manual = []    # botones sin clave de idioma que también llevan ayuda flotante

        # ── TOOLBAR (barra superior) ───────────────────────────────────
        self.toolbar = ctk.CTkFrame(self.root, height=56, fg_color=C_BAR,
                                    corner_radius=0)
        self.toolbar.pack(side="top", fill="x")
        self.toolbar.pack_propagate(False)

        # helper: botón estándar de toolbar
        def _tbtn(parent, text, cmd, fg=C_BTN, txt=C_BTN_TXT,
                  w=None, side="left", px=4, key=None):
            kw = dict(text=text, command=cmd, fg_color=fg,
                      text_color=txt, hover_color=C_BTN_HVR,
                      font=ctk.CTkFont("Arial", 12, "bold"),
                      corner_radius=8, height=34, cursor="hand2")
            if w:
                kw["width"] = w
            b = ctk.CTkButton(parent, **kw)
            b.pack(side=side, padx=px, pady=10)
            if key:
                self._i18n_botones.append(("btn", b, key))
            return b

        # helper: menú desplegable usando tk.Menubutton (CTk no tiene Menubutton)
        def _tmenu(parent, text, items, side="left", px=4,
                   fg=C_BTN, txt=C_BTN_TXT, key=None, item_keys=None):
            """items: lista de (label, cmd) o None para separador.
            item_keys: lista paralela de claves de self.textos (o None) para
            poder re-traducir cada entrada del menú al cambiar de idioma."""
            mb = tk.Menubutton(parent, text=text,
                               bg=fg, fg=txt,
                               font=("Arial", 12, "bold"),
                               relief="flat", borderwidth=0,
                               padx=12, pady=7, cursor="hand2",
                               activebackground=C_BTN_HVR,
                               activeforeground=txt,
                               highlightthickness=0)
            menu = tk.Menu(mb, tearoff=0,
                           bg="#1e293b", fg="#e0e0e0",
                           activebackground=C_BTN_HVR,
                           activeforeground="white",
                           font=("Arial", 11),
                           relief="flat", bd=0)
            mb.config(menu=menu)
            idx_visible = 0
            for i, item in enumerate(items):
                if item is None:
                    menu.add_separator()
                    idx_visible += 1
                else:
                    lbl, cmd = item
                    menu.add_command(label=lbl, command=cmd)
                    k = item_keys[i] if item_keys and i < len(item_keys) else None
                    if k:
                        self._i18n_botones.append(("menuitem", menu, idx_visible, k))
                    idx_visible += 1
            mb.pack(side=side, padx=px, pady=10)
            if key:
                self._i18n_botones.append(("menubtn", mb, key))
            return mb

        # ── Botones izquierda ──────────────────────────────────────────
        # "Abrir Imagen" ahora es un menú: abrir imagen + submenú Exportación
        _mb_abrir = _tmenu(self.toolbar, t["archivo"], [
            (t["abrir"], self.load_image),
        ], px=8, key="archivo", item_keys=["abrir"])
        _menu_abrir = _mb_abrir.nametowidget(_mb_abrir.cget("menu"))
        _menu_abrir.add_separator()
        _menu_abrir.add_command(label=t["guardar_proyecto"], command=self.guardar_proyecto)
        self._i18n_botones.append(("menuitem", _menu_abrir, _menu_abrir.index("end"), "guardar_proyecto"))
        _menu_abrir.add_command(label=t["cargar_proyecto"], command=self.cargar_proyecto)
        self._i18n_botones.append(("menuitem", _menu_abrir, _menu_abrir.index("end"), "cargar_proyecto"))
        _menu_abrir.add_command(label="🔗 Asociar archivos .nano a NANOSYSTEM", command=self._asociar_nano_windows)
        _menu_abrir.add_separator()
        _sub_exp = tk.Menu(_menu_abrir, tearoff=0,
                           bg="#1e293b", fg="#e0e0e0",
                           activebackground=C_BTN_HVR, activeforeground="white",
                           font=("Arial", 11), relief="flat", bd=0)
        _menu_abrir.add_cascade(label=t["exportacion_menu"], menu=_sub_exp)
        self._i18n_botones.append(("menuitem", _menu_abrir, _menu_abrir.index("end"), "exportacion_menu"))
        _items_exp = [
            (t["exportar_imagen"], self.abrir_camara, "exportar_imagen"),
            None,
            (t["exportar_json"],  self.exportar_json_reproducibilidad, "exportar_json"),
            (t["exportar_excel"], self.exportar_excel, "exportar_excel"),
            (t["exportar_pdf"],   self.exportar_pdf_reporte, "exportar_pdf"),
            None,
            (t["exportar_csv_menu"], self.export_to_csv, "exportar_csv_menu"),
        ]
        for _i, _it in enumerate(_items_exp):
            if _it is None:
                _sub_exp.add_separator()
            else:
                _sub_exp.add_command(label=_it[0], command=_it[1])
                self._i18n_botones.append(("menuitem", _sub_exp, _i, _it[2]))


        # ── Menú ANÁLISIS: Herramientas / Imagen / Lupa / Calibración / Distribución ──
        def _mk_menu(parent):
            return tk.Menu(parent, tearoff=0, bg="#1e293b", fg="#e0e0e0",
                           activebackground=C_BTN_HVR, activeforeground="white",
                           font=("Arial", 11), relief="flat", bd=0)

        def _add_cmd(menu, key, cmd):
            menu.add_command(label=t[key], command=cmd)
            self._i18n_botones.append(("menuitem", menu, menu.index("end"), key))

        def _add_sub(menu, key):
            sub = _mk_menu(menu)
            menu.add_cascade(label=t[key], menu=sub)
            self._i18n_botones.append(("menuitem", menu, menu.index("end"), key))
            return sub

        _mb_an = _tmenu(self.toolbar, t["analisis"], [], px=6, key="analisis")
        _m_an = _mb_an.nametowidget(_mb_an.cget("menu"))

        # ── Biblioteca (SEM / TEM / Óptico), al lado de Análisis ──
        _mb_bib = tk.Menubutton(self.toolbar, text=t["biblioteca"], bg=C_BTN, fg=C_BTN_TXT,
                                font=("Arial", 12, "bold"), relief="flat", borderwidth=0, padx=12, pady=7,
                                cursor="hand2", activebackground=C_BTN_HVR, activeforeground=C_BTN_TXT,
                                highlightthickness=0)
        # Botón Biblioteca oculto (se conserva el código; para mostrarlo, descomentar la línea siguiente)
        # _mb_bib.pack(side="left", padx=6, pady=10)
        _mb_bib.bind("<Button-1>", lambda e: (self.abrir_biblioteca(), "break")[1])
        self._i18n_botones.append(("menubtn", _mb_bib, "biblioteca"))

        _s_her = _add_sub(_m_an, "herramientas")
        for _k, _md in (("recta", "recta"), ("puntos", "puntos"), ("mano", "mano_alzada"), ("rect", "rect"),
                        ("circ", "circ"), ("ang", "ang"), ("dist", "distancia")):
            _add_cmd(_s_her, _k, lambda m=_md: (self._set_modo_puntero("cursor"), self.modo.set(m)))
        _s_her.add_separator()
        _add_cmd(_s_her, "txt_btn", lambda: (self._set_modo_puntero("cursor"), self.texto()))

        # ── Dibujo: solo para dibujar (no mide). Va entre Medición y Opciones de imagen ──
        _s_dib = _add_sub(_m_an, "dibujo")
        _add_cmd(_s_dib, "dib_cuadro_texto", lambda: (self._set_modo_puntero("cursor"), self.texto()))
        _s_dib.add_separator()
        for _g, _gk in _DIB_GRUPOS:
            _sg = _add_sub(_s_dib, _gk)
            for _clave, _inf in _DIB_CAT.items():
                if _inf["grupo"] == _g:
                    _add_cmd(_sg, "dib_" + _clave, lambda c=_clave: self._dib_elegir(c))
        _s_dib.add_separator()
        _add_cmd(_s_dib, "dib_color", self._dib_menu_color)
        _add_cmd(_s_dib, "dib_relleno", self._dib_menu_relleno)
        _add_cmd(_s_dib, "dib_sin_relleno", self._dib_menu_sin_relleno)
        _add_cmd(_s_dib, "dib_grosor", self._dib_menu_grosor)
        _add_cmd(_s_dib, "dib_estilo", self._dib_menu_estilo)
        _s_dib.add_separator()
        _add_cmd(_s_dib, "dib_borrar", self._dib_borrar_todo)

        _s_img = _add_sub(_m_an, "an_imagen")
        _s_rot = _add_sub(_s_img, "rotar")
        _add_cmd(_s_rot, "rot_der", lambda: self.rotar_imagen(90))
        _add_cmd(_s_rot, "rot_izq", lambda: self.rotar_imagen(-90))
        _add_cmd(_s_rot, "rot_180", lambda: self.rotar_imagen(180))
        _s_rot.add_separator()
        _add_cmd(_s_rot, "rot_custom", self.rotar_personalizado)
        _add_cmd(_s_img, "color_m", self.ventana_color)
        _add_cmd(_s_img, "brillo_m", self.toggle_ajustes_imagen)
        _s_img.add_separator()
        _add_cmd(_s_img, "info_img", self.info_imagen)
        _add_cmd(_s_img, "nueva_tab", self.nueva_pestaña_trabajo)
        _add_cmd(_s_img, "dup_trazos", self.duplicar_con_trazos)
        _s_img.add_separator()
        _s_zoom = _add_sub(_s_img, "zoom_m")
        _add_cmd(_s_zoom, "zoom_in", lambda: self.change_zoom(1.1))
        _add_cmd(_s_zoom, "zoom_out", lambda: self.change_zoom(1 / 1.1))
        _add_cmd(_s_zoom, "zoom_fit", self._ajustar_a_ventana)
        _add_cmd(_s_zoom, "zoom_100", self.zoom_100)

        _add_cmd(_m_an, "lupa", self.toggle_lupa)

        _add_cmd(_m_an, "an_calibracion", self.toggle_panel_escala)

        _add_cmd(_m_an, "an_autodeteccion", self.toggle_panel_autodeteccion)

        _add_cmd(_m_an, "an_distribucion", self.menu_distribucion)

        # ── Modo del puntero: ✋ mano (explorar) / ↖ cursor (trazar) ──
        self.btn_modo_mano = _tbtn(self.toolbar, "✋", lambda: self._set_modo_puntero("mano"),
                                   w=40, px=2)
        self.btn_modo_cursor = _tbtn(self.toolbar, "↖", lambda: self._set_modo_puntero("cursor"),
                                     w=40, px=2)
        self._tip_manual.append((self.btn_modo_mano, "mano_modo"))
        self._tip_manual.append((self.btn_modo_cursor, "cursor_modo"))

        # ── Lupa / Texto / Calibrar: mismo tamaño que mano y cursor ──
        self.btn_lupa_top = _tbtn(self.toolbar, "🔍", self.toggle_lupa, w=40, px=2)
        _b_texto = _tbtn(self.toolbar, "T", lambda: (self._set_modo_puntero("cursor"), self.texto()),
                         w=40, px=2)
        _b_calib = _tbtn(self.toolbar, "📏", self.toggle_panel_escala, w=40, px=2)
        for _bg in (self.btn_lupa_top, _b_texto, _b_calib):
            _bg.configure(width=54, height=42, font=ctk.CTkFont("Arial", 20, "bold"))
            _bg.pack_configure(pady=6)
        self._tip_manual.append((self.btn_lupa_top, "lupa"))
        self._tip_manual.append((_b_texto, "txt_btn"))
        self._tip_manual.append((_b_calib, "an_calibracion"))

        # ── Botones derecha ────────────────────────────────────────────
        self._tip_manual.append((_tbtn(self.toolbar, "⚙️", self.ventana_ajustes,
                                       side="right", px=8), "ajustes_btn"))

        # ── Deshacer / Rehacer (movidos desde el panel lateral a la barra superior) ──
        self.btn_rehacer = _tbtn(self.toolbar, "↪️", self.rehacer_historial,
                                 w=40, side="right", px=2)
        self.btn_deshacer = _tbtn(self.toolbar, "↩️", self.deshacer_historial,
                                  w=40, side="right", px=2)

        # ── Acceso visual al Asistente Feynman — OCULTO a petición del usuario.
        # El asistente sigue completamente funcional en el código (abrir_flotante,
        # abrir_asistente, abrir_ajustes_asistente); solo se quitó su entrada
        # visual de la toolbar. Para reactivar, descomentar este bloque.
        #
        # _tmenu(self.toolbar, "🤖 IA", [
        #     ("💻 IA Flotante",           self.abrir_flotante),
        #     ("💬 Chat Completo",         self.abrir_asistente),
        #     None,
        #     ("⚙️ Ajustes del Asistente", self.abrir_ajustes_asistente),
        # ], side="right", px=4, fg="#39FF14", txt="#000000")
        #
        # _tbtn(self.toolbar, "💻", self.abrir_flotante,
        #       fg=C_IA, txt="white", w=40, side="right", px=2)

        # ── BARRA INFERIOR: zoom abajo a la derecha (como en Word) ─────────
        self.barra_inferior = ctk.CTkFrame(self.root, height=30, fg_color=C_BAR, corner_radius=0)
        self.barra_inferior.pack(side="bottom", fill="x")
        self.barra_inferior.pack_propagate(False)

        def _bb(text, cmd):
            return ctk.CTkButton(self.barra_inferior, text=text, command=cmd, width=26, height=22,
                                 fg_color=C_BTN, hover_color=C_BTN_HVR, text_color=C_BTN_TXT,
                                 font=ctk.CTkFont("Arial", 12, "bold"), corner_radius=6, cursor="hand2")
        _b_fit = _bb("⤢", self._ajustar_a_ventana)
        _b_fit.pack(side="right", padx=(2, 12), pady=4)
        self._zoom_lbl = tk.Label(self.barra_inferior, textvariable=self.zoom_porcentaje,
                                  bg=C_BAR, fg=C_ACCENT, font=("Consolas", 11, "bold"),
                                  width=6, relief="flat", bd=0)
        self._zoom_lbl.pack(side="right", padx=4)
        _b_mas = _bb("+", lambda: self.change_zoom(1.1))
        _b_mas.pack(side="right", padx=2, pady=4)
        self._slider_zoom = ctk.CTkSlider(self.barra_inferior, from_=math.log(0.1), to=math.log(5.0),
                                          number_of_steps=120, width=170, height=14,
                                          command=self._zoom_desde_slider,
                                          button_color="#39FF14", progress_color=C_BTN)
        self._slider_zoom.set(0)
        self._slider_zoom.pack(side="right", padx=4)
        _b_menos = _bb("−", lambda: self.change_zoom(1 / 1.1))
        _b_menos.pack(side="right", padx=2, pady=4)
        self._tip_manual.append((_b_fit, "zoom_fit"))
        self._tip_manual.append((_b_mas, "zoom_in_btn"))
        self._tip_manual.append((_b_menos, "zoom_out_btn"))

        # ── PANEL LATERAL ──────────────────────────────────────────────
        self.side_panel = ctk.CTkFrame(self.root, width=390,
                                        fg_color=C_PANEL, corner_radius=0)
        self.side_panel.pack(side="right", fill="y")
        self.side_panel.pack_propagate(False)

        # Info muestra
        self.lbl_info_muestra_display = ctk.CTkLabel(
            self.side_panel, text="",
            font=ctk.CTkFont("Arial", 12, "bold"),
            wraplength=360, text_color="#a0c4ff")
        self.lbl_info_muestra_display.pack(pady=(8, 2))

        # helper: botón de panel lateral
        def _pbtn(text, cmd, fg=C_BTN, txt=C_BTN_TXT, h=34, key=None):
            b = ctk.CTkButton(
                self.side_panel, text=text, command=cmd,
                fg_color=fg, text_color=txt,
                hover_color=C_BTN_HVR,
                font=ctk.CTkFont("Arial", 11, "bold"),
                corner_radius=8, height=h, cursor="hand2"
            )
            if key:
                self._i18n_botones.append(("btn", b, key))
            return b

        # ── Unidad y Escala / Calibración: ahora es una ventana independiente ──
        # (se abre desde Análisis > Calibración; se crea oculta para conservar sus controles)
        self.cfg_frame = ctk.CTkToplevel(self.root)
        self.cfg_frame.withdraw()
        self.cfg_frame.title(t["u_escala"])
        self.cfg_frame.geometry("320x300")
        self.cfg_frame.resizable(False, False)
        self.cfg_frame.configure(fg_color="#0a2a50")
        self.cfg_frame.protocol("WM_DELETE_WINDOW", self.cfg_frame.withdraw)
        try:
            self.cfg_frame.transient(self.root)
        except Exception:
            pass
        self.cfg_frame.geometry("380x250")

        # Auto detección: ventana independiente (Análisis > Auto detección)
        self.ad_frame = ctk.CTkToplevel(self.root)
        self.ad_frame.withdraw()
        self.ad_frame.title(t["ad_titulo"])
        self.ad_frame.resizable(False, False)
        self.ad_frame.configure(fg_color="#0a2a50")
        self.ad_frame.protocol("WM_DELETE_WINDOW", self.ad_frame.withdraw)
        try:
            self.ad_frame.transient(self.root)
        except Exception:
            pass
        self.ad_frame.geometry("380x270")

        def _card(key, parent=None):
            card = ctk.CTkFrame(parent or self.cfg_frame, fg_color="#0d3b72", corner_radius=10)
            card.pack(fill="x", padx=14, pady=(12, 0))
            lb = ctk.CTkLabel(card, text=t[key], font=ctk.CTkFont("Arial", 12, "bold"),
                              text_color="#93c5fd")
            lb.pack(anchor="w", padx=12, pady=(8, 2))
            self._i18n_botones.append(("lbl", lb, key))
            return card

        def _cbtn(parent, text, cmd, key, fg=C_BTN, txt=C_BTN_TXT, h=36):
            b = ctk.CTkButton(parent, text=text, command=cmd,
                              fg_color=fg, text_color=txt, hover_color=C_BTN_HVR,
                              font=ctk.CTkFont("Arial", 12, "bold"),
                              corner_radius=8, height=h, cursor="hand2")
            self._i18n_botones.append(("btn", b, key))
            return b

        def _fila(parent, key):
            fila = ctk.CTkFrame(parent, fg_color="transparent")
            fila.pack(fill="x", padx=12, pady=3)
            lb = ctk.CTkLabel(fila, text=t[key], text_color="#e0e0e0",
                              font=ctk.CTkFont("Arial", 11), anchor="w", width=150)
            lb.pack(side="left")
            self._i18n_botones.append(("lbl", lb, key))
            return fila

        # ── Tarjeta 1: Unidad / Escala + calibración ──
        _c1 = _card("u_escala")
        _f = ctk.CTkFrame(_c1, fg_color="transparent")
        _f.pack(fill="x", padx=12, pady=3)
        self.ent_dist_real = ctk.CTkEntry(_f, width=90, justify="center")
        self.ent_dist_real.pack(side="left", padx=(0, 6))
        self.ent_dist_real.insert(0, "0")
        # Combobox de unidad — ttk por limitación de CTk con textvariable
        ttk.Combobox(_f, textvariable=self.unidad_actual, values=["nm", "µm", "mm", "px"],
                     state="readonly", width=6).pack(side="left")
        _cbtn(_c1, t["aplicar"], self.set_scale, "aplicar").pack(fill="x", padx=12, pady=(6, 3))
        _cbtn(_c1, t["calibracion_auto"], self.calibrar_escala_automatica, "calibracion_auto",
              fg="#166534", txt="#86efac").pack(fill="x", padx=12, pady=(3, 10))

        # ── Tarjeta 2: Auto detección ──
        _c2 = _card("ad_titulo", self.ad_frame)
        _f = _fila(_c2, "metodo_lbl")
        ttk.Combobox(_f, textvariable=self.metodo_deteccion,
                     values=["auto", "watershed", "canny", "adaptativo"],
                     state="readonly", width=12).pack(side="left")
        self.ad_modo = tk.StringVar(value="medir")
        _fm = ctk.CTkFrame(_c2, fg_color="transparent")
        _fm.pack(fill="x", padx=12, pady=(4, 2))
        ctk.CTkLabel(_fm, text=self._tr("Acción:", "Action:"), text_color="#e0e0e0",
                     font=ctk.CTkFont("Arial", 11), anchor="w", width=150).pack(side="left")
        ctk.CTkRadioButton(_fm, text=self._tr("Contar", "Count"), variable=self.ad_modo, value="contar",
                           text_color="#e0e0e0", fg_color="#1e4d8c", font=ctk.CTkFont("Arial", 11),
                           width=70).pack(side="left", padx=(0, 6))
        ctk.CTkRadioButton(_fm, text=self._tr("Medir", "Measure"), variable=self.ad_modo, value="medir",
                           text_color="#e0e0e0", fg_color="#1e4d8c", font=ctk.CTkFont("Arial", 11),
                           width=70).pack(side="left")
        self.ad_usar_cuadro = tk.BooleanVar(value=True)
        _chk_cuadro = ctk.CTkCheckBox(_c2, text=t["ad_cuadro"], variable=self.ad_usar_cuadro,
                                      text_color="#e0e0e0", fg_color="#1e4d8c",
                                      checkmark_color="white", font=ctk.CTkFont("Arial", 11))
        _chk_cuadro.pack(anchor="w", padx=14, pady=(4, 6))
        self._i18n_botones.append(("chk", _chk_cuadro, "ad_cuadro"))
        _cbtn(_c2, t["auto_deteccion_btn"], self._auto_desde_ventana, "auto_deteccion_btn",
              fg=C_SUCCESS, txt="#86efac", h=40).pack(fill="x", padx=12, pady=(2, 12))

        # ── Nombre medida ──────────────────────────────────────────────
        _lbl_nom_med = ctk.CTkLabel(self.side_panel, text=t["nom_med_lbl"],
                     font=ctk.CTkFont("Arial", 9),
                     text_color="#93c5fd")
        _lbl_nom_med.pack(anchor="w", padx=12)
        self._i18n_botones.append(("lbl", _lbl_nom_med, "nom_med_lbl"))
        self.ent_nombre_medida = ctk.CTkEntry(self.side_panel,
                                               placeholder_text="Medida 1")
        self.ent_nombre_medida.pack(fill="x", padx=10, pady=(2, 4))
        self.ent_nombre_medida.insert(0, "Medida 1")
        self.ent_nombre_medida.bind("<Return>", self._nombre_a_pestaña_desde_entry, add="+")
        self.ent_nombre_medida.bind("<FocusOut>", self._nombre_a_pestaña_desde_entry, add="+")

        # ── Tabla de resultados ────────────────────────────────────────
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Nano.Treeview",
                         background="#0a1628",
                         foreground="#e0e0e0",
                         fieldbackground="#0a1628",
                         rowheight=22,
                         font=("Arial", 9))
        style.configure("Nano.Treeview.Heading",
                         background="#1e4d8c",
                         foreground="#93c5fd",
                         font=("Arial", 9, "bold"),
                         relief="flat")
        style.map("Nano.Treeview",
                  background=[("selected", "#2563ab")],
                  foreground=[("selected", "white")])

        self.tree = ttk.Treeview(self.side_panel,
                                  columns=("ID", "Nombre", "Área", "Perím.", "Feret_Max", "Feret_Min", "Circ.", "U"),
                                  show="headings", height=8,
                                  style="Nano.Treeview")
        col_widths = {"ID": 28, "Nombre": 62, "Área": 55, "Perím.": 52,
                      "Feret_Max": 58, "Feret_Min": 58, "Circ.": 42, "U": 28}
        self._tree_col_keys = {"ID": "col_id", "Nombre": "col_nombre", "Área": "col_area",
                               "Perím.": "col_perim", "Feret_Max": "col_feretmax",
                               "Feret_Min": "col_feretmin", "Circ.": "col_circ", "U": "col_u"}
        for c in ("ID", "Nombre", "Área", "Perím.", "Feret_Max", "Feret_Min", "Circ.", "U"):
            self.tree.heading(c, text=t[self._tree_col_keys[c]])
            self.tree.column(c, width=col_widths[c], anchor="center")
        self.tree.pack(pady=4, padx=8, fill="x")
        self.tree.bind("<Double-1>", self._tree_iniciar_edicion)  # EDICION DE TABLA
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)  # fila -> selecciona el trazo

        # ── Contador de mediciones visible ──────────────────────────
        self.lbl_contador_mediciones = ctk.CTkLabel(
            self.side_panel, text=f"{t['mediciones_prefijo']}: 0",
            font=ctk.CTkFont("Arial", 13, "bold"),
            text_color="#39FF14")
        self.lbl_contador_mediciones.pack(pady=(6, 0))

        # ── Resumen estadístico ──────────────────────────────
        self.lbl_resumen = ctk.CTkLabel(self.side_panel, text="...",
                                         text_color="#93c5fd",
                                         font=ctk.CTkFont("Arial", 10))
        self.lbl_resumen.pack(pady=4)

        # ── Checkboxes Grid / Barra Escala ──────────────────
        frm_ux = ctk.CTkFrame(self.side_panel, fg_color="transparent")
        frm_ux.pack(fill="x", padx=10, pady=2)
        self._chk_grid = ctk.CTkCheckBox(frm_ux, text=t["grid_chk"],
                         variable=self.mostrar_grid,
                         command=self.update_view,
                         text_color="#93c5fd",
                         fg_color=C_BTN,
                         hover_color=C_BTN_HVR,
                         checkmark_color="white")
        self._chk_grid.pack(side="left", padx=4)
        self._i18n_botones.append(("chk", self._chk_grid, "grid_chk"))
        # PARCHE: casilla "Barra Escala" quitada de la interfaz (funcion
        # desactivada por completo, ver self.mostrar_barra_escala = False)


        # ── Botones distribucion / deshacer-rehacer / borrar historial ──
        _pbtn(t["grafica_d"], self.menu_distribucion, key="grafica_d").pack(
            fill="x", padx=10, pady=2)

        _pbtn(t["borrar"],    self.clear_history,
              fg=C_DANGER, txt="white", key="borrar").pack(
            fill="x", padx=10, pady=(2, 8))

        # ── PESTAÑAS DE IMÁGENES ───────────────────────────────────────
        style.configure("Nano.TNotebook",
                         background=C_BG,
                         tabmargins=[2, 4, 0, 0])
        style.configure("Nano.TNotebook.Tab",
                         background="#16213e",
                         foreground="#93c5fd",
                         padding=[10, 4],
                         font=("Arial", 10))
        style.map("Nano.TNotebook.Tab",
                  background=[("selected", C_BTN)],
                  foreground=[("selected", "white")])

        # ── Botón ✕ para cerrar cada pestaña ───────────────────────────
        self._close_imgs = []
        try:
            def _img_x(color):
                S = 4  # supersampling para que la X salga suave
                w, h = 22 * S, 14 * S
                im = Image.new("RGBA", (w, h), (0, 0, 0, 0))
                d = ImageDraw.Draw(im)
                cx, cy, r = 14 * S, 7 * S, 3.6 * S
                d.line([(cx - r, cy - r), (cx + r, cy + r)], fill=color, width=int(1.8 * S))
                d.line([(cx - r, cy + r), (cx + r, cy - r)], fill=color, width=int(1.8 * S))
                im = im.resize((22, 14), Image.LANCZOS)
                ph = ImageTk.PhotoImage(im, master=self.root)
                self._close_imgs.append(ph)
                return str(ph)
            _n = _img_x("#cbd5e1")   # normal
            _a = _img_x("#ff5555")   # al pasar el mouse
            _p = _img_x("#ff0000")   # al presionar
            style.element_create(
                "close", "image", _n,
                ("active", "pressed", "!disabled", _p),
                ("active", "!disabled", _a),
                border=4, sticky="")
            style.layout("Nano.TNotebook.Tab", [
                ("Notebook.tab", {"sticky": "nswe", "children": [
                    ("Notebook.padding", {"side": "top", "sticky": "nswe", "children": [
                        ("Notebook.focus", {"side": "top", "sticky": "nswe", "children": [
                            ("Notebook.label", {"side": "left", "sticky": ""}),
                            ("close", {"side": "left", "sticky": ""}),
                        ]})
                    ]})
                ]})
            ])
            self._tab_close_activo = True
        except Exception as e:
            print(f"[pestañas] No se pudo crear el botón de cierre: {e}")
            self._tab_close_activo = False
        self._tab_close_idx_presionado = None

        self.notebook_imgs = ttk.Notebook(self.root, style="Nano.TNotebook")
        self.notebook_imgs.pack(side="left", fill="both", expand=True)
        self.notebook_imgs.bind("<<NotebookTabChanged>>", self._on_tab_changed)
        if self._tab_close_activo:
            self.notebook_imgs.bind("<ButtonPress-1>", self._tab_close_press)
            self.notebook_imgs.bind("<ButtonRelease-1>", self._tab_close_release)
        self.notebook_imgs.bind("<Button-3>", self._menu_pestaña_click)  # SOLUCIÓN: Ctrl+clic derecho = renombrar/eliminar

        self._tabs = {}
        self._crear_nueva_pestaña()

        # ── PESTAÑAS PLEGABLES: ocultan/muestran la barra superior y el panel lateral ──
        self._toolbar_visible = True
        self._panel_visible = True
        self._tab_toolbar = tk.Button(
            self.root, text="▲", command=self.toggle_barra_superior,
            bg=C_BTN, fg="white", activebackground=C_BTN_HVR, activeforeground="white",
            relief="flat", bd=0, font=("Arial", 9, "bold"), cursor="hand2",
            padx=14, pady=0)
        self._tab_panel = tk.Button(
            self.root, text="▶", command=self.toggle_panel_lateral,
            bg=C_BTN, fg="white", activebackground=C_BTN_HVR, activeforeground="white",
            relief="flat", bd=0, font=("Arial", 10, "bold"), cursor="hand2",
            padx=0, pady=14)
        self._reubicar_pestañas_plegables()
        self.side_panel.bind("<Configure>", lambda e: self._reubicar_pestañas_plegables())
        self.toolbar.bind("<Configure>", lambda e: self._reubicar_pestañas_plegables())
        self.root.after(300, self._reubicar_pestañas_plegables)
        self._instalar_tooltips()

    def _reubicar_pestañas_plegables(self):
        """Coloca las dos pestañitas pegadas al borde de la barra y del panel
        (o al borde de la ventana cuando están ocultos)."""
        try:
            tb_h = self.toolbar.winfo_height() if self._toolbar_visible else 0
            if self._toolbar_visible and tb_h <= 1:
                tb_h = 56
            pn_w = 0
            if self._panel_visible:
                pn_w = self.side_panel.winfo_width()
                if pn_w <= 1:
                    pn_w = int(390 * ctk.ScalingTracker.get_window_scaling(self.root))
            self._tab_toolbar.config(text="▲" if self._toolbar_visible else "▼")
            self._tab_panel.config(text="▶" if self._panel_visible else "◀")
            self._tab_toolbar.place(relx=0.5, y=tb_h, anchor="n")
            self._tab_panel.place(relx=1.0, x=-pn_w, rely=0.5, anchor="e")
            self._tab_toolbar.lift()
            self._tab_panel.lift()
        except Exception:
            pass

    def toggle_barra_superior(self):
        """Oculta/muestra la barra de herramientas superior."""
        if self._toolbar_visible:
            self.toolbar.pack_forget()
            self._toolbar_visible = False
        else:
            ref = self.side_panel if self._panel_visible else self.notebook_imgs
            self.toolbar.pack(side="top", fill="x", before=ref)
            self._toolbar_visible = True
        self.root.update_idletasks()
        self._reubicar_pestañas_plegables()
        self.root.after(150, self._reajustar_vista_canvas)

    def toggle_panel_lateral(self):
        """Oculta/muestra el panel de trabajo lateral."""
        if self._panel_visible:
            self.side_panel.pack_forget()
            self._panel_visible = False
        else:
            self.side_panel.pack(side="right", fill="y", before=self.notebook_imgs)
            self._panel_visible = True
        self.root.update_idletasks()
        self._reubicar_pestañas_plegables()
        self.root.after(150, self._reajustar_vista_canvas)

    def _crear_nueva_pestaña(self, ruta=""):
        frame = tk.Frame(self.notebook_imgs, bg="#0d0d1a")
        label = os.path.basename(ruta) if ruta else f"Imagen {len(self._tabs)+1}"
        self.notebook_imgs.add(frame, text=label)
        canvas = tk.Canvas(frame, highlightthickness=0, bg="#0d0d1a", confine=False)
        canvas.pack(fill="both", expand=True)
        tab_id = str(frame)
        self._tabs[tab_id] = {
            "frame": frame, "canvas": canvas,
            "img_original": None, "img_filtrada": None,
            "ruta": ruta, "historial": [], "points": [], "zoom": 1.0,
            "detecciones_auto": [],  # CORRECCIÓN: marcas de auto-detección de esta pestaña
            # ── Estado de dibujo y escala PROPIO de cada imagen ──
            "formas": [], "trazos": [], "textos_interactivos": [], "dibujos": [],
            "pixel_ratio": 1.0, "unidad": self.unidad_actual.get(),
            "zoom_auto": True, "scroll_x": 0.0, "scroll_y": 0.0   # zoom "ajustado" + posición de desplazamiento propios
        }
        self.notebook_imgs.select(frame)
        self._activar_tab(tab_id)
        return tab_id

    def _activar_tab(self, tab_id):
        """Carga el estado de la pestaña activa en las variables del sistema."""
        data = self._tabs[tab_id]
        self.canvas = data["canvas"]
        self._fondo_canvas_actual = None
        self._pan_key = None
        self.img_original = data["img_original"]
        self.img_filtrada = data["img_filtrada"]
        self.ruta_imagen_actual = data["ruta"]
        self.points = data["points"]
        self.zoom_level = data["zoom"]
        self._tab_activa = tab_id
        self._aplicar_cursor_modo()
        self.zoom_porcentaje.set(self._pct_zoom())
        self._sync_slider_zoom()   # la etiqueta refleja el zoom de ESTA pestaña
        # CORRECCIÓN: restaurar las marcas de auto-detección de esta pestaña
        self.detecciones_auto = data.get("detecciones_auto", [])

        # ── Restaurar dibujos y escala de ESTA pestaña (cada imagen tiene los suyos) ──
        self.formas_guardadas = data.setdefault("formas", [])
        self.trazos_guardados = data.setdefault("trazos", [])
        self.dibujos_guardados = data.setdefault("dibujos", [])
        self._dib_cancelar_en_curso()
        self.textos_interactivos = data.setdefault("textos_interactivos", [])
        for _t in self.textos_interactivos:   # compatibilidad con proyectos guardados (x/y/tamano)
            if "pos" not in _t:
                _t["pos"] = (_t.get("x", 0), _t.get("y", 0))
            _t.setdefault("size", _t.get("tamano", 14))
            _t.setdefault("fuente", "Arial")
            _t.setdefault("color", "#ffffff")
        self.pixel_ratio = data.get("pixel_ratio", 1.0)
        self._roi_cancelar()
        self.roi_auto = data.get("roi_auto")
        self.unidad_actual.set(data.get("unidad") or "nm")
        if "filtros" in data:                      # ajustes de imagen propios de esta pestaña
            _f = data["filtros"]
            try:
                self.color_val.set(_f.get("color", 1.0))
                self.brillo_val.set(_f.get("brillo", 1.0))
                self.contraste_val.set(_f.get("contraste", 1.0))
                self.es_gris.set(bool(_f.get("gris", False)))
            except Exception:
                pass
        if "nombre_muestra" in data:
            self.nombre_muestra_actual.set(data.get("nombre_muestra", ""))
            self.desc_muestra_actual.set(data.get("desc_muestra", ""))
        if data.get("metodo"):
            self.metodo_deteccion.set(data["metodo"])
        self._deseleccionar()
        self.temp_punto_inicio = None

        # ── Sincronizar historial y tabla con la pestaña activa ──────
        self.historial = data["historial"]
        self._refrescar_tabla()
        self.update_statistics()

        # Re-enlazar eventos al canvas activo
        self.canvas.bind("<MouseWheel>", self.on_universal_wheel)
        self.canvas.bind("<Button-4>", self.on_universal_wheel)
        self.canvas.bind("<Button-5>", self.on_universal_wheel)
        self.canvas.bind("<Button-1>", self.on_click)
        self.canvas.bind("<B1-Motion>", self.on_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_release)
        self._enlazar_edicion()        # clic/arrastre/doble clic (izquierdo o derecho) sobre figuras y textos
        self._enlazar_pan()
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        if self.lupa_activa:
            self.canvas.bind("<Motion>", self.actualizar_lupa)
        self.update_view()
        if data.get("img_original") is not None:
            if data.get("zoom_auto", True):
                # Imagen "ajustada": volver a ajustarla al tamaño real del lienzo ya visible
                self.root.after(60, self._refit_si_auto)
            else:
                # Zoom manual: restaurar la misma posición de desplazamiento con la que se dejó
                try:
                    self.canvas.xview_moveto(data.get("scroll_x", 0.0))
                    self.canvas.yview_moveto(data.get("scroll_y", 0.0))
                except Exception:
                    pass

    def _refrescar_tabla(self):
        """Borra la tabla visual y la repuebla con el historial de la pestaña activa."""
        for item in self.tree.get_children():
            self.tree.delete(item)
        for row in self.historial:
            self.tree.insert("", "end", values=row)
        self._resaltar_fila_seleccion()

    def _guardar_tab_actual(self):
        """Persiste el estado actual antes de cambiar de pestaña."""
        if not hasattr(self, '_tab_activa') or self._tab_activa not in self._tabs:
            return
        self._dib_finalizar_en_curso(refrescar=False)     # polilínea de Dibujo pendiente
        data = self._tabs[self._tab_activa]
        data["img_original"] = self.img_original
        data["img_filtrada"] = self.img_filtrada
        data["ruta"] = self.ruta_imagen_actual
        data["points"] = self.points
        data["zoom"] = self.zoom_level
        try:
            data["scroll_x"] = self.canvas.xview()[0]
            data["scroll_y"] = self.canvas.yview()[0]
        except Exception:
            pass
        data["historial"] = list(self._historial_base)   # copia del historial base (las figuras se guardan aparte)
        data["detecciones_auto"] = list(self.detecciones_auto)  # CORRECCIÓN: persistir marcas de auto-detección
        data["formas"] = self.formas_guardadas
        data["trazos"] = self.trazos_guardados
        data["dibujos"] = self.dibujos_guardados
        data["textos_interactivos"] = self.textos_interactivos
        data["pixel_ratio"] = self.pixel_ratio
        data["roi_auto"] = getattr(self, "roi_auto", None)
        data["unidad"] = self.unidad_actual.get()
        # ajustes propios de cada imagen (se guardan también en el archivo .nano)
        data["nombre_muestra"] = self.nombre_muestra_actual.get()
        data["desc_muestra"] = self.desc_muestra_actual.get()
        data["metodo"] = self.metodo_deteccion.get()
        data["filtros"] = {"color": self.color_val.get(), "brillo": self.brillo_val.get(),
                           "contraste": self.contraste_val.get(), "gris": bool(self.es_gris.get())}

    def _menu_pestaña_click(self, event):
        """SOLUCIÓN: Ctrl + clic derecho sobre una pestaña de imagen abre un
        menú para renombrarla o cerrarla/eliminarla."""
        if not (event.state & 0x0004):
            return  # solo si Ctrl está presionado
        try:
            idx = self.notebook_imgs.index(f"@{event.x},{event.y}")
        except Exception:
            return
        menu = tk.Menu(self.notebook_imgs, tearoff=0)
        menu.add_command(label="✏️ Renombrar pestaña",
                          command=lambda: self._renombrar_pestaña(idx))
        menu.add_command(label="🗑️ Cerrar / eliminar pestaña",
                          command=lambda: self._cerrar_pestaña(idx))
        menu.tk_popup(event.x_root, event.y_root)

    def _renombrar_pestaña(self, idx):
        actual = self.notebook_imgs.tab(idx, "text")
        nuevo = simpledialog.askstring(
            "HJ", "Nuevo nombre de la pestaña:", initialvalue=actual)
        if nuevo:
            self.notebook_imgs.tab(idx, text=nuevo)

    def _tab_close_press(self, event):
        """Clic sobre la ✕ de una pestaña: la marca como presionada (sin cambiar de pestaña)."""
        nb = self.notebook_imgs
        try:
            if "close" not in nb.identify(event.x, event.y):
                return
            self._tab_close_idx_presionado = nb.index(f"@{event.x},{event.y}")
        except Exception:
            return
        nb.state(["pressed"])
        return "break"

    def _tab_close_release(self, event):
        """Al soltar sobre la misma ✕, cierra esa pestaña por completo."""
        nb = self.notebook_imgs
        if not nb.instate(["pressed"]):
            return
        nb.state(["!pressed"])
        idx_press = self._tab_close_idx_presionado
        self._tab_close_idx_presionado = None
        try:
            sobre_x = "close" in nb.identify(event.x, event.y)
            idx = nb.index(f"@{event.x},{event.y}")
        except Exception:
            return
        if sobre_x and idx == idx_press:
            self._cerrar_pestaña(idx)

    def _cerrar_pestaña(self, idx):
        """Elimina por completo la pestaña (imagen, medidas, trazos, figuras, textos y escala).
        Si era la única, queda una pestaña nueva vacía."""
        tabs_ids = self.notebook_imgs.tabs()
        if idx < 0 or idx >= len(tabs_ids):
            return
        tab_id = tabs_ids[idx]
        data = self._tabs.get(tab_id)
        if data is None:
            return
        # Si es la pestaña activa, usar el estado vivo para saber si tiene contenido
        if tab_id == getattr(self, "_tab_activa", None):
            self._guardar_tab_actual()
            data = self._tabs[tab_id]
        con_contenido = bool(
            data.get("img_original") is not None or data.get("historial")
            or data.get("formas") or data.get("trazos") or data.get("dibujos")
            or data.get("textos_interactivos"))
        if con_contenido:
            nombre = self.notebook_imgs.tab(idx, "text").strip()
            if not messagebox.askyesno(
                    "HJ", f"¿Cerrar la pestaña «{nombre}»?\n"
                          "Se perderán sus mediciones y dibujos no guardados."):
                return
        era_activa = (tab_id == getattr(self, "_tab_activa", None))
        frame = data["frame"]
        if len(tabs_ids) <= 1:
            # Era la única: dejar una pestaña nueva vacía antes de quitarla
            self._crear_nueva_pestaña()
            self.nombre_muestra_actual.set("")
            self.desc_muestra_actual.set("")
        self._tabs.pop(tab_id, None)
        try:
            self.notebook_imgs.forget(frame)
        except Exception:
            pass
        try:
            frame.destroy()
        except Exception:
            pass
        if era_activa:
            self._cache_gris = None
            self._cache_ruta = ""
            self._cache_filtros = None
            # forget() selecciona otra pestaña y dispara <<NotebookTabChanged>>;
            # por si no llegara, activar explícitamente la pestaña seleccionada.
            try:
                sel = self.notebook_imgs.select()
                if sel:
                    nuevo_id = str(self.notebook_imgs.nametowidget(sel))
                    if nuevo_id in self._tabs:
                        self._activar_tab(nuevo_id)
            except Exception:
                pass

    def _on_tab_changed(self, event):
        self._guardar_tab_actual()
        frame = self.notebook_imgs.nametowidget(self.notebook_imgs.select())
        tab_id = str(frame)
        if tab_id in self._tabs:
            self._activar_tab(tab_id)

    # ── FIN SISTEMA DE PESTAÑAS ───────────────────────────────────────

    def _setup_canvas_placeholder(self):
        """Placeholder — el canvas real se crea en _crear_nueva_pestaña."""
        pass

    # ─────────────────────────────────────────────
    #  RESET ZOOM
    # ─────────────────────────────────────────────
    def _ref_zoom(self):
        """Zoom de referencia (= 100 %): el ajuste de la imagen a la ventana."""
        tid = getattr(self, "_tab_activa", None)
        ref = self._tabs.get(tid, {}).get("zoom_ref") if tid in getattr(self, "_tabs", {}) else None
        if not ref and getattr(self, "img_original", None) is not None:
            try:
                cw, ch = self.canvas.winfo_width(), self.canvas.winfo_height()
                if cw > 50 and ch > 50:
                    ref = min(cw / self.img_original.width, ch / self.img_original.height) * 0.9
                    if tid in self._tabs:
                        self._tabs[tid]["zoom_ref"] = ref
            except Exception:
                ref = None
        return ref or 1.0

    def _pct_zoom(self, z=None):
        z = self.zoom_level if z is None else z
        return f"{round(z / self._ref_zoom() * 100)}%"

    def reset_zoom(self):
        """Botón Ajustar: la imagen se ve completa y centrada en la ventana = 100 %."""
        self._ajustar_a_ventana()

    def _centrar_vista_imagen(self):
        """Centra la imagen en el lienzo (si es más grande que la ventana, centra su punto medio)."""
        try:
            self.root.update_idletasks()
            x0, y0, x1, y1 = [float(v) for v in str(self.canvas.cget("scrollregion")).split()]
            cw, ch = self.canvas.winfo_width(), self.canvas.winfo_height()
            w = self.img_original.width * self.zoom_level
            h = self.img_original.height * self.zoom_level
            if (x1 - x0) > cw + 1:
                self.canvas.xview_moveto(max(0.0, ((w / 2 - cw / 2) - x0) / (x1 - x0)))
            else:
                self.canvas.xview_moveto(0)
            if (y1 - y0) > ch + 1:
                self.canvas.yview_moveto(max(0.0, ((h / 2 - ch / 2) - y0) / (y1 - y0)))
            else:
                self.canvas.yview_moveto(0)
        except Exception as e:
            print(f"[_centrar_vista_imagen] {e}")

    def _ajustar_a_ventana(self):
        if not self.img_original:
            return
        cw, ch = self.canvas.winfo_width(), self.canvas.winfo_height()
        if cw < 10 or ch < 10:
            self.root.update()
            cw, ch = self.canvas.winfo_width(), self.canvas.winfo_height()
        self.zoom_level = min(cw / self.img_original.width, ch / self.img_original.height) * 0.9
        _tid = getattr(self, "_tab_activa", None)
        if _tid in getattr(self, "_tabs", {}):
            self._tabs[_tid]["zoom"] = self.zoom_level
            self._tabs[_tid]["zoom_auto"] = True
            self._tabs[_tid]["zoom_ref"] = self.zoom_level   # este ajuste es el 100 %
        self.zoom_porcentaje.set(self._pct_zoom())
        self.update_view()

    def _refit_si_auto(self, event=None):
        """Si la pestaña activa está en modo 'ajustado' (no se hizo zoom manual), recalcula
        el ajuste con el tamaño REAL actual del lienzo. Evita que la imagen se vea más
        pequeña al volver a una pestaña (el ajuste se había calculado con otro tamaño)."""
        try:
            tid = getattr(self, "_tab_activa", None)
            if tid not in self._tabs or not self.img_original:
                return
            if not self._tabs[tid].get("zoom_auto", True):
                return
            cw, ch = self.canvas.winfo_width(), self.canvas.winfo_height()
            if cw < 50 or ch < 50:
                return
            nz = min(cw / self.img_original.width, ch / self.img_original.height) * 0.9
            self._tabs[tid]["zoom_ref"] = nz     # el ajuste actual es el 100 %
            if abs(nz - self.zoom_level) > 0.005:
                self.zoom_level = nz
                self._tabs[tid]["zoom"] = nz
                self.update_view()
            self.zoom_porcentaje.set(self._pct_zoom())
        except Exception as e:
            print(f"[_refit_si_auto] {e}")

    def _on_canvas_configure(self, event=None):
        """Cuando cambia el tamaño del lienzo (ventana, panel, cambio de pestaña), reajusta si procede."""
        job = getattr(self, "_refit_job", None)
        if job:
            try:
                self.root.after_cancel(job)
            except Exception:
                pass
        self._refit_job = self.root.after(120, self._reajustar_vista_canvas)

    def _reajustar_vista_canvas(self):
        """Tras cambiar el tamaño del lienzo (ocultar/mostrar pestañas, ventana):
        redibuja el logo de fondo centrado o reajusta y recentra la imagen cargada."""
        try:
            if not self.img_original:
                self._dibujar_fondo_hj()
                return
            self._refit_si_auto()
            self.update_view()
        except Exception as e:
            print(f"[_reajustar_vista_canvas] {e}")

    # ─────────────────────────────────────────────
    #  GUARDAR MEDICIÓN
    # ─────────────────────────────────────────────
    # ─────────────────────────────────────────────
    #  FERET — diámetro máximo y mínimo (estándar SEM/TEM/AFM)
    # ─────────────────────────────────────────────
    def _calcular_feret(self, puntos_px):
        """Feret máximo: mayor distancia entre dos puntos del contorno.
        Feret mínimo: menor ancho perpendicular al eje de Feret máximo.
        Recibe puntos en píxeles, devuelve en unidades reales (ya escaladas)."""
        if len(puntos_px) < 2:
            return 0.0, 0.0
        pts = np.array(puntos_px, dtype=np.float64)
        # Feret máximo: máxima distancia par a par (fuerza bruta, n suele ser pequeño)
        max_d = 0.0
        p1_max, p2_max = pts[0], pts[0]
        n = len(pts)
        for i in range(n):
            for j in range(i + 1, n):
                d = np.linalg.norm(pts[i] - pts[j])
                if d > max_d:
                    max_d = d
                    p1_max, p2_max = pts[i], pts[j]
        # Feret mínimo: proyectar todos los puntos sobre la perpendicular
        # al eje de Feret máximo y tomar el rango (ancho mínimo del objeto)
        eje = p2_max - p1_max
        norma_eje = np.linalg.norm(eje)
        if norma_eje < 1e-6:
            return max_d * self.pixel_ratio, 0.0
        perp = np.array([-eje[1], eje[0]]) / norma_eje
        proyecciones = pts @ perp
        feret_min_px = proyecciones.max() - proyecciones.min()
        return max_d * self.pixel_ratio, feret_min_px * self.pixel_ratio

    def _calcular_feret_contorno(self, contorno_cv):
        """Igual que _calcular_feret pero recibe un contorno de OpenCV
        (array Nx1x2) usado por la detección automática. Usa el casco
        convexo para acelerar el cálculo en contornos con muchos puntos."""
        hull = cv2.convexHull(contorno_cv)
        puntos = hull.reshape(-1, 2)
        return self._calcular_feret(puntos.tolist())

    # ─────────────────────────────────────────────
    #  CALIBRACIÓN — notificación cuando falta
    # ─────────────────────────────────────────────
    def _notificar_no_calibrado(self):
        """Muestra notificación cuando se intenta medir sin calibrar,
        ofreciendo calibración automática o manual."""
        win = ctk.CTkToplevel(self.root)
        win.title("Calibración requerida")
        win.geometry("380x220")
        win.grab_set()
        win.attributes("-topmost", True)
        ctk.CTkLabel(win, text="⚠️ No se ha calibrado la escala",
                     font=ctk.CTkFont("Arial", 14, "bold"),
                     text_color="#fbbf24").pack(pady=(20, 6))
        ctk.CTkLabel(win, text="Las mediciones requieren una escala válida.\n"
                                "¿Cómo deseas calibrar?",
                     font=ctk.CTkFont("Arial", 11),
                     text_color="#e0e0e0").pack(pady=(0, 16))

        def _ir_automatico():
            win.destroy()
            self.calibrar_escala_automatica()

        def _ir_manual():
            win.destroy()
            self.toggle_panel_escala()
            if not self.cfg_frame.winfo_viewable():
                self.toggle_panel_escala()
            messagebox.showinfo(
                "Calibración manual",
                "Traza una línea de 2 puntos sobre la barra de escala\n"
                "de la imagen, ingresa el valor real y presiona 'Aplicar Escala'.")

        ctk.CTkButton(win, text="🤖 Calibración Automática",
                      command=_ir_automatico,
                      fg_color="#166534", hover_color="#15803d",
                      corner_radius=8, height=38).pack(fill="x", padx=24, pady=4)
        ctk.CTkButton(win, text="✏️ Calibración Manual",
                      command=_ir_manual,
                      fg_color="#1e4d8c", hover_color="#2563ab",
                      corner_radius=8, height=38).pack(fill="x", padx=24, pady=4)

    # ─────────────────────────────────────────────
    #  ESTADÍSTICAS
    # ─────────────────────────────────────────────
    def update_statistics(self):
        total = len(self.historial)
        if hasattr(self, "lbl_contador_mediciones"):
            self.lbl_contador_mediciones.configure(text=f"{self.textos[self.idioma]['mediciones_prefijo']}: {total}")
        if not self.historial:
            self.lbl_resumen.configure(text="...")
            return
        try:
            _hist = [r for r in self.historial if not (len(r) > 7 and str(r[7]) == "°")]
            if not _hist:
                self.lbl_resumen.configure(text="...")
                return
            areas = [float(r[2]) for r in _hist]
            media = statistics.mean(areas)
            u = _hist[-1][7] if len(_hist[-1]) > 7 else self.unidad_actual.get()
            texto_resumen = f"Total: {len(areas)} | Media: {media:.2f} {u}²"
            if len(areas) >= 2:
                desv = statistics.stdev(areas)
                texto_resumen += f"\nDesv.Std: {desv:.2f} | CV: {(desv/media*100):.1f}%"
            self.lbl_resumen.configure(text=texto_resumen)
        except Exception as e:
            print(f"[update_statistics] {e}")

    # ─────────────────────────────────────────────
    #  CALIBRACIÓN AUTOMÁTICA DE ESCALA
    # ─────────────────────────────────────────────
    def calibrar_escala_automatica(self):
        """Detecta automáticamente la barra de escala típica de SEM/TEM
        (línea sólida blanca u oscura en la franja inferior de la imagen)
        y propone el valor en nm/µm/mm más probable para confirmar."""
        if self.img_original is None:
            messagebox.showwarning("HJ", "Carga una imagen primero.")
            return
        try:
            img_cv = cv2.cvtColor(np.array(self.img_original), cv2.COLOR_RGB2BGR)
            gris   = cv2.cvtColor(img_cv, cv2.COLOR_BGR2GRAY)
            h, w   = gris.shape

            # La barra de escala casi siempre está en el 15% inferior de la imagen
            franja_y0 = int(h * 0.85)
            franja = gris[franja_y0:h, :]

            # Buscar la línea horizontal sólida más larga (blanca o negra)
            mejor_long = 0
            mejor_y = None
            mejor_x0 = None
            mejor_x1 = None
            for umbral, modo in [(200, "blanco"), (50, "negro")]:
                if modo == "blanco":
                    mask = (franja > umbral).astype(np.uint8) * 255
                else:
                    mask = (franja < umbral).astype(np.uint8) * 255
                kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (15, 1))
                mask = cv2.morphologyEx(mask, cv2.MORPH_OPEN, kernel)
                contornos, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL,
                                                 cv2.CHAIN_APPROX_SIMPLE)
                for c in contornos:
                    x, y, cw, ch = cv2.boundingRect(c)
                    # La barra de escala es ancha y muy delgada (aspecto > 5:1)
                    if cw > mejor_long and ch < 25 and cw / max(ch, 1) > 5:
                        mejor_long = cw
                        mejor_y = y + franja_y0
                        mejor_x0 = x
                        mejor_x1 = x + cw

            if mejor_long < 20:
                messagebox.showwarning(
                    "Calibración Automática",
                    "No se detectó una barra de escala reconocible.\n"
                    "Se recomienda calibrar manualmente.")
                self.toggle_panel_escala()
                return

            # Marcar la barra detectada visualmente para que el usuario confirme
            self.points = [(mejor_x0, mejor_y + 5), (mejor_x1, mejor_y + 5)]
            self.update_view()

            # OCR opcional: solo intenta leer el texto cercano para
            # precargar el valor en el diálogo. Si falla o no está
            # disponible, no cambia nada (igual que antes de este agregado).
            valor_ocr, unidad_ocr = self._ocr_leer_valor_barra(
                gris, mejor_x0, mejor_y, mejor_long, 25)

            self._mostrar_confirmacion_escala_auto(mejor_long, valor_ocr, unidad_ocr)
        except Exception as e:
            print(f"[calibrar_escala_automatica] {e}")
            messagebox.showerror("Error - Calibración Automática", str(e))

    # ─────────────────────────────────────────────
    #  OCR — lectura opcional del valor/unidad de la barra
    #  (solo prellenar el combo; NO toca la detección/medición)
    # ─────────────────────────────────────────────
    def _ocr_leer_valor_barra(self, gris, x0, y, longitud, alto):
        """Intenta leer con Tesseract el número y la unidad impresos cerca
        de la barra de escala detectada (ej. "2 µm", "500 nm"), para
        precargarlos en el diálogo de confirmación. Devuelve (valor, unidad)
        o (None, None) si no se pudo leer nada coherente, o si Tesseract no
        está instalado — en cuyo caso el combo simplemente se queda en su
        valor por defecto, igual que antes."""
        if not TESSERACT_DISPONIBLE:
            return None, None
        try:
            h_img, w_img = gris.shape
            margen_x = int(longitud * 0.30) + 10
            x_ini = max(0, x0 - margen_x)
            x_fin = min(w_img, x0 + longitud + margen_x)
            # El texto casi siempre está ENCIMA de la línea delgada
            # (formato clásico: "2 µm" arriba, raya abajo)
            y_ini = max(0, y - alto * 8 - 15)
            y_fin = min(h_img, y + alto + 5)

            recorte = gris[y_ini:y_fin, x_ini:x_fin]
            if recorte.size == 0 or recorte.shape[0] < 5 or recorte.shape[1] < 5:
                return None, None

            factor = 3
            recorte_grande = cv2.resize(
                recorte, None, fx=factor, fy=factor,
                interpolation=cv2.INTER_CUBIC)
            _, recorte_bin = cv2.threshold(
                recorte_grande, 0, 255,
                cv2.THRESH_BINARY + cv2.THRESH_OTSU)

            config = "--psm 7"  # asume una sola línea de texto
            texto = _pytesseract.image_to_string(recorte_bin, config=config)
            valor, unidad = self._parsear_texto_escala(texto)

            if valor is None:
                recorte_inv = cv2.bitwise_not(recorte_bin)
                texto2 = _pytesseract.image_to_string(recorte_inv, config=config)
                valor, unidad = self._parsear_texto_escala(texto2)

            return valor, unidad
        except Exception as e:
            print(f"[ocr_leer_valor_barra] {e}")
            return None, None

    @staticmethod
    def _parsear_texto_escala(texto):
        """Extrae (valor:float, unidad:str) de un texto OCR ruidoso tipo
        '2 µm', '500nm', '1.5 mm'. Corrige errores comunes de Tesseract
        al leer el símbolo µ (frecuentemente confundido con u, p, jj, fi)."""
        import re
        t = (texto or "").strip()
        if not t:
            return None, None
        t_norm = t.replace(",", ".").replace("μ", "u").replace("µ", "u")
        m = re.search(
            r'(\d+(?:\.\d+)?)\s*[^\dA-Za-z]{0,3}\s*(nm|um|pm|mm)\b',
            t_norm, re.IGNORECASE)
        if not m:
            return None, None
        valor = float(m.group(1))
        if valor <= 0:
            return None, None
        unidad_raw = m.group(2).lower()
        mapa_unidad = {"nm": "nm", "um": "µm", "pm": "µm", "mm": "mm"}
        unidad = mapa_unidad.get(unidad_raw)
        if unidad is None:
            return None, None
        return valor, unidad

    def _mostrar_confirmacion_escala_auto(self, longitud_px, valor_ocr=None, unidad_ocr=None):
        """Diálogo para confirmar/corregir el valor real de la barra detectada.
        Si el OCR pudo leer el texto de la imagen, precarga ese valor en
        vez de asumir "1 µm" por defecto. Si no, se comporta exactamente
        igual que antes."""
        win = ctk.CTkToplevel(self.root)
        win.title("Confirmar Calibración Automática")
        win.geometry("380x260")
        win.grab_set()
        win.attributes("-topmost", True)
        ctk.CTkLabel(win, text="🤖 Barra de escala detectada",
                     font=ctk.CTkFont("Arial", 14, "bold"),
                     text_color="#39FF14").pack(pady=(18, 4))
        ctk.CTkLabel(win, text=f"Longitud detectada: {longitud_px:.0f} px",
                     text_color="#93c5fd").pack(pady=(0, 10))
        if valor_ocr is not None and unidad_ocr is not None:
            ctk.CTkLabel(win, text="🔎 Valor leído automáticamente (OCR) — verifica que sea correcto",
                         text_color="#fbbf24", font=ctk.CTkFont("Arial", 9)).pack(pady=(0, 4))
        ctk.CTkLabel(win, text="Valor real más probable de la barra:",
                     text_color="#e0e0e0").pack()

        valores_comunes = ["100 nm", "200 nm", "500 nm", "1 µm", "2 µm",
                           "5 µm", "10 µm", "20 µm", "50 µm", "100 µm"]
        combo = ttk.Combobox(win, values=valores_comunes, state="readonly", width=18)
        valor_default = "1 µm"
        if valor_ocr is not None and unidad_ocr is not None:
            texto_ocr = f"{valor_ocr:g} {unidad_ocr}"
            if texto_ocr not in valores_comunes:
                valores_comunes = [texto_ocr] + valores_comunes
                combo.configure(values=valores_comunes)
            valor_default = texto_ocr
        combo.set(valor_default)
        combo.pack(pady=8)

        def _confirmar():
            try:
                texto = combo.get()
                valor_str, unidad_str = texto.split(" ")
                valor_real = float(valor_str)
                self.pixel_ratio = valor_real / longitud_px
                self.unidad_actual.set(unidad_str)
                self._sync_tabla()
                self.points = []
                self.update_view()
                win.destroy()
                messagebox.showinfo(
                    "HJ", f"Escala calibrada automáticamente:\n"
                    f"1px = {self.pixel_ratio:.4f} {unidad_str}")
            except Exception as e:
                messagebox.showerror("Error", str(e))

        ctk.CTkButton(win, text="✅ Confirmar y Calibrar",
                      command=_confirmar,
                      fg_color="#166534", hover_color="#15803d",
                      corner_radius=8, height=36).pack(fill="x", padx=24, pady=(10, 4))
        ctk.CTkButton(win, text="✏️ Prefiero calibrar manual",
                      command=lambda: [win.destroy(), self.toggle_panel_escala()],
                      fg_color="#1e4d8c", hover_color="#2563ab",
                      corner_radius=8, height=32).pack(fill="x", padx=24, pady=4)

    def _distancia_real_a_cero(self):
        try:
            self.ent_dist_real.delete(0, tk.END)
            self.ent_dist_real.insert(0, "0")
        except Exception:
            pass

    def toggle_panel_escala(self):
        """Abre la ventana de Unidad y escala / Calibración (siempre la muestra al frente)."""
        w = self.cfg_frame
        try:
            if not w.winfo_viewable():      # al abrirla, la distancia siempre arranca en 0
                self._distancia_real_a_cero()
            w.title(self.textos[self.idioma]["u_escala"])
            w.deiconify()
            w.lift()
            w.focus_force()
        except Exception as e:
            print(f"[calibración] {e}")

    def toggle_panel_autodeteccion(self):
        """Abre la ventana de Auto detección (siempre la muestra al frente)."""
        w = self.ad_frame
        try:
            w.title(self.textos[self.idioma]["ad_titulo"])
            w.deiconify()
            w.lift()
            w.focus_force()
        except Exception as e:
            print(f"[auto detección] {e}")

    def clear_canvas(self):
        self.points = []
        self.textos_interactivos = []
        self.formas_guardadas = []
        self.trazos_guardados = []
        self.dibujos_guardados = []
        self.dibujo_sel_idx = None
        self.forma_sel_idx = None
        self.forma_sel_handle = None
        self.canvas.delete("trace")
        if self.img_original:
            self.aplicar_filtros()

    # ─────────────────────────────────────────────
    #  INFO DE MUESTRA
    # ─────────────────────────────────────────────
    def _nombre_a_pestaña(self, nombre):
        """El nombre asignado también se pone como título de la pestaña de trabajo activa."""
        nombre = (nombre or "").strip()
        if not nombre:
            return
        try:
            tid = getattr(self, "_tab_activa", None)
            if tid in self._tabs:
                idx = self.notebook_imgs.index(self._tabs[tid]["frame"])
                if self.notebook_imgs.tab(idx, "text") != nombre:
                    self.notebook_imgs.tab(idx, text=nombre)
        except Exception as e:
            print(f"[_nombre_a_pestaña] {e}")

    def _nombre_a_pestaña_desde_entry(self, event=None):
        nombre = self.ent_nombre_medida.get().strip()
        if nombre in ("", "Medida", "Medida 1"):      # el valor por defecto no renombra la pestaña
            return
        self._nombre_a_pestaña(nombre)

    def solicitar_info_muestra(self):
        t = self.textos[self.idioma]
        pop = ctk.CTkToplevel(self.root)
        pop.title(t["info_m"])
        pop.geometry("360x280")
        pop.grab_set()
        sw, sh = pop.winfo_screenwidth(), pop.winfo_screenheight()
        pop.geometry(f"+{(sw - 360) // 2}+{(sh - 280) // 2}")
        ctk.CTkLabel(pop, text=t["nom"] + ":",
                     text_color="#93c5fd").pack(pady=(16, 0))
        ent_nom = ctk.CTkEntry(pop, width=280)
        ent_nom.pack(pady=6)
        ent_nom.insert(0, self.nombre_muestra_actual.get())
        ctk.CTkLabel(pop, text=t["desc"],
                     text_color="#93c5fd").pack(pady=(8, 0))
        txt_desc = tk.Text(pop, width=35, height=4,
                           bg="#1e293b", fg="#e0e0e0",
                           insertbackground="white", relief="flat")
        txt_desc.pack(pady=5)

        def guardar_y_cerrar():
            self.nombre_muestra_actual.set(ent_nom.get())
            self.desc_muestra_actual.set(txt_desc.get("1.0", tk.END).strip())
            self.ent_nombre_medida.delete(0, tk.END)
            self.ent_nombre_medida.insert(0, ent_nom.get())
            self._nombre_a_pestaña(ent_nom.get())
            self.lbl_info_muestra_display.configure(
                text=f"🔬 {self.nombre_muestra_actual.get()}\n📝 {self.desc_muestra_actual.get()[:50]}...")
            pop.destroy()

        ctk.CTkButton(pop, text="ACEPTAR", command=guardar_y_cerrar,
                       fg_color="#1e4d8c", hover_color="#2563ab",
                       corner_radius=8, width=140).pack(pady=12)

    # ─────────────────────────────────────────────
    #  AJUSTES DE IMAGEN
    # ─────────────────────────────────────────────
    # ─────────────────────────────────────────────
    #  ANÁLISIS > IMAGEN: rotar, color, información, pestañas, zoom
    # ─────────────────────────────────────────────
    def _aviso_sin_imagen(self):
        messagebox.showwarning("Software Nanosystem",
                               "Primero abre una imagen." if self.idioma == "ES"
                               else "Open an image first.")

    def zoom_100(self):
        self._ajustar_a_ventana()

    def _abrir_unidad_escala(self):
        self.toggle_panel_escala()

    def nueva_pestaña_trabajo(self):
        self._guardar_tab_actual()
        self._crear_nueva_pestaña()

    def rotar_imagen(self, grados):
        """Rota la imagen y mueve con ella los trazos, formas, textos y marcas."""
        if not self.img_original:
            self._aviso_sin_imagen()
            return
        import math
        ang = float(grados) % 360
        if ang == 0:
            return
        es90 = abs(ang / 90 - round(ang / 90)) < 1e-9
        hay_trazos = bool(self.points or self.formas_guardadas or self.trazos_guardados
                          or self.dibujos_guardados
                          or self.textos_interactivos or self.detecciones_auto)
        if not es90 and hay_trazos:
            if not messagebox.askyesno(
                    "Software Nanosystem",
                    ("Con un ángulo que no es múltiplo de 90° se eliminarán los trazos, "
                     "formas, textos y marcas de esta imagen.\n¿Continuar?") if self.idioma == "ES"
                    else ("With an angle that is not a multiple of 90° the traces, shapes, "
                          "texts and marks of this image will be removed.\nContinue?")):
                return
        w, h = self.img_original.size
        if es90:
            k = int(round(ang / 90)) % 4
            c, sn = ((1, 0), (0, 1), (-1, 0), (0, -1))[k]
            nueva = self.img_original.transpose(
                {1: Image.Transpose.ROTATE_270, 2: Image.Transpose.ROTATE_180,
                 3: Image.Transpose.ROTATE_90}[k])
        else:
            th = math.radians(ang)
            c, sn = math.cos(th), math.sin(th)
            nueva = self.img_original.rotate(-ang, expand=True, resample=Image.BICUBIC,
                                             fillcolor=(0, 0, 0))
        nw, nh = nueva.size
        cx, cy, ncx, ncy = w / 2, h / 2, nw / 2, nh / 2

        def T(p):
            x, y = p[0] - cx, p[1] - cy
            return (ncx + x * c - y * sn, ncy + x * sn + y * c)

        if es90:
            self.points[:] = [T(p) for p in self.points]
            for f in self.formas_guardadas:
                f["p0"] = T(f["p0"])
                f["p1"] = T(f["p1"])
            for tz in self.trazos_guardados:
                tz["puntos"] = [T(p) for p in tz["puntos"]]
            for dz in self.dibujos_guardados:           # los dibujos giran con la imagen
                if dz.get("p0") is not None:
                    dz["p0"] = T(dz["p0"])
                    dz["p1"] = T(dz["p1"])
                    dz["giro"] = (int(dz.get("giro", 0)) + k) % 4
                if dz.get("puntos"):
                    dz["puntos"] = [T(p) for p in dz["puntos"]]
            for tx in self.textos_interactivos:
                tx["pos"] = T(tx["pos"])
            self.detecciones_auto[:] = [
                (*T((d[0], d[1])), d[2],
                 ([T(p) for p in d[3]] if len(d) > 3 and d[3] else (d[3] if len(d) > 3 else None)),
                 *d[4:]) for d in self.detecciones_auto]
        else:
            self.points.clear()
            self.formas_guardadas.clear()
            self.trazos_guardados.clear()
            self.dibujos_guardados.clear()
            self.textos_interactivos.clear()
            self.detecciones_auto.clear()
        self.temp_punto_inicio = None
        self.forma_sel_idx = None
        self.dibujo_sel_idx = None
        self.texto_seleccionado_idx = None
        self.roi_auto = None
        if getattr(self, "_tab_activa", None) in self._tabs:
            self._tabs[self._tab_activa]["roi_auto"] = None
        self.img_original = nueva
        _tid = getattr(self, "_tab_activa", None)
        if _tid in self._tabs:
            self._tabs[_tid]["img_original"] = nueva
        self._cache_gris = None
        self._cache_filtros = None
        self.aplicar_filtros()      # regenera la imagen filtrada con brillo/contraste/color actuales
        self._ajustar_a_ventana()

    def rotar_personalizado(self):
        if not self.img_original:
            self._aviso_sin_imagen()
            return
        ang = simpledialog.askfloat(
            "Rotar" if self.idioma == "ES" else "Rotate",
            "Ángulo en grados (positivo = sentido horario):" if self.idioma == "ES"
            else "Angle in degrees (positive = clockwise):",
            parent=self.root, minvalue=-360.0, maxvalue=360.0)
        if ang is None:
            return
        self.rotar_imagen(ang)

    def ventana_color(self):
        if not self.img_original:
            self._aviso_sin_imagen()
            return
        win = getattr(self, "_win_color", None)
        if win is not None and win.winfo_exists():
            win.lift()
            return
        es = self.idioma == "ES"
        win = ctk.CTkToplevel(self.root)
        self._win_color = win
        win.title("Color")
        win.geometry("300x230")
        win.after(200, win.lift)
        ctk.CTkLabel(win, text="Saturación" if es else "Saturation",
                     text_color="#e0e0e0").pack(pady=(16, 2))
        ctk.CTkSlider(win, from_=0.0, to=3.0, variable=self.color_val,
                      command=lambda x: self.aplicar_filtros(),
                      button_color="#39FF14", progress_color="#1e4d8c").pack(fill="x", padx=20, pady=4)
        ctk.CTkCheckBox(win, text=self.textos[self.idioma]["gris"], variable=self.es_gris,
                        command=self.aplicar_filtros, text_color="#e0e0e0",
                        fg_color="#1e4d8c", checkmark_color="white").pack(pady=12)

        def _restablecer():
            self.color_val.set(1.0)
            self.es_gris.set(False)
            self.aplicar_filtros()
        ctk.CTkButton(win, text="Restablecer" if es else "Reset", command=_restablecer,
                      fg_color="#1e4d8c", hover_color="#2563ab", corner_radius=8).pack(pady=6)

    def info_imagen(self):
        if not self.img_original:
            self._aviso_sin_imagen()
            return
        es = self.idioma == "ES"
        ruta = self.ruta_imagen_actual or ""
        w, h = self.img_original.size
        try:
            peso = f"{os.path.getsize(ruta) / 1024:.1f} KB" if ruta and os.path.isfile(ruta) else "—"
        except Exception:
            peso = "—"
        n_trazos = (len(self.formas_guardadas) + len(self.trazos_guardados)
                    + len(self.textos_interactivos))
        lineas = [
            f"{'Archivo' if es else 'File'}: {os.path.basename(ruta) or '—'}",
            f"{'Ruta' if es else 'Path'}: {ruta or '—'}",
            f"{'Dimensiones' if es else 'Size'}: {w} × {h} px",
            f"{'Modo' if es else 'Mode'}: {self.img_original.mode}",
            f"{'Peso en disco' if es else 'File size'}: {peso}",
            f"Zoom: {self._pct_zoom()}",
            f"{'Escala' if es else 'Scale'}: {self.pixel_ratio:g} {self.unidad_actual.get()}/px",
            f"{'Trazos / formas / textos' if es else 'Traces / shapes / texts'}: {n_trazos}",
            f"{'Mediciones guardadas' if es else 'Saved measurements'}: {len(self.historial)}",
        ]
        messagebox.showinfo("Información de la imagen" if es else "Image information",
                            "\n".join(lineas))

    def duplicar_con_trazos(self):
        """Abre una pestaña nueva con una copia de la imagen y de sus trazos."""
        if not self.img_original:
            self._aviso_sin_imagen()
            return
        import copy as _copy
        self._guardar_tab_actual()
        src = self._tabs[self._tab_activa]
        base = os.path.basename(src.get("ruta") or "") or "Imagen"
        nid = self._crear_nueva_pestaña(ruta="")
        dst = self._tabs[nid]
        dst["img_original"] = src["img_original"].copy()
        dst["img_filtrada"] = (src["img_filtrada"] or src["img_original"]).copy()
        dst["ruta"] = src.get("ruta", "")
        dst["points"] = _copy.deepcopy(src.get("points", []))
        dst["formas"] = _copy.deepcopy(src.get("formas", []))
        dst["trazos"] = _copy.deepcopy(src.get("trazos", []))
        dst["dibujos"] = _copy.deepcopy(src.get("dibujos", []))
        dst["textos_interactivos"] = _copy.deepcopy(src.get("textos_interactivos", []))
        dst["pixel_ratio"] = src.get("pixel_ratio", 1.0)
        dst["unidad"] = src.get("unidad")
        dst["zoom"] = src.get("zoom", 1.0)
        dst["zoom_auto"] = True
        try:
            idx = self.notebook_imgs.index(dst["frame"])
            self.notebook_imgs.tab(idx, text=f"{base} ({'copia' if self.idioma == 'ES' else 'copy'})")
        except Exception:
            pass
        self._activar_tab(nid)
        self._ajustar_a_ventana()

    def toggle_ajustes_imagen(self):
        if self.img_settings_popup:
            self.img_settings_popup.destroy()
            self.img_settings_popup = None
            return
        self.img_settings_popup = ctk.CTkToplevel(self.root)
        self.img_settings_popup.title("Configuración de Imagen")
        self.img_settings_popup.geometry("300x480")
        self.img_settings_popup.after(200, self.img_settings_popup.lift)
        self.img_settings_popup.protocol("WM_DELETE_WINDOW",
            lambda: [self.img_settings_popup.destroy(),
                     setattr(self, 'img_settings_popup', None)])
        ctk.CTkLabel(self.img_settings_popup, text="Ajustes Básicos",
                     font=ctk.CTkFont("Arial", 12, "bold"),
                     text_color="#93c5fd").pack(pady=12)
        ctk.CTkLabel(self.img_settings_popup, text="Brillo",
                     text_color="#e0e0e0").pack()
        ctk.CTkSlider(self.img_settings_popup, from_=0.1, to=3.0,
                      variable=self.brillo_val,
                      command=lambda x: self.aplicar_filtros(),
                      button_color="#39FF14",
                      progress_color="#1e4d8c").pack(fill="x", padx=20, pady=4)
        ctk.CTkLabel(self.img_settings_popup, text="Contraste",
                     text_color="#e0e0e0").pack()
        ctk.CTkSlider(self.img_settings_popup, from_=0.1, to=3.0,
                      variable=self.contraste_val,
                      command=lambda x: self.aplicar_filtros(),
                      button_color="#39FF14",
                      progress_color="#1e4d8c").pack(fill="x", padx=20, pady=4)
        ctk.CTkCheckBox(self.img_settings_popup, text="Escala de Grises",
                         variable=self.es_gris,
                         command=self.aplicar_filtros,
                         text_color="#e0e0e0",
                         fg_color="#1e4d8c",
                         checkmark_color="white").pack(pady=10)
        ctk.CTkFrame(self.img_settings_popup, height=2,
                      fg_color="#334155").pack(fill="x", pady=8)
        ctk.CTkLabel(self.img_settings_popup, text="Herramientas TEM 3D",
                     font=ctk.CTkFont("Arial", 11, "bold"),
                     text_color="#39FF14").pack()
        ctk.CTkButton(self.img_settings_popup,
                       text="📈 Generar Mapa Espesor (1 Foto)",
                       command=self.generar_mapa_espesor_3d,
                       fg_color="#1e4d8c", hover_color="#2563ab",
                       corner_radius=8).pack(fill="x", padx=20, pady=5)
        ctk.CTkButton(self.img_settings_popup,
                       text="🧊 Reconstrucción (Tilt Series)",
                       command=self.reconstruccion_3d_tomografica,
                       fg_color="#1e4d8c", hover_color="#2563ab",
                       corner_radius=8).pack(fill="x", padx=20, pady=5)
        ctk.CTkFrame(self.img_settings_popup, height=2,
                      fg_color="#334155").pack(fill="x", pady=8)
        ctk.CTkLabel(self.img_settings_popup, text="Análisis Científico",
                     font=ctk.CTkFont("Arial", 11, "bold"),
                     text_color="#39FF14").pack()
        ctk.CTkButton(self.img_settings_popup,
                       text="🕳️ Análisis de Porosidad",
                       command=self.analizar_porosidad,
                       fg_color="#7c3aed", hover_color="#6d28d9",
                       corner_radius=8).pack(fill="x", padx=20, pady=5)
        ctk.CTkButton(self.img_settings_popup,
                       text="📦 Procesamiento por Lotes (Batch)",
                       command=self.abrir_batch_processing,
                       fg_color="#b45309", hover_color="#92400e",
                       corner_radius=8).pack(fill="x", padx=20, pady=5)
        ctk.CTkButton(self.img_settings_popup,
                       text="🎯 Benchmark de Validación",
                       command=self.ejecutar_benchmark_validacion,
                       fg_color="#0f766e", hover_color="#0d5d57",
                       corner_radius=8).pack(fill="x", padx=20, pady=5)

    def aplicar_filtros(self):
        if not self.img_original:
            return
        try:
            res = self.img_original.copy()
            if self.es_gris.get():
                res = ImageOps.grayscale(res).convert("RGB")
            res = ImageEnhance.Color(res).enhance(self.color_val.get())
            res = ImageEnhance.Brightness(res).enhance(self.brillo_val.get())
            res = ImageEnhance.Contrast(res).enhance(self.contraste_val.get())
            self.img_filtrada = res
            # PUNTO 8: Invalidar caché al cambiar filtros
            self._cache_gris = None
            self._cache_filtros = None
            self.update_view()
        except Exception as e:
            print(f"[aplicar_filtros] {e}")
            messagebox.showerror("Error - Filtros", str(e))

    def _abrir_imagen_ruta(self, path):
        """Abre una imagen directamente desde ruta (usado por historial/menu)."""
        if not path or not os.path.isfile(path):
            return
        try:
            if self.img_original is not None:
                self._guardar_tab_actual()
                self._crear_nueva_pestaña(ruta=path)
                tab_id = self._tab_activa
            else:
                tab_id = self._tab_activa
                frame = self._tabs[tab_id]["frame"]
                idx = self.notebook_imgs.index(frame)
                self.notebook_imgs.tab(idx, text=os.path.basename(path))
            img = Image.open(path).convert("RGB")
            MAX_DIM = 4000
            if img.width > MAX_DIM or img.height > MAX_DIM:
                img.thumbnail((MAX_DIM, MAX_DIM), Image.LANCZOS)
            self._tabs[tab_id]["img_original"] = img
            self._tabs[tab_id]["img_filtrada"] = img.copy()
            self._tabs[tab_id]["ruta"] = path
            self._tabs[tab_id]["historial"] = []
            self._tabs[tab_id]["points"] = []
            self._tabs[tab_id]["zoom"] = 1.0
            self._cache_gris = None
            self._cache_ruta = ""
            self._cache_filtros = None
            self._activar_tab(tab_id)
            self._ajustar_a_ventana()
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir la imagen:\n{e}")

    def load_image(self):
        path = filedialog.askopenfilename(filetypes=[("Imágenes", "*.jpg *.jpeg *.png *.tif *.tiff *.bmp *.webp *.gif *.ico *.JPG *.JPEG *.PNG *.TIF *.TIFF *.BMP"), ("Todos los archivos", "*.*")])
        if not path:
            return
        try:
            # Si la pestaña actual ya tiene imagen, crear una nueva
            if self.img_original is not None:
                self._guardar_tab_actual()
                self._crear_nueva_pestaña(ruta=path)
                tab_id = self._tab_activa
            else:
                tab_id = self._tab_activa
                # Actualizar nombre de la pestaña
                frame = self._tabs[tab_id]["frame"]
                idx = self.notebook_imgs.index(frame)
                self.notebook_imgs.tab(idx, text=os.path.basename(path))

            img = Image.open(path).convert("RGB")
            # CORRECCIÓN: limitar resolución máxima para evitar congelamiento de UI
            MAX_DIM = 4000
            if img.width > MAX_DIM or img.height > MAX_DIM:
                img.thumbnail((MAX_DIM, MAX_DIM), Image.LANCZOS)
                messagebox.showinfo(
                    "NANOSYSTEM",
                    f"Imagen reducida a {img.width}×{img.height}px para mantener rendimiento.\n"
                    "La imagen original no fue modificada en disco."
                )
            self._tabs[tab_id]["img_original"] = img
            self._tabs[tab_id]["img_filtrada"] = img.copy()
            self._tabs[tab_id]["ruta"] = path
            self._tabs[tab_id]["historial"] = []
            self._tabs[tab_id]["points"] = []
            self._tabs[tab_id]["zoom"] = 1.0
            # Invalidar caché
            self._cache_gris = None
            self._cache_ruta = ""
            self._cache_filtros = None  # PUNTO 8
            self._activar_tab(tab_id)
            self.solicitar_info_muestra()
            self._ajustar_a_ventana()
        except Exception as e:
            print(f"[load_image] {e}")
            messagebox.showerror("Error al cargar imagen", str(e))

    def aplicar_colores_tema(self):
        if self.tema_oscuro:
            ctk.set_appearance_mode("dark")
            bg_canvas = "#0d0d1a"
            self.toolbar.configure(fg_color="#16213e")
            self.side_panel.configure(fg_color="#0f3460")
        else:
            ctk.set_appearance_mode("light")
            bg_canvas = "#d0d8e8"
            self.toolbar.configure(fg_color="#dde3ec")
            self.side_panel.configure(fg_color="#c5cfe0")
        self.root.configure(fg_color=bg_canvas)
        self.canvas.configure(bg=bg_canvas)

    def toggle_tema(self):
        self.tema_oscuro = not self.tema_oscuro
        self.aplicar_colores_tema()

    # ─────────────────────────────────────────────
    #  DISTRIBUCIÓN
    # ─────────────────────────────────────────────
    def menu_distribucion(self):
        if not self.historial:
            return
        try:
            areas = [float(r[2]) for r in self.historial]
            u = self.unidad_actual.get()
            media = statistics.mean(areas)
            desv = statistics.stdev(areas) if len(areas) >= 2 else 0

            # ── Percentiles científicos D10/D50/D90 ─────────────────────
            areas_ordenadas = sorted(areas)
            d10 = float(np.percentile(areas_ordenadas, 10))
            d50 = float(np.percentile(areas_ordenadas, 50))
            d90 = float(np.percentile(areas_ordenadas, 90))
            # Span — métrica estándar de dispersión en caracterización de partículas
            span = (d90 - d10) / d50 if d50 > 0 else 0

            fig, axes = plt.subplots(2, 2, figsize=(13, 9))
            fig.suptitle(f"Análisis de Tamaño de Partícula — {self.nombre_muestra_actual.get()}",
                        fontsize=14, fontweight='bold')

            # ── Panel 1: Histograma con σ y D-values ────────────────────
            n, bins, patches = axes[0, 0].hist(areas, bins='auto', color='skyblue',
                                             edgecolor='black', alpha=0.85)
            axes[0, 0].axvline(media, color='red', linestyle='--', linewidth=1.5,
                            label=f"Media: {media:.2f}")
            axes[0, 0].axvline(d50, color='green', linestyle='-', linewidth=1.5,
                            label=f"D50: {d50:.2f}")
            if desv > 0:
                axes[0, 0].axvline(media + desv, color='orange', linestyle=':', linewidth=1,
                                label=f"+1σ")
                axes[0, 0].axvline(media - desv, color='orange', linestyle=':', linewidth=1,
                                label=f"-1σ")
            axes[0, 0].set_title("Histograma de Frecuencia")
            axes[0, 0].set_xlabel(f"Área ({u}²)")
            axes[0, 0].set_ylabel("Frecuencia")
            axes[0, 0].legend(fontsize=8)

            # ── Panel 2: Distribución acumulada (curva D10/D50/D90) ─────
            n_acum = len(areas_ordenadas)
            y_acum = np.arange(1, n_acum + 1) / n_acum * 100
            axes[0, 1].plot(areas_ordenadas, y_acum, color='darkblue', linewidth=1.8)
            axes[0, 1].axhline(10, color='gray', linestyle=':', linewidth=0.8)
            axes[0, 1].axhline(50, color='gray', linestyle=':', linewidth=0.8)
            axes[0, 1].axhline(90, color='gray', linestyle=':', linewidth=0.8)
            for d_val, d_pct, color in [(d10, 10, 'purple'), (d50, 50, 'green'), (d90, 90, 'darkorange')]:
                axes[0, 1].plot(d_val, d_pct, 'o', color=color, markersize=8)
                axes[0, 1].annotate(f"D{d_pct}={d_val:.1f}",
                                    (d_val, d_pct), textcoords="offset points",
                                    xytext=(8, -4), fontsize=8, color=color, fontweight='bold')
            axes[0, 1].set_title("Distribución Acumulada (% Pasante)")
            axes[0, 1].set_xlabel(f"Área ({u}²)")
            axes[0, 1].set_ylabel("% Acumulado")
            axes[0, 1].set_ylim(0, 102)

            # ── Panel 3: Log-Normal ──────────────────────────────────────
            log_areas = np.log(np.array(areas) + 1e-9)
            axes[1, 0].hist(log_areas, bins='auto', color='salmon', edgecolor='black', alpha=0.85)
            axes[1, 0].set_title("Distribución Log-Normal")
            axes[1, 0].set_xlabel(f"ln(Área) ({u}²)")
            axes[1, 0].set_ylabel("Frecuencia")

            # ── Panel 4: Tabla resumen de percentiles ────────────────────
            axes[1, 1].axis('off')
            tabla_txt = (
                f"RESUMEN ESTADÍSTICO\n"
                f"{'─'*32}\n"
                f"N (partículas):      {len(areas)}\n"
                f"Media:                {media:.3f} {u}²\n"
                f"Desv. estándar:       {desv:.3f}\n"
                f"CV:                   {(desv/media*100 if media>0 else 0):.1f}%\n"
                f"{'─'*32}\n"
                f"D10:                  {d10:.3f} {u}²\n"
                f"D50 (mediana):        {d50:.3f} {u}²\n"
                f"D90:                  {d90:.3f} {u}²\n"
                f"Span [(D90-D10)/D50]: {span:.3f}\n"
                f"{'─'*32}\n"
                f"Mínimo:               {min(areas):.3f} {u}²\n"
                f"Máximo:               {max(areas):.3f} {u}²"
            )
            axes[1, 1].text(0.05, 0.95, tabla_txt, transform=axes[1, 1].transAxes,
                            fontsize=10.5, verticalalignment='top',
                            fontfamily='monospace',
                            bbox=dict(facecolor='#f0f8ff', edgecolor='gray', boxstyle='round,pad=0.6'))

            plt.tight_layout(rect=[0, 0, 1, 0.96])
            plt.show()
        except Exception as e:
            print(f"[menu_distribucion] {e}")
            messagebox.showerror("Error - Distribución", str(e))

    def cambiar_idioma(self, nuevo):
        self.idioma = "ES" if nuevo == "Español" else "EN"
        self._refrescar_idioma_ui()
        # Si la ventana de Ajustes sigue abierta, la reconstruye ya traducida
        win = getattr(self, "_ajustes_win_ref", None)
        if win is not None and win.winfo_exists():
            win.destroy()
            self.ventana_ajustes()

    def _refrescar_idioma_ui(self):
        """SOLUCIÓN: aplica el idioma seleccionado a TODA la interfaz ya
        construida (antes solo cambiaba self.idioma sin tocar ningún
        widget). Recorre el registro self._i18n_botones armado en
        setup_ui y actualiza el texto de cada botón/menú/etiqueta/casilla,
        además del título de la ventana, los encabezados de la tabla y el
        contador de mediciones."""
        t = self.textos[self.idioma]
        self.root.title(t["titulo"])
        for entrada in getattr(self, "_i18n_botones", []):
            tipo = entrada[0]
            try:
                if tipo == "btn":
                    _, widget, key = entrada
                    widget.configure(text=t[key])
                elif tipo == "lbl":
                    _, widget, key = entrada
                    widget.configure(text=t[key])
                elif tipo == "chk":
                    _, widget, key = entrada
                    widget.configure(text=t[key])
                elif tipo == "menubtn":
                    _, widget, key = entrada
                    widget.config(text=t[key])
                elif tipo == "menuitem":
                    _, menu_widget, idx, key = entrada
                    menu_widget.entryconfig(idx, label=t[key])
            except Exception as e:
                print(f"[idioma] no se pudo traducir {entrada}: {e}")
        # Encabezados de la tabla de resultados
        if hasattr(self, "tree") and hasattr(self, "_tree_col_keys"):
            for col, key in self._tree_col_keys.items():
                try:
                    self.tree.heading(col, text=t[key])
                except Exception:
                    pass
        # Contador de mediciones (conserva el número actual)
        if hasattr(self, "lbl_contador_mediciones"):
            total = len(self.historial) if hasattr(self, "historial") else 0
            self.lbl_contador_mediciones.configure(text=f"{t['mediciones_prefijo']}: {total}")


    # ─────────────────────────────────────────────
    #  EXPORTAR JSON
    # ─────────────────────────────────────────────
    def exportar_json_reproducibilidad(self):
        if not self.historial:
            messagebox.showwarning("HJ", "No hay mediciones para exportar.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".json",
            filetypes=[("JSON", "*.json")],
            initialfile=f"NANOSYSTEM_{self.nombre_muestra_actual.get()}_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
        )
        if not path:
            return
        try:
            datos = {
                "version_programa": VERSION_PROGRAMA,
                "fecha_analisis": datetime.datetime.now().isoformat(),
                "muestra": {
                    "nombre": self.nombre_muestra_actual.get(),
                    "descripcion": self.desc_muestra_actual.get()
                },
                "imagen": {
                    "ruta": self.ruta_imagen_actual,
                    "nombre_archivo": os.path.basename(self.ruta_imagen_actual)
                },
                "escala": {
                    "pixel_ratio": self.pixel_ratio,
                    "unidad": self.unidad_actual.get(),
                    "descripcion": f"1 px = {self.pixel_ratio:.6f} {self.unidad_actual.get()}"
                },
                "filtros_aplicados": {
                    "brillo": round(self.brillo_val.get(), 3),
                    "contraste": round(self.contraste_val.get(), 3),
                    "escala_grises": self.es_gris.get()
                },
                "deteccion": {
                    "metodo": self.metodo_deteccion.get()
                },
                "estadisticas": self._calcular_estadisticas_completas(),
                "resultados": [
                    {"id": r[0], "nombre": r[1], "area": r[2], "perimetro": r[3], "unidad": r[4]}
                    for r in self.historial
                ]
            }
            with open(path, 'w', encoding='utf-8') as f:
                json.dump(datos, f, ensure_ascii=False, indent=4)
            messagebox.showinfo("NANOSYSTEM", f"JSON exportado:\n{os.path.basename(path)}")
        except Exception as e:
            print(f"[exportar_json] {e}")
            messagebox.showerror("Error - Exportar JSON", str(e))

    def _calcular_estadisticas_completas(self):
        if not self.historial:
            return {}
        try:
            areas = [float(r[2]) for r in self.historial]
            media = statistics.mean(areas)
            resultado = {
                "n": len(areas),
                "media": round(media, 6),
                "minimo": round(min(areas), 6),
                "maximo": round(max(areas), 6),
                "rango": round(max(areas) - min(areas), 6)
            }
            if len(areas) >= 2:
                desv = statistics.stdev(areas)
                resultado["desviacion_std"] = round(desv, 6)
                resultado["coeficiente_variacion_pct"] = round(desv / media * 100, 3)
                resultado["mediana"] = round(statistics.median(areas), 6)
            return resultado
        except Exception as e:
            print(f"[estadisticas_completas] {e}")
            return {}

    # ─────────────────────────────────────────────
    #  EXPORTAR EXCEL
    # ─────────────────────────────────────────────
    def exportar_excel(self):
        if not self.historial:
            messagebox.showwarning("HJ", "No hay datos para exportar.")
            return
        if not EXCEL_DISPONIBLE:
            messagebox.showerror("Error", "Instala openpyxl:\npip install openpyxl")
            return
        import openpyxl as _ox
        from openpyxl.styles import Font as _F, PatternFill as _PF, Alignment as _AL
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"NANOSYSTEM_{self.nombre_muestra_actual.get()}.xlsx"
        )
        if not path:
            return
        try:
            wb = _ox.Workbook()
            ws = wb.active
            ws.title = "Resultados"
            ws['A1'] = "NANOSYSTEM - Reporte de Análisis"
            ws['A1'].font = _F(bold=True, size=14, color="00FF00")
            ws['A2'] = f"Muestra: {self.nombre_muestra_actual.get()}"
            ws['A3'] = f"Fecha: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
            ws['A4'] = f"Versión: {VERSION_PROGRAMA}"
            ws['A5'] = f"Escala: 1px = {self.pixel_ratio:.4f} {self.unidad_actual.get()}"
            ws['A6'] = f"Método: {self.metodo_deteccion.get()}"
            headers = ["ID", "Nombre", "Área", "Perímetro", "Unidad"]
            fill_h = _PF(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
            for col, h in enumerate(headers, 1):
                cell = ws.cell(row=8, column=col, value=h)
                cell.font = _F(bold=True, color="FFFFFF")
                cell.fill = fill_h
                cell.alignment = _AL(horizontal="center")
            fill_p = _PF(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
            for fi, row in enumerate(self.historial, 9):
                for col, val in enumerate(row, 1):
                    cell = ws.cell(row=fi, column=col, value=val)
                    cell.alignment = _AL(horizontal="center")
                    if fi % 2 == 0:
                        cell.fill = fill_p
            stats = self._calcular_estadisticas_completas()
            fs = len(self.historial) + 10
            ws.cell(row=fs, column=1, value="ESTADÍSTICAS").font = _F(bold=True)
            for key, val in stats.items():
                fs += 1
                ws.cell(row=fs, column=1, value=key)
                ws.cell(row=fs, column=2, value=val)
            for col in ws.columns:
                max_len = max((len(str(c.value)) for c in col if c.value), default=10)
                ws.column_dimensions[col[0].column_letter].width = max_len + 4
            wb.save(path)
            messagebox.showinfo("NANOSYSTEM", f"Excel exportado:\n{os.path.basename(path)}")
        except Exception as e:
            print(f"[exportar_excel] {e}")
            messagebox.showerror("Error - Excel", str(e))

    # ─────────────────────────────────────────────
    #  EXPORTAR PDF
    # ─────────────────────────────────────────────
    def exportar_pdf_reporte(self):
        if not self.historial:
            messagebox.showwarning("HJ", "No hay mediciones para exportar.")
            return
        if not PDF_DISPONIBLE:
            try:
                import subprocess, sys
                subprocess.check_call([sys.executable, "-m", "pip", "install", "reportlab"])
                messagebox.showinfo("PDF", "reportlab instalado correctamente. Intenta exportar de nuevo.")
            except Exception as e:
                messagebox.showerror("Error - PDF", f"No se pudo instalar reportlab automaticamente.\n\nInstala manualmente con:\n  pip install reportlab\n\nDetalle: {e}")
            return
        from reportlab.lib.pagesizes import letter as _letter
        from reportlab.pdfgen import canvas as _pdfcanvas
        from reportlab.lib import colors as _colors
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")],
            initialfile=f"Reporte_NANOSYSTEM_{self.nombre_muestra_actual.get()}.pdf"
        )
        if not path:
            return
        try:
            c = _pdfcanvas.Canvas(path, pagesize=_letter)
            ancho, alto = _letter
            c.setFillColor(_colors.HexColor("#1F4E79"))
            c.rect(0, alto - 70, ancho, 70, fill=True, stroke=False)
            c.setFillColor(_colors.white)
            c.setFont("Helvetica-Bold", 18)
            c.drawString(30, alto - 35, "NANOSYSTEM — Reporte Científico")
            c.setFont("Helvetica", 10)
            c.drawString(30, alto - 55,
                         f"Muestra: {self.nombre_muestra_actual.get()}   |   "
                         f"Fecha: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}   |   "
                         f"v{VERSION_PROGRAMA}")
            y_cursor = alto - 80
            if self.img_filtrada:
                try:
                    import tempfile
                    tmp_img_path = os.path.join(tempfile.gettempdir(), "nanosystem_preview.png")
                    preview = self.img_filtrada.copy()
                    preview.thumbnail((400, 300))
                    preview.save(tmp_img_path)
                    c.drawImage(tmp_img_path, 30, y_cursor - 220, width=400, height=200,
                                preserveAspectRatio=True)
                    y_cursor -= 230
                except Exception:
                    pass
            c.setFillColor(_colors.black)
            c.setFont("Helvetica-Bold", 10)
            c.drawString(30, y_cursor - 15, "Parámetros del análisis:")
            c.setFont("Helvetica", 9)
            c.drawString(30, y_cursor - 30,
                         f"Escala: 1px = {self.pixel_ratio:.4f} {self.unidad_actual.get()}")
            c.drawString(30, y_cursor - 44,
                         f"Brillo: {self.brillo_val.get():.1f}   "
                         f"Contraste: {self.contraste_val.get():.1f}   "
                         f"Grises: {self.es_gris.get()}")
            c.drawString(30, y_cursor - 58,
                         f"Método detección: {self.metodo_deteccion.get()}")
            y_cursor -= 75
            c.setFont("Helvetica-Bold", 10)
            c.drawString(30, y_cursor, "Resultados:")
            y_cursor -= 16
            headers = ["ID", "Nombre", "Área", "Perímetro", "Unidad"]
            col_x = [30, 80, 200, 310, 410]
            c.setFillColor(_colors.HexColor("#1F4E79"))
            c.rect(28, y_cursor - 4, ancho - 56, 16, fill=True, stroke=False)
            c.setFillColor(_colors.white)
            c.setFont("Helvetica-Bold", 9)
            for hx, hd in zip(col_x, headers):
                c.drawString(hx, y_cursor, hd)
            y_cursor -= 16
            c.setFillColor(_colors.black)
            c.setFont("Helvetica", 8)
            for idx, row in enumerate(self.historial):
                if y_cursor < 80:
                    c.showPage()
                    y_cursor = alto - 60
                if idx % 2 == 0:
                    c.setFillColor(_colors.HexColor("#EAF0FB"))
                    c.rect(28, y_cursor - 4, ancho - 56, 14, fill=True, stroke=False)
                    c.setFillColor(_colors.black)
                for cx, val in zip(col_x, row):
                    c.drawString(cx, y_cursor, str(val))
                y_cursor -= 14
            stats = self._calcular_estadisticas_completas()
            y_cursor -= 10
            c.setFont("Helvetica-Bold", 10)
            c.drawString(30, y_cursor, "Estadísticas:")
            y_cursor -= 14
            c.setFont("Helvetica", 9)
            for key, val in stats.items():
                c.drawString(30, y_cursor, f"  {key}: {val}")
                y_cursor -= 13
            # ── Histograma incrustado en el PDF ─────────────────────
            areas = []
            for row in self.historial:
                try:
                    areas.append(float(row[2]))
                except Exception:
                    pass
            if len(areas) >= 2:
                import tempfile
                u = self.unidad_actual.get()
                media_h = statistics.mean(areas)
                desv_h  = statistics.stdev(areas) if len(areas) >= 2 else 0

                fig_h, axes_h = plt.subplots(1, 2, figsize=(8, 3))
                fig_h.suptitle(f"Distribución — {self.nombre_muestra_actual.get()}", fontsize=10)

                n_h, bins_h, _ = axes_h[0].hist(areas, bins='auto',
                                                  color='steelblue', edgecolor='black', alpha=0.85)
                axes_h[0].axvline(media_h, color='red', linestyle='--', linewidth=1.5,
                                   label=f"Media: {media_h:.2f}")
                if desv_h > 0:
                    axes_h[0].axvline(media_h + desv_h, color='orange', linestyle=':', linewidth=1)
                    axes_h[0].axvline(media_h - desv_h, color='orange', linestyle=':', linewidth=1)
                axes_h[0].set_title("Histograma con σ", fontsize=9)
                axes_h[0].set_xlabel(f"Área ({u}²)", fontsize=8)
                axes_h[0].set_ylabel("Frecuencia", fontsize=8)
                axes_h[0].legend(fontsize=7)

                import numpy as _np
                log_areas = _np.log(_np.array(areas) + 1e-9)
                axes_h[1].hist(log_areas, bins='auto', color='salmon', edgecolor='black', alpha=0.85)
                axes_h[1].set_title("Log-Normal", fontsize=9)
                axes_h[1].set_xlabel(f"ln(Área)", fontsize=8)
                axes_h[1].set_ylabel("Frecuencia", fontsize=8)

                plt.tight_layout()
                tmp_hist = tempfile.NamedTemporaryFile(suffix=".png", delete=False)
                fig_h.savefig(tmp_hist.name, dpi=130, bbox_inches="tight")
                plt.close(fig_h)

                # Nueva página para las gráficas
                c.showPage()
                c.setFillColor(_colors.HexColor("#1F4E79"))
                c.rect(0, alto - 50, ancho, 50, fill=True, stroke=False)
                c.setFillColor(_colors.white)
                c.setFont("Helvetica-Bold", 13)
                c.drawString(30, alto - 32, "Gráficas de Distribución")
                c.drawImage(tmp_hist.name, 30, alto - 310, width=ancho - 60, height=240,
                            preserveAspectRatio=True)
                import os as _os
                try:
                    _os.unlink(tmp_hist.name)
                except Exception:
                    pass

            c.setFont("Helvetica-Oblique", 8)
            c.setFillColor(_colors.grey)
            c.drawString(30, 20,
                         f"Generado por NANOSYSTEM v{VERSION_PROGRAMA} — HJ Precision — UP Tapachula")
            c.save()
            messagebox.showinfo("NANOSYSTEM", f"PDF exportado:\n{os.path.basename(path)}")
        except Exception as e:
            print(f"[exportar_pdf] {e}")
            messagebox.showerror("Error - PDF", str(e))


    # ═════════════════════════════════════════════════════════════════
    #  PROYECTOS GUARDABLES (.nsp) — NanoSystem Project
    # ═════════════════════════════════════════════════════════════════

    def guardar_proyecto(self):
        """Guarda TODO el espacio de trabajo en un único archivo .nano:
        todas las pestañas (imagen original, trazos, figuras, dibujos, textos, tabla de
        mediciones, calibración, ajustes de imagen, detecciones, zoom) y los ajustes
        generales. Otro usuario lo abre con NANOSYSTEM y queda tal como se dejó."""
        import zipfile, io
        if not self.img_original:
            messagebox.showwarning("NANOSYSTEM", "Carga una imagen antes de guardar el proyecto.")
            return
        base = (self.nombre_muestra_actual.get() or "sin_nombre").strip() or "sin_nombre"
        path = filedialog.asksaveasfilename(
            defaultextension=NANO_EXT,
            filetypes=[("NANOSYSTEM (.nano)", "*" + NANO_EXT)],
            initialfile=f"Proyecto_{base}{NANO_EXT}")
        if not path:
            return
        if not path.lower().endswith(NANO_EXT):
            path += NANO_EXT
        try:
            self._guardar_tab_actual()
            tmp = path + ".tmp"
            estado_tabs, n_img = [], 0
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
                for tid in self.notebook_imgs.tabs():
                    tab = self._tabs.get(str(tid))
                    if not tab or tab.get("img_original") is None:
                        continue
                    nombre_img = f"imagenes/img_{n_img}.png"
                    buf = io.BytesIO()
                    tab["img_original"].save(buf, format="PNG")
                    z.writestr(nombre_img, buf.getvalue())
                    try:
                        titulo = self.notebook_imgs.tab(str(tid), "text")
                    except Exception:
                        titulo = ""
                    estado_tabs.append(_nano_enc({
                        "imagen": nombre_img,
                        "titulo": titulo,
                        "es_activa": str(tid) == str(self._tab_activa),
                        "ruta": os.path.basename(tab.get("ruta") or ""),
                        "historial": tab.get("historial", []),
                        "formas": tab.get("formas", []),
                        "trazos": tab.get("trazos", []),
                        "dibujos": tab.get("dibujos", []),
                        "textos": tab.get("textos_interactivos", []),
                        "detecciones_auto": tab.get("detecciones_auto", []),
                        "roi_auto": tab.get("roi_auto"),
                        "points": tab.get("points", []),
                        "pixel_ratio": tab.get("pixel_ratio", 1.0),
                        "unidad": tab.get("unidad", "nm"),
                        "zoom": tab.get("zoom", 1.0),
                        "zoom_auto": tab.get("zoom_auto", True),
                        "scroll_x": tab.get("scroll_x", 0.0),
                        "scroll_y": tab.get("scroll_y", 0.0),
                        "nombre_muestra": tab.get("nombre_muestra", ""),
                        "desc_muestra": tab.get("desc_muestra", ""),
                        "metodo": tab.get("metodo", "auto"),
                        "filtros": tab.get("filtros", {"color": 1.0, "brillo": 1.0,
                                                       "contraste": 1.0, "gris": False}),
                    }))
                    n_img += 1
                general = _nano_enc({
                    "mostrar_grid": bool(self.mostrar_grid.get()),
                    "mostrar_barra_escala": bool(self.mostrar_barra_escala.get()),
                    "metodo_deteccion": self.metodo_deteccion.get(),
                    "dib_estilo": self.dib_estilo,
                    "ad_usar_cuadro": bool(self.ad_usar_cuadro.get()) if hasattr(self, "ad_usar_cuadro") else True,
                })
                manifest = {"formato": "NANO", "version_formato": NANO_FORMATO_VERSION,
                            "programa": "NANOSYSTEM", "version_programa": VERSION_PROGRAMA,
                            "fecha": datetime.datetime.now().isoformat(timespec="seconds"),
                            "imagenes": n_img}
                z.writestr("manifest.json", json.dumps(manifest, ensure_ascii=False, indent=2))
                z.writestr("estado.json", json.dumps({"general": general, "pestanas": estado_tabs},
                                                     ensure_ascii=False))
            os.replace(tmp, path)
            messagebox.showinfo("NANOSYSTEM",
                f"Proyecto guardado ({n_img} imagen{'es' if n_img != 1 else ''}):\n{os.path.basename(path)}")
        except Exception as e:
            print(f"[guardar_proyecto] {e}")
            try:
                os.remove(path + ".tmp")
            except Exception:
                pass
            messagebox.showerror("Error - Guardar proyecto", str(e))

    # ══════════════════════════════════════════════════════════════════
    #  BIBLIOTECA — imágenes de referencia (SEM, TEM, Óptico) con su ficha ⓘ.
    #  Es contenido del SOFTWARE (solo lectura para el usuario): el catálogo está en
    #  _BIB_CATALOGO y las imágenes en la carpeta «biblioteca_imagenes» junto al programa.
    # ══════════════════════════════════════════════════════════════════
    _BIB_TIPOS = (("SEM", "SEM"), ("TEM", "TEM"), ("OPT", "Óptico"))
    _BIB_C_BTN, _BIB_C_BTN_HVR, _BIB_C_BTN_TXT = "#1e4d8c", "#2563ab", "#e0e0e0"

    # Una entrada por imagen. Plantilla (copiar, pegar y llenar):
    #   {"id": "sem_001", "tipo": "SEM",            # SEM | TEM | OPT
    #    "archivo": "sem_001.png",                  # archivo dentro de «biblioteca_imagenes»
    #    "nombre": "Nanopartículas de ZnO",
    #    "categoria": "Materiales",                 # Materiales, Médica, Biología, …
    #    "que_es": "Qué es la imagen y qué se observa.",
    #    "muestra": "Qué es la muestra.",
    #    "procedencia": "De dónde fue extraída la muestra.",
    #    "fuente_tipo": "Artículo",                 # Artículo | Doctor/a | Laboratorio | …
    #    "fuente": "Cita del artículo o nombre del doctor que la proporcionó.",
    #    "condiciones": "Aumento, voltaje, escala…", "notas": ""},
    _BIB_CATALOGO = []

    def _biblio_carpeta(self):
        """Carpeta de imágenes: junto al programa (o dentro del paquete si está congelado)."""
        base = getattr(_sys, "_MEIPASS", None) or os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base, "biblioteca_imagenes")

    def _biblio_nombre_tipo(self, code):
        for c, n in self._BIB_TIPOS:
            if c == code:
                return n
        return code

    def _biblio_ruta_img(self, it):
        return os.path.join(self._biblio_carpeta(), it.get("archivo", ""))

    def _biblio_ctkimg(self, it, caja):
        """CTkImage de la imagen de la biblioteca ajustada a 'caja' (ancho, alto)."""
        clave = (it["id"], caja)
        if clave in self._biblio_cache:
            return self._biblio_cache[clave]
        try:
            im = Image.open(self._biblio_ruta_img(it)).convert("RGB")
            im.thumbnail((caja[0] * 2, caja[1] * 2), Image.LANCZOS)
            w, h = im.size
            esc = min(caja[0] / w, caja[1] / h)
            ci = ctk.CTkImage(light_image=im, dark_image=im, size=(max(1, int(w * esc)), max(1, int(h * esc))))
        except Exception as e:
            print(f"[biblioteca] imagen no disponible ({it.get('nombre')}): {e}")
            ci = None
        self._biblio_cache[clave] = ci
        return ci

    def abrir_biblioteca(self):
        """Ventana de la Biblioteca: pestañas SEM / TEM / Óptico con tarjetas de imágenes."""
        w = getattr(self, "_biblio_win", None)
        try:
            if w is not None and w.winfo_exists():
                w.deiconify()
                w.lift()
                return
        except Exception:
            pass
        self._biblio_items = list(self._BIB_CATALOGO)
        self._biblio_cache = {}
        win = ctk.CTkToplevel(self.root)
        self._biblio_win = win
        win.title(self._tr("📚 Biblioteca de imágenes", "📚 Image library"))
        win.geometry("1010x700")
        win.minsize(760, 480)
        win.configure(fg_color="#0a2a50")
        try:
            win.transient(self.root)
        except Exception:
            pass

        barra = ctk.CTkFrame(win, fg_color="#0d3b72", corner_radius=10)
        barra.pack(fill="x", padx=12, pady=(12, 6))
        self._biblio_busq = tk.StringVar()
        self._biblio_cat = tk.StringVar(value=self._tr("Todas", "All"))
        ent = ctk.CTkEntry(barra, textvariable=self._biblio_busq, width=250,
                           placeholder_text=self._tr("🔎 Buscar por nombre, muestra, fuente…",
                                                     "🔎 Search name, sample, source…"))
        ent.pack(side="left", padx=(10, 6), pady=8)
        self._biblio_busq.trace_add("write", lambda *a: self._biblio_pintar())
        cats = sorted({it.get("categoria", "") for it in self._biblio_items if it.get("categoria")})
        cb = ttk.Combobox(barra, textvariable=self._biblio_cat, state="readonly", width=16,
                          values=[self._tr("Todas", "All")] + cats)
        cb.pack(side="left", padx=4)
        cb.bind("<<ComboboxSelected>>", lambda e: self._biblio_pintar())

        self._biblio_tabs = ctk.CTkTabview(win, fg_color="#0d1b2e",
                                           segmented_button_selected_color="#1e4d8c")
        self._biblio_tabs.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        self._biblio_frames = {}
        for code, nombre in self._BIB_TIPOS:
            nm = self._tr(nombre, "Optical" if code == "OPT" else nombre)
            tab = self._biblio_tabs.add(nm)
            sf = ctk.CTkScrollableFrame(tab, fg_color="transparent")
            sf.pack(fill="both", expand=True)
            self._biblio_frames[code] = sf
        self._biblio_pintar()

    def _biblio_filtrados(self, code):
        q = self._biblio_busq.get().strip().lower()
        cat = self._biblio_cat.get()
        todas = cat in ("Todas", "All")
        res = []
        for it in self._biblio_items:
            if it.get("tipo") != code:
                continue
            if not todas and it.get("categoria") != cat:
                continue
            if q:
                txt = " ".join(str(it.get(k, "")) for k in
                               ("nombre", "categoria", "que_es", "muestra", "procedencia",
                                "fuente_tipo", "fuente", "condiciones", "notas")).lower()
                if q not in txt:
                    continue
            res.append(it)
        return res

    def _biblio_pintar(self):
        try:
            if not self._biblio_win.winfo_exists():
                return
        except Exception:
            return
        COLS = 4
        for code, _n in self._BIB_TIPOS:
            sf = self._biblio_frames[code]
            for w in sf.winfo_children():
                w.destroy()
            items = self._biblio_filtrados(code)
            for c in range(COLS):
                sf.grid_columnconfigure(c, weight=1, uniform="bib")
            if not items:
                ctk.CTkLabel(sf, text=self._tr("Próximamente habrá imágenes aquí.",
                                               "Images will be available here soon."),
                             text_color="#93c5fd", font=ctk.CTkFont("Arial", 13)).grid(
                    row=0, column=0, columnspan=COLS, pady=60)
                continue
            for i, it in enumerate(items):
                self._biblio_tarjeta(sf, it).grid(row=i // COLS, column=i % COLS, padx=6, pady=6, sticky="n")

    def _biblio_tarjeta(self, parent, it):
        card = ctk.CTkFrame(parent, fg_color="#0d3b72", corner_radius=10, width=210)
        ci = self._biblio_ctkimg(it, (190, 140))
        lb = ctk.CTkLabel(card, text="" if ci else "🖼️\n(sin imagen)", image=ci, width=190, height=140,
                          text_color="#93c5fd", cursor="hand2")
        lb.pack(padx=8, pady=(8, 4))
        lb.bind("<Button-1>", lambda e, x=it: self._biblio_info(x))
        ctk.CTkLabel(card, text=it.get("nombre", "—"), wraplength=190, justify="left",
                     font=ctk.CTkFont("Arial", 12, "bold"), text_color="white").pack(anchor="w", padx=10)
        ctk.CTkLabel(card, text=it.get("categoria", ""), font=ctk.CTkFont("Arial", 10),
                     text_color="#93c5fd").pack(anchor="w", padx=10)
        fila = ctk.CTkFrame(card, fg_color="transparent")
        fila.pack(fill="x", padx=8, pady=(4, 8))
        ctk.CTkButton(fila, text="ⓘ", width=34, height=30, corner_radius=15, fg_color="#1e4d8c",
                      hover_color="#2563eb", font=ctk.CTkFont("Arial", 16, "bold"),
                      command=lambda x=it: self._biblio_info(x)).pack(side="left")
        ctk.CTkButton(fila, text=self._tr("🔬 Abrir", "🔬 Open"), height=30, fg_color=self._BIB_C_BTN,
                      text_color=self._BIB_C_BTN_TXT, hover_color=self._BIB_C_BTN_HVR,
                      font=ctk.CTkFont("Arial", 11, "bold"),
                      command=lambda x=it: self._biblio_abrir(x)).pack(side="right", fill="x", expand=True,
                                                                        padx=(6, 0))
        return card

    def _biblio_abrir(self, it):
        """Abre la imagen de la biblioteca en una pestaña de trabajo para medirla."""
        ruta = self._biblio_ruta_img(it)
        if not os.path.isfile(ruta):
            messagebox.showerror("Biblioteca", "No se encontró el archivo de la imagen.")
            return
        antes = len(self._tabs)
        self._abrir_imagen_ruta(ruta)
        try:
            if len(self._tabs) >= antes:
                idx = self.notebook_imgs.index(self._tabs[self._tab_activa]["frame"])
                self.notebook_imgs.tab(idx, text=it.get("nombre") or os.path.basename(ruta))
            self.nombre_muestra_actual.set(it.get("nombre", ""))
        except Exception:
            pass

    def _biblio_info(self, it):
        """Ficha de información de la imagen (icono ⓘ)."""
        win = ctk.CTkToplevel(self._biblio_win)
        win.title(it.get("nombre", "Información"))
        win.geometry("900x640")
        win.minsize(700, 460)
        win.configure(fg_color="#0a2a50")
        try:
            win.transient(self._biblio_win)
        except Exception:
            pass
        izq = ctk.CTkFrame(win, fg_color="#0d3b72", corner_radius=10)
        izq.pack(side="left", fill="y", padx=(12, 6), pady=12)
        ci = self._biblio_ctkimg(it, (400, 400))
        ctk.CTkLabel(izq, text="" if ci else "🖼️", image=ci, text_color="#93c5fd").pack(padx=10, pady=10)
        sf = ctk.CTkScrollableFrame(win, fg_color="#0d1b2e")
        sf.pack(side="left", fill="both", expand=True, padx=(6, 12), pady=12)
        ctk.CTkLabel(sf, text="ⓘ  " + it.get("nombre", "—"), font=ctk.CTkFont("Arial", 18, "bold"),
                     text_color="white", wraplength=380, justify="left").pack(anchor="w", padx=8, pady=(6, 10))
        fuente = it.get("fuente", "")
        if it.get("fuente_tipo"):
            fuente = f"{it['fuente_tipo']}: {fuente}" if fuente else it["fuente_tipo"]
        campos = (
            ("Tipo de imagen", self._biblio_nombre_tipo(it.get("tipo", ""))),
            ("Categoría", it.get("categoria", "")),
            ("¿Qué es la imagen?", it.get("que_es", "")),
            ("Muestra", it.get("muestra", "")),
            ("Procedencia de la muestra (de dónde fue extraída)", it.get("procedencia", "")),
            ("Fuente (artículo o quién la proporcionó)", fuente),
            ("Condiciones de captura", it.get("condiciones", "")),
            ("Notas", it.get("notas", "")),
        )
        for tit, val in campos:
            ctk.CTkLabel(sf, text=tit, font=ctk.CTkFont("Arial", 11, "bold"),
                         text_color="#93c5fd").pack(anchor="w", padx=8, pady=(6, 0))
            ctk.CTkLabel(sf, text=val or "—", font=ctk.CTkFont("Arial", 13), text_color="#e0e0e0",
                         wraplength=400, justify="left").pack(anchor="w", padx=8)
        fb = ctk.CTkFrame(sf, fg_color="transparent")
        fb.pack(fill="x", padx=8, pady=14)
        ctk.CTkButton(fb, text="🔬 Abrir para medir", fg_color=self._BIB_C_BTN, text_color=self._BIB_C_BTN_TXT,
                      hover_color=self._BIB_C_BTN_HVR, command=lambda: (win.destroy(), self._biblio_abrir(it))
                      ).pack(side="left")

    def _asociar_nano_windows(self):
        """Registra .nano para el usuario actual (Windows) para abrirlo con doble clic."""
        if os.name != "nt":
            messagebox.showinfo("NANOSYSTEM", "La asociación automática solo está disponible en Windows.\n"
                                              "Puedes abrir el archivo con Archivo ▸ Abrir proyecto.")
            return
        try:
            import winreg
            if getattr(_sys, "frozen", False):
                cmd = f'"{_sys.executable}" "%1"'
            else:
                py = _sys.executable
                pyw = os.path.join(os.path.dirname(py), "pythonw.exe")
                py = pyw if os.path.isfile(pyw) else py
                cmd = f'"{py}" "{os.path.abspath(_sys.argv[0])}" "%1"'
            raiz = r"Software\Classes"
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, raiz + r"\.nano") as k:
                winreg.SetValue(k, "", winreg.REG_SZ, "NANOSYSTEM.Proyecto")
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, raiz + r"\NANOSYSTEM.Proyecto") as k:
                winreg.SetValue(k, "", winreg.REG_SZ, "Proyecto NANOSYSTEM")
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, raiz + r"\NANOSYSTEM.Proyecto\shell\open\command") as k:
                winreg.SetValue(k, "", winreg.REG_SZ, cmd)
            try:
                import ctypes
                ctypes.windll.shell32.SHChangeNotify(0x08000000, 0, None, None)
            except Exception:
                pass
            messagebox.showinfo("NANOSYSTEM", "Listo: los archivos .nano se abrirán con NANOSYSTEM al hacer doble clic.")
        except Exception as e:
            messagebox.showerror("NANOSYSTEM", f"No se pudo asociar el formato:\n{e}")

    def _nano_filtrar(self, img, f):
        """Aplica a la imagen original los ajustes guardados (gris, color, brillo, contraste)."""
        res = img.copy()
        if f.get("gris"):
            res = ImageOps.grayscale(res).convert("RGB")
        res = ImageEnhance.Color(res).enhance(float(f.get("color", 1.0)))
        res = ImageEnhance.Brightness(res).enhance(float(f.get("brillo", 1.0)))
        res = ImageEnhance.Contrast(res).enhance(float(f.get("contraste", 1.0)))
        return res

    def _abrir_nano(self, path):
        """Abre un archivo .nano y restaura todas las pestañas tal como se guardaron."""
        import zipfile, io
        with zipfile.ZipFile(path, "r") as z:
            nombres = set(z.namelist())
            if "manifest.json" not in nombres or "estado.json" not in nombres:
                raise ValueError("El archivo no es un proyecto .nano válido.")
            manifest = json.loads(z.read("manifest.json").decode("utf-8"))
            if int(manifest.get("version_formato", 1)) > NANO_FORMATO_VERSION:
                messagebox.showwarning("NANOSYSTEM",
                    "Este archivo fue creado con una versión más nueva de NANOSYSTEM.\n"
                    "Se abrirá lo que esta versión entiende; actualiza el programa para verlo completo.")
            estado = json.loads(z.read("estado.json").decode("utf-8"))
            general = _nano_dec(estado.get("general", {}))
            pestanas = _nano_dec(estado.get("pestanas", []))
            if not pestanas:
                raise ValueError("El proyecto no contiene imágenes.")
            imagenes = []
            for pst in pestanas:
                with z.open(pst["imagen"]) as fh:
                    imagenes.append(Image.open(io.BytesIO(fh.read())).convert("RGB"))

        tag = os.path.splitext(os.path.basename(path))[0]
        primera = self.img_original is None
        tab_activa_id = None
        for n, (pst, img) in enumerate(zip(pestanas, imagenes)):
            if primera:
                tab_id = self._tab_activa
                primera = False
            else:
                self._guardar_tab_actual()
                self._crear_nueva_pestaña()
                tab_id = self._tab_activa
            f = pst.get("filtros") or {}
            t = self._tabs[tab_id]
            t["img_original"] = img
            t["img_filtrada"] = self._nano_filtrar(img, f)
            t["ruta"] = os.path.join("[nano]", f"{tag}_{n}", pst.get("ruta") or f"imagen_{n + 1}")
            t["historial"] = list(pst.get("historial") or [])
            t["formas"] = list(pst.get("formas") or [])
            t["trazos"] = list(pst.get("trazos") or [])
            t["dibujos"] = [x for x in (_dib_normalizar(dd) for dd in (pst.get("dibujos") or [])) if x]
            t["textos_interactivos"] = list(pst.get("textos") or [])
            t["detecciones_auto"] = list(pst.get("detecciones_auto") or [])
            t["roi_auto"] = pst.get("roi_auto")
            t["points"] = list(pst.get("points") or [])
            t["pixel_ratio"] = pst.get("pixel_ratio", 1.0)
            t["unidad"] = pst.get("unidad", "nm")
            t["zoom"] = pst.get("zoom", 1.0)
            t["zoom_auto"] = bool(pst.get("zoom_auto", True))
            t["scroll_x"] = pst.get("scroll_x", 0.0)
            t["scroll_y"] = pst.get("scroll_y", 0.0)
            t["nombre_muestra"] = pst.get("nombre_muestra", "")
            t["desc_muestra"] = pst.get("desc_muestra", "")
            t["metodo"] = pst.get("metodo", "auto")
            t["filtros"] = {"color": f.get("color", 1.0), "brillo": f.get("brillo", 1.0),
                            "contraste": f.get("contraste", 1.0), "gris": bool(f.get("gris", False))}
            try:
                idx = self.notebook_imgs.index(t["frame"])
                self.notebook_imgs.tab(idx, text=pst.get("titulo") or os.path.basename(t["ruta"]))
            except Exception:
                pass
            if pst.get("es_activa"):
                tab_activa_id = tab_id
            elif tab_activa_id is None and n == len(pestanas) - 1:
                tab_activa_id = tab_id

        # ajustes generales
        try:
            self.mostrar_grid.set(bool(general.get("mostrar_grid", False)))
            self.mostrar_barra_escala.set(bool(general.get("mostrar_barra_escala", False)))
            if general.get("metodo_deteccion"):
                self.metodo_deteccion.set(general["metodo_deteccion"])
            if isinstance(general.get("dib_estilo"), dict):
                self.dib_estilo.update(general["dib_estilo"])
            if hasattr(self, "ad_usar_cuadro") and "ad_usar_cuadro" in general:
                self.ad_usar_cuadro.set(bool(general["ad_usar_cuadro"]))
        except Exception as e:
            print(f"[nano ajustes generales] {e}")

        self._cache_gris = None
        self._cache_ruta = ""
        self._cache_filtros = None
        if tab_activa_id:
            self.notebook_imgs.select(self._tabs[tab_activa_id]["frame"])
            self._activar_tab(tab_activa_id)
        self.update_view()
        if self._tabs[self._tab_activa].get("zoom_auto", True):
            self._ajustar_a_ventana()
        self.actualizar_tabla()
        self.actualizar_stats()

    def cargar_proyecto(self, path=None):
        """Abre un proyecto .nano (o un .nsp antiguo) y restaura el espacio de trabajo."""
        if not path:
            path = filedialog.askopenfilename(
                filetypes=[("NANOSYSTEM (.nano)", "*" + NANO_EXT),
                           ("Proyecto antiguo (.nsp)", "*.nsp"), ("Todos", "*.*")])
        if not path:
            return
        try:
            if path.lower().endswith(".nsp"):
                return self._cargar_nsp(path)
            self._abrir_nano(path)
            messagebox.showinfo("NANOSYSTEM", f"Proyecto abierto:\n{os.path.basename(path)}")
        except Exception as e:
            print(f"[cargar_proyecto] {e}")
            messagebox.showerror("Error - Abrir proyecto", str(e))

    def _cargar_nsp(self, path):
        """Carga un proyecto antiguo .nsp (compatibilidad con versiones anteriores)."""
        try:
            import base64, io
            with open(path, "r", encoding="utf-8") as f:
                proyecto = json.load(f)

            # ── Formato multi-tab (nuevo) ──────────────────────────────────
            if proyecto.get("multi_tab") and proyecto.get("pestanas"):
                pestanas = proyecto["pestanas"]
                primera = True
                tab_activa_id = None
                for pst in pestanas:
                    img_data = base64.b64decode(pst["imagen_b64"])
                    img = Image.open(io.BytesIO(img_data)).convert("RGB")

                    if primera and self.img_original is None:
                        tab_id = self._tab_activa
                        primera = False
                    else:
                        self._guardar_tab_actual()
                        self._crear_nueva_pestaña()
                        tab_id = self._tab_activa

                    self._tabs[tab_id]["img_original"] = img
                    self._tabs[tab_id]["img_filtrada"]  = img.copy()
                    self._tabs[tab_id]["ruta"]          = pst.get("ruta_original", path)
                    self._tabs[tab_id]["historial"]     = pst.get("historial", [])
                    self._tabs[tab_id]["points"]        = []
                    self._tabs[tab_id]["zoom"]          = 1.0
                    self._tabs[tab_id]["nombre_muestra"] = pst.get("nombre_muestra", "")
                    self._tabs[tab_id]["desc_muestra"]  = pst.get("desc_muestra", "")
                    self._tabs[tab_id]["unidad"]        = pst.get("unidad", "nm")
                    self._tabs[tab_id]["pixel_ratio"]   = pst.get("pixel_ratio", 1.0)
                    self._tabs[tab_id]["brillo"]        = pst.get("brillo", 1.0)
                    self._tabs[tab_id]["contraste"]     = pst.get("contraste", 1.0)
                    self._tabs[tab_id]["es_gris"]       = pst.get("es_gris", False)
                    self._tabs[tab_id]["metodo"]        = pst.get("metodo", "auto")

                    textos = []
                    for txt in pst.get("textos", []):
                        textos.append({
                            "contenido": txt.get("contenido", ""),
                            "x": txt.get("x", 0), "y": txt.get("y", 0),
                            "fuente": txt.get("fuente", "Arial"),
                            "tamano": txt.get("tamano", 14),
                            "color":  txt.get("color", "#ffffff"),
                            "id_canvas": None,
                        })
                    self._tabs[tab_id]["textos_interactivos"] = textos
                    self._tabs[tab_id]["dibujos"] = [x for x in (_dib_normalizar(dd) for dd in pst.get("dibujos", [])) if x]

                    nombre_tab = os.path.basename(pst.get("ruta_original", path) or path)
                    frame = self._tabs[tab_id]["frame"]
                    idx   = self.notebook_imgs.index(frame)
                    self.notebook_imgs.tab(idx, text=f"📁 {nombre_tab}")

                    if pst.get("es_activa"):
                        tab_activa_id = tab_id

                # Activar la pestaña que estaba activa al guardar
                if tab_activa_id:
                    self._activar_tab(tab_activa_id)

            else:
                # ── Formato v1 (pestaña única) — compatibilidad hacia atrás ──
                img_data = base64.b64decode(proyecto["imagen_b64"])
                img = Image.open(io.BytesIO(img_data)).convert("RGB")

                if self.img_original is not None:
                    self._guardar_tab_actual()
                    self._crear_nueva_pestaña()

                tab_id = self._tab_activa
                self._tabs[tab_id]["img_original"] = img
                self._tabs[tab_id]["img_filtrada"]  = img.copy()
                self._tabs[tab_id]["ruta"]          = proyecto.get("ruta_original", path)
                self._tabs[tab_id]["historial"]     = proyecto.get("historial", [])
                self._tabs[tab_id]["points"]        = []
                self._tabs[tab_id]["zoom"]          = 1.0

                self._activar_tab(tab_id)

                self.nombre_muestra_actual.set(proyecto.get("nombre_muestra", ""))
                self.desc_muestra_actual.set(proyecto.get("desc_muestra", ""))
                self.unidad_actual.set(proyecto.get("unidad", "nm"))
                self.pixel_ratio = proyecto.get("pixel_ratio", 1.0)
                self.brillo_val.set(proyecto.get("brillo", 1.0))
                self.contraste_val.set(proyecto.get("contraste", 1.0))
                self.es_gris.set(proyecto.get("es_gris", False))
                self.metodo_deteccion.set(proyecto.get("metodo", "auto"))

                self.textos_interactivos = []
                for txt in proyecto.get("textos", []):
                    self.textos_interactivos.append({
                        "contenido": txt.get("contenido", ""),
                        "x": txt.get("x", 0), "y": txt.get("y", 0),
                        "fuente": txt.get("fuente", "Arial"),
                        "tamano": txt.get("tamano", 14),
                        "color":  txt.get("color", "#ffffff"),
                        "id_canvas": None,
                    })

                nombre_tab = os.path.basename(path).replace(".nsp", "")
                frame = self._tabs[tab_id]["frame"]
                idx   = self.notebook_imgs.index(frame)
                self.notebook_imgs.tab(idx, text=f"📁 {nombre_tab}")

            self._cache_gris    = None
            self._cache_ruta    = ""
            self._cache_filtros = None
            self.aplicar_filtros()
            self._ajustar_a_ventana()
            self.actualizar_tabla()
            self.actualizar_stats()

            messagebox.showinfo("NANOSYSTEM", f"Proyecto cargado:\n{os.path.basename(path)}")
        except Exception as e:
            print(f"[cargar_proyecto] {e}")
            messagebox.showerror("Error - Cargar Proyecto", str(e))

    # ═════════════════════════════════════════════════════════════════
    #  ASISTENTE IA — OLLAMA MEJORADO v2
    #  · Normalización de texto
    #  · Detección de palabras clave
    #  · Respuestas variables
    #  · Conocimiento científico completo
    #  · Streaming para respuesta más rápida
    # ═════════════════════════════════════════════════════════════════

    def _ia_contexto_workspace(self):
        """Genera resumen del workspace CON analisis cientifico automatico."""
        try:
            import statistics as _st

            # ── Imagen ──────────────────────────────────────────────
            if self.img_original:
                w, h = self.img_original.size
                ruta_corta = os.path.basename(self.ruta_imagen_actual) if self.ruta_imagen_actual else "Sin nombre"
                info_img = (f"Imagen cargada: SI — '{ruta_corta}' ({w}x{h} px)\n"
                            f"  Zoom: {self.zoom_porcentaje.get()}  "
                            f"Brillo: {self.brillo_val.get():.1f}  "
                            f"Contraste: {self.contraste_val.get():.1f}  "
                            f"Grises: {'Si' if self.es_gris.get() else 'No'}")
            else:
                info_img = "Imagen cargada: NO — El usuario aun no ha cargado ninguna imagen."

            # ── Escala ──────────────────────────────────────────────
            u = self.unidad_actual.get()
            if self.pixel_ratio != 1.0:
                info_escala = (f"Escala calibrada: SI — 1 px = {self.pixel_ratio:.6f} {u}  "
                               f"(unidad: {u})")
            else:
                info_escala = f"Escala calibrada: NO — medidas en pixeles (sin calibrar)"

            # ── Herramienta activa ───────────────────────────────────
            pts_txt = (f"{len(self.points)} punto(s) en lienzo"
                       if self.points else "Sin puntos trazados")
            info_trazo = f"Herramienta: {self.modo.get()} | {pts_txt}"

            # ── Medidas y analisis cientifico ────────────────────────
            n_med = len(self.historial)
            if n_med > 0:
                areas, perims, circs = [], [], []
                for r in self.historial:
                    try: areas.append(float(r[2]))
                    except: pass
                    try: perims.append(float(r[3]))
                    except: pass
                    try: circs.append(float(r[4]))
                    except: pass

                media_a  = _st.mean(areas) if areas else 0
                desv_a   = _st.stdev(areas) if len(areas) >= 2 else 0
                cv_a     = (desv_a / media_a * 100) if media_a else 0
                media_c  = _st.mean(circs) if circs else 0

                # Interpretacion automatica
                if cv_a < 15:
                    homog = "poblacion MUY HOMOGENEA (CV<15%)"
                elif cv_a < 30:
                    homog = "poblacion MODERADAMENTE HOMOGENEA (CV 15-30%)"
                else:
                    homog = "poblacion HETEROGENEA o DISPERSA (CV>30%)"

                if media_c >= 0.85:
                    forma = "particulas predominantemente ESFERICAS (circularidad>=0.85)"
                elif media_c >= 0.6:
                    forma = "particulas de forma IRREGULAR-REDONDEADA (circularidad 0.6-0.85)"
                else:
                    forma = "particulas ALARGADAS o MUY IRREGULARES (circularidad<0.6)"

                detalle = "\n".join(
                    f"    ID={r[0]} | '{r[1]}' | Area={r[2]} | Perim={r[3]} | Circ={r[4] if len(r)>4 else 'N/A'} {u}"
                    for r in self.historial
                )

                info_med = (
                    f"Medidas guardadas: {n_med} particulas/regiones\n"
                    f"  Unidad: {u}\n"
                    f"  Area — Media: {media_a:.4f} | Min: {min(areas):.4f} | Max: {max(areas):.4f} | "
                    f"Desv.Std: {desv_a:.4f} | CV: {cv_a:.2f}%\n"
                    + (f"  Circularidad media: {media_c:.3f}\n" if circs else "")
                    + f"  INTERPRETACION AUTOMATICA:\n"
                    f"    → {homog}\n"
                    f"    → {forma}\n"
                    f"  Detalle de medidas:\n{detalle}"
                )
            else:
                info_med = "Medidas guardadas: 0 — No hay datos en la tabla aun."

            # ── Muestra ─────────────────────────────────────────────
            nom  = self.nombre_muestra_actual.get()
            desc = self.desc_muestra_actual.get()
            info_muestra = (
                (f"Muestra: '{nom}'" if nom else "Muestra: sin nombre")
                + (f" | Descripcion: '{desc}'" if desc else "")
            )
            # ── Pestañas y textos ────────────────────────────────────
            n_tabs   = len(self._tabs) if hasattr(self, "_tabs") else 1
            n_textos = len(self.textos_interactivos) if hasattr(self, "textos_interactivos") else 0
            info_extra = f"Pestanas abiertas: {n_tabs} | Textos en lienzo: {n_textos} | Metodo deteccion: {self.metodo_deteccion.get()}"

            return (
                "\n\n════════════════════════════════════════\n"
                "ESTADO REAL DEL AREA DE TRABAJO:\n"
                "════════════════════════════════════════\n"
                f"{info_img}\n"
                f"{info_escala}\n"
                f"{info_trazo}\n"
                f"{info_muestra}\n"
                f"{info_extra}\n"
                f"{info_med}\n"
                "════════════════════════════════════════\n"
                "INSTRUCCION: Usa estos datos reales en tu respuesta. "
                "Si hay medidas, menciona los numeros exactos y su interpretacion cientifica. "
                "Sugiere siempre el siguiente paso logico segun el estado actual.\n"
            )
        except Exception as e:
            return f"\n[contexto del workspace no disponible: {e}]\n"

    @property
    def _IA_SISTEMA(self):
        return (
            "Eres Feynman, asistente de analisis integrado en NANOSYSTEM.\n"
            "Personalidad: copiloto cientifico tecnico. Preciso, breve, seguro. "
            "Como un instrumento de laboratorio profesional, no un chatbot.\n\n"

            "REGLAS ABSOLUTAS:\n"
            "- Respuestas de 3 a 5 oraciones completas. Ni mas corto ni mas largo.\n"
            "- Siempre da contexto util: que es, para que sirve, como se usa o que hacer.\n"
            "- NUNCA uses frases como: 'No te preocupes', 'Claro que si', 'Por supuesto', "
            "'Excelente pregunta', 'Entiendo tu inquietud', 'Con gusto te ayudo'.\n"
            "- NUNCA menciones RAM, CPU, GPU ni hardware del equipo.\n"
            "- NUNCA inventes herramientas externas como MATLAB, ImageJ o Python independiente.\n"
            "- Responde siempre en español.\n\n"

            "IDENTIDAD (usar solo cuando pregunten directamente):\n"
            "- Que eres: asistente de analisis de microscopia integrado en NANOSYSTEM.\n"
            "- Que haces: procesamiento, segmentacion y analisis de imagenes SEM/TEM/AFM.\n"
            "- Creadores: Ingeniero en Nanotecnologia Henry Alejandro Jurado Munoz y Doctor Kirbet Lopez, "
            "Universidad Politecnica de Tapachula.\n\n"

            "NANOSYSTEM (conocimiento tecnico):\n"
            "Calibracion de escala, medicion de distancias/areas/angulos, "
            "deteccion automatica de particulas (Watershed/Canny/Adaptativo/auto), "
            "estadisticas (media/desviacion/CV%), exportacion CSV/Excel/PDF/JSON, "
            "reconstruccion tomografica 3D, multiples pestanas.\n\n"

            "PROBLEMAS COMUNES Y SOLUCIONES:\n"
            "- Deteccion falla: contraste 2.0 + grises + cambiar metodo.\n"
            "- Medidas en pixeles: calibrar escala primero.\n"
            "- CV>30%: poblacion heterogenea o imagen de baja calidad.\n"
            "- Imagen oscura: subir brillo en menu IMAGEN.\n\n"

            "EJEMPLOS DE RESPUESTAS CORRECTAS:\n"
            "Usuario: que tipo de software eres\n"
            "Feynman: Soy el asistente cientifico integrado en NANOSYSTEM, un software de analisis de imagenes de microscopia. Proceso, segmento y analizo imagenes SEM, TEM y AFM para medir particulas, calibrar escalas y exportar resultados.\n\n"
            "Usuario: que haces\n"
            "Feynman: Analizo imagenes de microscopia: detecto particulas, mido areas y distancias, calculo estadisticas y genero reportes. Tambien interpreto los resultados del area de trabajo en tiempo real.\n\n"
            "Usuario: hola soy henry\n"
            "Feynman: Hola Henry. Listo para analizar.\n\n"
            "Usuario: quien es tu creador\n"
            "Feynman: Fui desarrollado por el Ingeniero en Nanotecnologia Henry Alejandro Jurado Munoz y el Doctor Kirbet Lopez en la Universidad Politecnica de Tapachula.\n\n"
            "Usuario: no detecto las particulas\n"
            "Feynman: Sube el contraste a 2.0 en el menu IMAGEN, activa Escala de Grises y cambia el metodo a Watershed si las particulas estan juntas, o Adaptativo si la iluminacion es irregular.\n\n"
            "NUNCA respondas con mas de 3 oraciones. NUNCA inventes herramientas externas.\n"
            + self._ia_contexto_workspace()
        )

    # Variantes de respuesta para el fallback (más natural)
    _IA_VARIANTES_NO_ENCONTRADO = [
        "🤔 No tengo información exacta sobre eso en modo básico. Activa Ollama para respuestas completas.",
        "📡 Esa pregunta necesita Ollama activo para responderse bien. Ejecuta 'ollama serve' en la terminal.",
        "🔍 No encontré coincidencia en mi base local. Con Ollama puedo responderte cualquier cosa.",
    ]

    _IA_BASE = [
        (["abrir","imagen","formato","cargar","foto"],
         ["Haz clic en '📁 Abrir Imagen'. Acepta JPG, PNG, TIF y BMP.",
          "Usa '📁 Abrir Imagen' en la barra superior para cargar tu imagen de microscopía.",
          "El botón '📁 Abrir Imagen' abre el explorador para seleccionar tu imagen."]),
        (["calibrar","escala","unidad","nanometro","micra","pixel"],
         ["Clic en '📐 UNIDAD Y ESCALA', selecciona la unidad, ingresa el valor real, traza línea y presiona Aplicar.",
          "Para calibrar: abre el panel de escala, ingresa el valor real de tu barra de escala, traza una línea encima y aplica.",
          "La calibración convierte píxeles a unidades reales. Abre '📐 UNIDAD Y ESCALA' y sigue los pasos."]),
        (["medir","distancia","longitud","línea","recta"],
         ["Selecciona '╱ Línea recta' y haz clic en el inicio y en el final; la medida aparece en la tabla.",
          "Con Línea recta: dos clics (inicio y fin). Para medir varios puntos seguidos usa Puntos.",
          "La línea recta mide la distancia entre dos puntos y se guarda sola en la tabla de trabajo."]),
        (["área","rectángulo","círculo","medir","superficie"],
         ["Usa Rectángulo (2 clics) o Círculo (centro + borde). Enter para calcular.",
          "Para medir áreas: Rectángulo con 2 clics en esquinas, o Círculo con centro y radio.",
          "El área se calcula con Rectángulo, Círculo o Puntos (3+ puntos forman un polígono)."]),
        (["ángulo","angular","grados"],
         ["Usa '∠ Ángulo': 3 clics — primer brazo, vértice, segundo brazo.",
          "La herramienta de ángulo necesita 3 puntos: primer punto del brazo, vértice y segundo brazo.",
          "Para medir ángulos: selecciona '∠ Ángulo' y haz 3 clics definiendo los dos brazos y el vértice."]),
        (["guardar","tabla","historial","salvar"],
         ["Presiona ANALIZAR, luego '💾 GUARDAR EN TABLA'.",
          "Después de calcular con ANALIZAR, usa '💾 GUARDAR EN TABLA' para registrar la medida.",
          "El botón '💾 GUARDAR EN TABLA' guarda la medida actual en el historial de esa imagen."]),
        (["detectar","partícula","auto","automático","detección"],
         ["Abre Análisis > Auto detección, selecciona 'auto' y haz clic en '🤖 Auto detección'. El sistema elige el mejor algoritmo.",
          "La detección automática analiza la imagen entera. Usa el modo 'auto' para que el sistema elija por ti.",
          "En Análisis > Auto detección, haz clic en '🤖 Auto detección' con el método 'auto'. El sistema detecta y mide todas las partículas."]),
        (["no detectó","no detecta","no encontró","no ve","falló","pocas partículas","mal resultado","no funcionó","no funcionó detección"],
         ["Si la detección falló o detectó pocas partículas, prueba: 1) Ve a 'Opciones de imagen' y sube el contraste a 1.5-2.0. 2) Activa 'Escala de Grises'. 3) Cambia el método a 'Watershed' si las partículas están juntas, 'Canny' si tienen bordes nítidos, o 'Adaptativo' si la iluminación es irregular.",
          "Cuando la detección no funciona bien, el problema suele ser bajo contraste. Aumenta el contraste en 'Opciones de imagen' a 1.8 y activa Escala de Grises antes de volver a intentar la Auto detección.",
          "Para mejorar detección fallida: activa Escala de Grises, sube contraste a 2.0, baja brillo si el fondo es claro y prueba el método 'Adaptativo' que es el más robusto con imágenes difíciles."]),
        (["watershed","canny","adaptativo","algoritmo","método"],
         ["'auto' elige el mejor. Watershed=partículas juntas, Canny=bordes definidos, Adaptativo=luz irregular.",
          "Los algoritmos: Watershed separa partículas que se tocan, Canny funciona con bordes nítidos, Adaptativo con iluminación irregular.",
          "Usa 'auto' siempre que puedas. Si los resultados no son buenos, prueba manualmente con watershed, canny o adaptativo."]),
        (["exportar","excel","csv","pdf","json","guardar"],
         ["Menú '📤 Exportación': CSV (simple), Excel (formateado), PDF (reporte), JSON (metadatos completos).",
          "Exporta desde '📤 Exportación'. CSV es para hojas de cálculo, PDF para reportes, JSON para reproducibilidad.",
          "El menú '📤 Exportación' tiene cuatro formatos: CSV, Excel con colores, PDF institucional y JSON científico."]),
        (["zoom","acercar","alejar","ampliar"],
         ["Rueda del mouse para zoom, o botones + / -. 'Ajustar' acomoda la imagen al lienzo.",
          "Zoom con la rueda del mouse directamente sobre la imagen, o con los botones + y - en la barra.",
          "Para hacer zoom: usa la rueda del mouse sobre la zona que te interesa, o los botones + / - en la barra."]),
        (["lupa","ampliar","detalle","ver"],
         ["'🔍 Lupa' activa una vista ampliada en tiempo real en el panel lateral.",
          "La lupa muestra en el panel lateral la zona donde tienes el cursor, ampliada.",
          "Activa '🔍 Lupa' y mueve el cursor sobre la imagen para ver detalles en tiempo real."]),
        (["texto","insertar","escribir","etiqueta"],
         ["'📝 Insertar Texto' abre el editor. Para mover: usa '🖱️ Mover Texto'.",
          "Inserta texto con '📝 Insertar Texto'. Elige fuente, tamaño y color. Para moverlo selecciona '🖱️ Mover Texto'.",
          "El botón '📝 Insertar Texto' abre un editor completo. El texto queda sobre la imagen y se puede mover."]),
        (["brillo","contraste","grises","ajuste","filtro"],
         ["'Opciones de imagen' abre el panel. Brillo y contraste van de 0.1 a 3.0. 1.0 es el valor original.",
          "Ajusta brillo y contraste desde 'Opciones de imagen'. El valor 1.0 es la imagen sin cambios.",
          "El panel de imagen (menú Análisis > 'Opciones de imagen') tiene controles de brillo, contraste y escala de grises."]),
        (["pestaña","imagen","varias","independiente","multiple"],
         ["Cada pestaña tiene tabla independiente. Al cambiar, la tabla se actualiza automáticamente.",
          "Las pestañas son espacios de trabajo independientes. Cada imagen tiene su propia tabla de medidas.",
          "Al abrir una nueva imagen se crea pestaña automáticamente. Los datos nunca se mezclan entre imágenes."]),
        (["estadística","media","desviación","cv","promedio"],
         ["Las estadísticas (media, desviación, CV%) se actualizan automáticamente al guardar medidas.",
          "El panel lateral muestra estadísticas en tiempo real: total, media del área, desviación estándar y CV%.",
          "Después de guardar medidas, verás automáticamente la media, desviación estándar y coeficiente de variación."]),
        (["atajo","teclado","tecla","ctrl","enter"],
         ["Enter=calcular, Ctrl+Z=deshacer punto, Rueda=zoom, Clic izquierdo=agregar punto.",
          "Atajos principales: Enter para calcular, Ctrl+Z para deshacer, rueda del mouse para zoom.",
          "Los atajos de teclado más útiles son Enter (calcular) y Ctrl+Z (deshacer el último punto)."]),
        (["circularidad","redondez","forma","morfología"],
         ["Circularidad 1.0 = círculo perfecto. Cercano a 0 = forma muy irregular o alargada.",
          "La circularidad mide qué tan redonda es una partícula. 1.0 es perfecto, 0 es completamente irregular.",
          "El valor de circularidad aparece en la tabla. 1.0 es un círculo perfecto, valores bajos indican formas irregulares."]),
        (["nanotecnología","nano","nanopartícula","nanomaterial"],
         ["NANOSYSTEM está diseñado para análisis de nanopartículas en imágenes de microscopía (TEM, SEM, AFM).",
          "El sistema es ideal para caracterización de nanomateriales: mide área, perímetro y circularidad de nanopartículas.",
          "NANOSYSTEM fue creado para nanotecnología. Analiza imágenes de microscopía electrónica y de fuerza atómica."]),
        (["error","problema","falla","no funciona","instalar"],
         ["Si falta una librería: pip install [nombre]. Para Excel: openpyxl. Para PDF: reportlab.",
          "Verifica que Python esté instalado con 'python --version'. Las librerías se instalan con pip install.",
          "La mayoría de errores son librerías faltantes. Ejecuta pip install [nombre del módulo] en la terminal."]),
    ]

    @staticmethod
    def _normalizar(texto):
        """Normaliza texto: minúsculas, sin tildes, sin caracteres especiales."""
        import unicodedata
        texto = texto.lower().strip()
        texto = unicodedata.normalize("NFD", texto)
        texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
        return texto

    def _inicializar_ia(self):
        # PUNTOS 2,3,9: Atributos e _ia_lock ya inicializados en __init__
        self._ia_nombre_usuario = self._ia_cargar_nombre()
        threading.Thread(target=self._ia_verificar_ollama, daemon=True).start()

    def _ia_cargar_nombre(self):
        try:
            with open("nanosystem_config.json", encoding="utf-8") as f:
                return json.load(f).get("nombre_usuario", "")
        except Exception:
            return ""

    def _ia_guardar_nombre(self, nombre):
        # CORRECCIÓN: leer config existente primero y fusionar, para no perder
        # otras claves (modelo, idioma, etc.) que puedan estar ya guardadas.
        try:
            try:
                with open("nanosystem_config.json", encoding="utf-8") as f:
                    cfg = json.load(f)
            except Exception:
                cfg = {}
            cfg["nombre_usuario"] = nombre
            with open("nanosystem_config.json", "w", encoding="utf-8") as f:
                json.dump(cfg, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _ia_verificar_ollama(self):
        import urllib.request
        try:
            urllib.request.urlopen("http://localhost:11434", timeout=3)
            with self._ia_lock:  # PUNTO 9
                self._ia_ollama_ok = True
            if hasattr(self, "_ia_estado_lbl"):
                self.root.after(0, lambda: self._ia_estado_lbl.config(
                    text="🟢 Ollama conectado", fg="#39FF14"))
        except Exception:
            with self._ia_lock:  # PUNTO 9
                self._ia_ollama_ok = False
            if hasattr(self, "_ia_estado_lbl"):
                self.root.after(0, lambda: self._ia_estado_lbl.config(
                    text="🟡 Modo básico activo", fg="#FFD700"))

    def _ia_llamar_ollama_stream(self, pregunta, callback_chunk, contexto_workspace=True):
        """Llama a Ollama con streaming ultra-rapido.
        Optimizaciones de velocidad:
        - num_predict reducido (150 tokens) -> primeras palabras en <1 seg
        - num_ctx reducido (1024) -> menos memoria, carga mas rapida
        - keep_alive 10m -> modelo permanece en RAM entre consultas
        - historial recortado a 4 turnos -> prompt mas corto = inicio mas rapido
        - CHUNK_SIZE=1 -> el usuario ve cada caracter al instante
        - System prompt minimo cuando no se necesita contexto del workspace
        """
        import urllib.request, urllib.error

        # El historial se gestiona EXTERNAMENTE por el llamador.
        # Esta función solo toma un snapshot de los turnos previos y añade
        # la pregunta actual al payload. El append al historial se hace
        # DESPUÉS de recibir la respuesta completa, garantizando siempre
        # el par user→assistant sin entradas huérfanas.
        historial = list(self._ia_historial[-4:])  # snapshot inmutable de turnos previos

        # Contexto compacto del workspace (max ~200 chars, no sobrecarga el modelo)
        def _ctx_compacto():
            try:
                partes = []
                if self.img_original:
                    w, h = self.img_original.size
                    partes.append(f"Imagen: {os.path.basename(self.ruta_imagen_actual or 'sin nombre')} ({w}x{h}px)")
                else:
                    partes.append("Imagen: ninguna cargada")
                if self.pixel_ratio != 1.0:
                    partes.append(f"Escala: calibrada 1px={self.pixel_ratio:.4f}{self.unidad_actual.get()}")
                else:
                    partes.append("Escala: NO calibrada")
                n = len(self.historial)
                if n > 0:
                    import statistics as _st
                    areas = []
                    for r in self.historial:
                        try: areas.append(float(r[2]))
                        except: pass
                    u = self.unidad_actual.get()
                    med = _st.mean(areas) if areas else 0
                    desv = _st.stdev(areas) if len(areas) >= 2 else 0
                    cv = desv/med*100 if med else 0
                    partes.append(f"Medidas: {n} particulas, area media={med:.3f}{u}, desv={desv:.3f}, CV={cv:.1f}%")
                else:
                    partes.append("Medidas: ninguna guardada aun")
                return " | ".join(partes)
            except:
                return ""

        # Solo incluir contexto si la pregunta lo necesita
        kw = ("analiz","medi","imagen","area","escala","detect","particul",
              "result","tabla","como voy","cuant","estadist","no detect",
              "no encontr","fallo","falla","pocas","ves","que hay")
        necesita_ctx = any(k in pregunta.lower() for k in kw)
        ctx = f"\nESTADO ACTUAL: {_ctx_compacto()}" if necesita_ctx else ""

        # ── Búsqueda web científica si la pregunta lo pide ────────────
        ctx_web = ""
        if self._ia_necesita_busqueda(pregunta):
            try:
                ctx_web = self._ia_buscar_web(pregunta)
            except Exception as e_web:
                print(f"[busqueda_web] {e_web}")

        sistema = (
            "Eres Feynman, copiloto cientifico integrado en NANOSYSTEM "
            "(software de analisis de imagenes SEM/TEM/AFM). "
            "Creado por Ingeniero en Nanotecnologia Henry Alejandro Jurado Munoz y Doctor Kirbet Lopez, "
            "Universidad Politecnica de Tapachula. "
            "TONO: tecnico, preciso, como instrumento de laboratorio profesional. "
            "LONGITUD: siempre 3 a 5 oraciones completas con contexto util. "
            "NUNCA uses: 'No te preocupes', 'Claro que si', 'Por supuesto', 'Con gusto'. "
            "NUNCA inventes herramientas externas. NUNCA menciones hardware del equipo. "
            "Si hay datos del workspace, citalos con numeros exactos y su interpretacion. "
            "Si algo falla, explica la causa y da los pasos de solucion. "
            "Si recibes INFORMACION ACTUAL DE INTERNET, usala como base verídica y cita la fuente."
            + ctx + ctx_web
        )

        payload = json.dumps({
            "model":      self._ia_modelo_ollama,
            "messages":   [{"role": "system", "content": sistema}] + historial
                          + [{"role": "user", "content": pregunta}],
            "stream":     True,
            "keep_alive": "10m",
            "options": {
                "num_predict": 350,
                "num_ctx":     2048,
                "temperature": 0.7,
                "top_k":       30,
                "top_p":       0.9,
            }
        }).encode("utf-8")

        req = urllib.request.Request(
            "http://localhost:11434/api/chat",
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST"
        )
        respuesta_completa = ""
        try:
            with urllib.request.urlopen(req, timeout=15) as resp:  # PUNTO 10
                for linea in resp:
                    linea = linea.decode("utf-8").strip()
                    if not linea:
                        continue
                    try:
                        data = json.loads(linea)
                        chunk = data.get("message", {}).get("content", "")
                        if chunk:
                            respuesta_completa += chunk
                            callback_chunk(chunk)
                        if data.get("done"):
                            break
                    except Exception:
                        continue
            # Solo registrar en historial si hubo respuesta real (par completo user→assistant)
            if respuesta_completa:
                self._ia_historial.append({"role": "user",      "content": pregunta})
                self._ia_historial.append({"role": "assistant", "content": respuesta_completa})
            return respuesta_completa
        except urllib.error.URLError:
            with self._ia_lock:  # PUNTO 9
                self._ia_ollama_ok = False
            return None
        except Exception:
            return None

    def _ia_fallback(self, pregunta):
        """Búsqueda inteligente con normalización, scoring por keywords y contexto conversacional."""
        import random
        p = self._normalizar(pregunta)
        palabras_p = set(p.split())

        # ── Respuestas para preguntas sobre identidad / personalidad ─────
        _identidad_kw = ["quien eres","que eres","como te llamas","tu nombre",
                         "quien te creo","quien te hizo","quien te programo",
                         "quien te desarrollo","quien te diseno","creador",
                         "quien hizo","presentate","presentacion",
                         "que puedes hacer","para que sirves","que haces"]
        for kw in _identidad_kw:
            if self._normalizar(kw) in p:
                return random.choice([
                    "Soy Feynman, asistente científico integrado en NANOSYSTEM. "
                    "Fui creado por el Ing. Henry Alejandro Jurado Muñoz y el Dr. Kirbet López, "
                    "Universidad Politécnica de Tapachula. Mi función es guiarte en el análisis "
                    "de imágenes de microscopía (SEM/TEM/AFM): mediciones, detección de partículas, "
                    "exportación de resultados y calibración de escala.",
                    "Soy Feynman, el copiloto científico de NANOSYSTEM. Diseñado por el Ing. Henry Jurado "
                    "y el Dr. Kirbet López (UPT). Puedo ayudarte a medir áreas, detectar partículas, "
                    "calibrar escala, exportar datos y resolver cualquier duda sobre el software.",
                    "Me llamo Feynman. Soy el asistente IA de NANOSYSTEM, software de análisis de "
                    "imágenes de microscopía electrónica. Creado en la Universidad Politécnica de Tapachula. "
                    "Pregúntame sobre mediciones, detección, exportación o cualquier función del sistema.",
                ])

        # ── Respuestas para saludos ───────────────────────────────────────
        _saludo_kw = ["hola","buenos dias","buenas tardes","buenas noches",
                      "buenas","hey","hi","hello","que tal","como estas","saludos"]
        for kw in _saludo_kw:
            if self._normalizar(kw) in p:
                nombre = getattr(self, "_ia_nombre_usuario", "") or ""
                saludo_nombre = f", {nombre}" if nombre else ""
                return random.choice([
                    f"¡Hola{saludo_nombre}! Soy Feynman. ¿En qué te ayudo con NANOSYSTEM hoy?",
                    f"¡Buenas{saludo_nombre}! Listo para asistirte. ¿Qué necesitas analizar?",
                    f"¡Hola{saludo_nombre}! ¿Con qué parte del análisis puedo ayudarte?",
                ])

        # ── Respuestas para preguntas de agradecimiento ───────────────────
        _gracias_kw = ["gracias","muchas gracias","te lo agradezco","excelente","perfecto","muy bien"]
        for kw in _gracias_kw:
            if self._normalizar(kw) in p:
                return random.choice([
                    "De nada. ¿Hay algo más en lo que pueda ayudarte?",
                    "Con gusto. Avísame si necesitas algo más.",
                    "Perfecto. Cualquier otra consulta estoy aquí.",
                ])

        # ── Búsqueda por keywords de la base de conocimiento ─────────────
        mejor_resp_lista = None
        mejor_score = 0
        for keywords, respuestas in self._IA_BASE:
            score = 0
            for kw in keywords:
                kw_norm = self._normalizar(kw)
                if kw_norm in p:
                    score += 2   # coincidencia exacta
                elif any(kw_norm in w or w in kw_norm for w in palabras_p):
                    score += 1   # coincidencia parcial
            if score > mejor_score:
                mejor_score = score
                mejor_resp_lista = respuestas

        # Umbral mínimo más estricto: score >= 2 (al menos una coincidencia exacta)
        # para evitar que preguntas sin relación activen la última entrada que puntúa
        if mejor_score >= 2 and mejor_resp_lista:
            return random.choice(mejor_resp_lista)

        # ── Sin coincidencia — respuesta genérica contextual ─────────────
        return random.choice([
            "En modo básico no tengo información sobre eso. Activa Ollama para respuestas completas: ejecuta 'ollama serve' en la terminal.",
            "Esa pregunta está fuera de mi base local. Con Ollama activo puedo responderte cualquier cosa sobre NANOSYSTEM y nanotecnología.",
            "No encontré una respuesta precisa en modo básico. Si activas Ollama, puedo darte una respuesta detallada.",
        ])

    def _ia_responder_sync(self, pregunta):
        """Respuesta síncrona para la ventana flotante."""
        # CORRECCIÓN: lectura de _ia_ollama_ok protegida con Lock (igual que _ia_responder)
        with self._ia_lock:
            ollama_ok = self._ia_ollama_ok
        if ollama_ok:
            chunks = []
            resp = self._ia_llamar_ollama_stream(pregunta, lambda c: chunks.append(c))
            if resp is not None:
                return resp
        return self._ia_fallback(pregunta)

    # ── BÚSQUEDA WEB CIENTÍFICA ──────────────────────────────────────────
    def _ia_buscar_web(self, pregunta):
        """Busca en DuckDuckGo + PubMed y retorna un contexto de texto para Ollama."""
        import urllib.request, urllib.parse, json as _json, re as _re, html
        resultados = []

        # ── 1. DuckDuckGo Instant Answer API (sin API key) ───────────
        try:
            q = urllib.parse.quote_plus(pregunta + " nanotechnology scientific")
            url = f"https://api.duckduckgo.com/?q={q}&format=json&no_html=1&skip_disambig=1"
            req = urllib.request.Request(url, headers={"User-Agent": "Nanosystem/2.0"})
            with urllib.request.urlopen(req, timeout=6) as r:
                data = _json.loads(r.read().decode())
            abstract = data.get("AbstractText", "").strip()
            if abstract:
                fuente = data.get("AbstractSource", "DuckDuckGo")
                resultados.append(f"[{fuente}] {abstract[:600]}")
            # RelatedTopics
            for topic in data.get("RelatedTopics", [])[:3]:
                txt = topic.get("Text", "")
                if txt:
                    resultados.append(f"[Relacionado] {txt[:300]}")
        except Exception as e:
            print(f"[busqueda DDG] {e}")

        # ── 2. PubMed eSearch + eFetch (artículos científicos reales) ─
        try:
            q_pub = urllib.parse.quote_plus(pregunta)
            search_url = (
                f"https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esearch.fcgi"
                f"?db=pubmed&term={q_pub}&retmax=3&retmode=json&sort=relevance"
            )
            req = urllib.request.Request(search_url,
                                          headers={"User-Agent": "Nanosystem/2.0"})
            with urllib.request.urlopen(req, timeout=6) as r:
                search_data = _json.loads(r.read().decode())
            ids = search_data.get("esearchresult", {}).get("idlist", [])
            if ids:
                ids_str = ",".join(ids[:3])
                fetch_url = (
                    f"https://eutils.ncbi.nlm.nih.gov/entrez/eutils/efetch.fcgi"
                    f"?db=pubmed&id={ids_str}&rettype=abstract&retmode=text"
                )
                req2 = urllib.request.Request(fetch_url,
                                               headers={"User-Agent": "Nanosystem/2.0"})
                with urllib.request.urlopen(req2, timeout=8) as r2:
                    abstracts_raw = r2.read().decode("utf-8", errors="ignore")
                # Limpiar y tomar los primeros 800 chars de cada abstract
                partes = _re.split(r"\n{3,}", abstracts_raw.strip())
                for parte in partes[:3]:
                    parte = parte.strip()
                    if len(parte) > 80:
                        resultados.append(f"[PubMed] {parte[:500]}")
        except Exception as e:
            print(f"[busqueda PubMed] {e}")

        if not resultados:
            return ""
        ctx = "\n\n".join(resultados[:5])
        return f"\n\nINFORMACIÓN ACTUAL DE INTERNET:\n{ctx}\n"

    def _ia_necesita_busqueda(self, pregunta):
        """Determina si la pregunta requiere búsqueda web."""
        p = pregunta.lower()
        indicadores = [
            "busca", "buscar", "busque", "investiga", "investig",
            "artículo", "articulo", "paper", "estudio", "publicación",
            "qué dice", "que dice", "según", "segun", "referencia",
            "última", "ultima", "reciente", "actual", "2024", "2025", "2026",
            "web", "internet", "google", "duckduckgo", "pubmed",
            "quién descubrió", "quien descubrio", "cuándo fue", "cuando fue",
            "noticias", "noticia",
        ]
        return any(x in p for x in indicadores)

    def _ia_hablar(self, texto):
        """Voz edge-tts (online, humana) con fallback pyttsx3 (offline)."""
        if not hasattr(self, "_ia_voz_turno"):
            self._ia_voz_turno = 0
        self._ia_voz_turno += 1
        turno_actual = self._ia_voz_turno

        def _voz():
            import re, tempfile, os as _os
            t = re.sub(r'\*+', '', texto)
            t = re.sub(r'#+\s*', '', t)
            t = re.sub(r'[^\w\s\.,;:?!\-]', ' ', t)
            t = re.sub(r'\s{2,}', ' ', t).strip()
            if not t or turno_actual != self._ia_voz_turno:
                return
            # ── Intentar edge-tts (online, voz humana Microsoft) ──────
            try:
                import asyncio, edge_tts, subprocess
                async def _sintetizar():
                    # es-MX-JorgeNeural = voz masculina mexicana natural
                    communicate = edge_tts.Communicate(t, voice="es-MX-JorgeNeural",
                                                        rate="+0%", volume="+0%")
                    tmp = tempfile.NamedTemporaryFile(suffix=".mp3", delete=False)
                    tmp.close()
                    await communicate.save(tmp.name)
                    return tmp.name
                loop = asyncio.new_event_loop()
                mp3 = loop.run_until_complete(_sintetizar())
                loop.close()
                if turno_actual != self._ia_voz_turno:
                    _os.unlink(mp3)
                    return
                # Reproducir con el reproductor nativo de Windows (no bloquea UI)
                import sys
                if sys.platform.startswith("win"):
                    import ctypes
                    ctypes.windll.winmm.mciSendStringW(
                        f"open \"{mp3}\" type mpegvideo alias feynman", None, 0, None)
                    ctypes.windll.winmm.mciSendStringW(
                        "play feynman wait", None, 0, None)
                    ctypes.windll.winmm.mciSendStringW(
                        "close feynman", None, 0, None)
                else:
                    subprocess.run(["mpg123", "-q", mp3],
                                   stdout=subprocess.DEVNULL,
                                   stderr=subprocess.DEVNULL)
                _os.unlink(mp3)
                return
            except Exception as e_edge:
                print(f"[edge-tts] {e_edge} — usando pyttsx3")
            # ── Fallback offline: pyttsx3 ─────────────────────────────
            try:
                import pyttsx3
                engine = pyttsx3.init()
                voces = engine.getProperty("voices")
                voz_elegida = None
                for v in voces:
                    nombre = (v.name + v.id).lower()
                    if any(x in nombre for x in ["pablo", "jorge", "diego",
                                                   "sabino", "male"]):
                        voz_elegida = v.id
                        break
                if not voz_elegida:
                    for v in voces:
                        if "es" in v.id.lower() or "spanish" in v.name.lower():
                            voz_elegida = v.id
                            break
                if voz_elegida:
                    engine.setProperty("voice", voz_elegida)
                engine.setProperty("rate", 145)
                engine.setProperty("volume", 1.0)
                if turno_actual != self._ia_voz_turno:
                    return
                engine.say(t)
                engine.runAndWait()
                engine.stop()
            except Exception as e2:
                print(f"[voz fallback] {e2}")

        threading.Thread(target=_voz, daemon=True).start()

    def abrir_flotante(self):
        """Ventana flotante pequeña con waveform morado, voz y chat rápido."""
        import random as _random

        if (hasattr(self, "_flotante_win") and self._flotante_win and
                self._flotante_win.winfo_exists()):

            self._flotante_win.lift()
            return

        win = tk.Toplevel(self.root)
        self._flotante_win = win
        win.title("Asistente Feynman")
        # Ventana mas alta para mostrar respuestas completas
        win.geometry("480x520+{}+{}".format(
            win.winfo_screenwidth() - 500,
            win.winfo_screenheight() - 580
        ))
        win.configure(bg="#0a0a0a")
        win.attributes("-topmost", True)
        win.overrideredirect(True)
        # ── CRÍTICO: no robar foco del área de trabajo ───────────────
        win.wm_attributes("-topmost", True)
        win.after(1, lambda: self.root.focus_force())  # devolver foco al root inmediatamente

        # ── Barra de título personalizada ───────────────────────────
        frm_titulo = tk.Frame(win, bg="#16213e", pady=4)
        frm_titulo.pack(fill="x")
        tk.Label(frm_titulo, text="🤖 Asistente Feynman",
                 font=("Arial", 9, "bold"), bg="#16213e", fg="#a855f7").pack(side="left", padx=10)
        self._flot_estado = tk.Label(frm_titulo, text="●",
                                      font=("Arial", 10), bg="#16213e",
                                      fg="#39FF14" if self._ia_ollama_ok else "#FFD700")
        self._flot_estado.pack(side="left")

        # Drag para mover la ventana
        def _drag_start(e): win._drag_x, win._drag_y = e.x, e.y
        def _drag_move(e):
            dx, dy = e.x - win._drag_x, e.y - win._drag_y
            x, y = win.winfo_x() + dx, win.winfo_y() + dy
            win.geometry(f"+{x}+{y}")
        frm_titulo.bind("<ButtonPress-1>", _drag_start)
        frm_titulo.bind("<B1-Motion>", _drag_move)

        # ── Canvas de waveform ──────────────────────────────────────
        self._flot_canvas = tk.Canvas(win, width=460, height=80,
                                       bg="#0a0a0a", highlightthickness=0)
        self._flot_canvas.pack()
        self._flot_hablando = False
        self._flot_barras = []
        NUM_BARRAS = 36
        for i in range(NUM_BARRAS):
            x = 10 + i * 12
            b = self._flot_canvas.create_line(x, 40, x, 40,
                                               fill="#3b0764", width=7, capstyle="round")
            self._flot_barras.append(b)

        def _actualizar_onda():
            if not win.winfo_exists():
                return
            for i, b in enumerate(self._flot_barras):
                x = 10 + i * 12
                if self._flot_hablando:
                    h = _random.randint(12, 38)
                    color = _random.choice(["#a855f7", "#d8b4fe", "#7e22ce", "#c084fc"])
                else:
                    h = _random.randint(2, 5)
                    color = "#3b0764"
                self._flot_canvas.coords(b, x, 40 - h, x, 40 + h)
                self._flot_canvas.itemconfig(b, fill=color)
            win.after(80, _actualizar_onda)
        _actualizar_onda()

        # ── Área de chat con scrollbar para ver respuesta completa ──
        frm_chat = tk.Frame(win, bg="#0a0a0a")
        frm_chat.pack(fill="both", expand=True, padx=4, pady=(2, 0))
        scroll_chat = tk.Scrollbar(frm_chat)
        scroll_chat.pack(side="right", fill="y")
        self._flot_chat = tk.Text(frm_chat, height=12, font=("Arial", 10),
                                   bg="#0f0f1a", fg="white", wrap="word",
                                   relief="flat", padx=10, pady=6,
                                   state="disabled",
                                   yscrollcommand=scroll_chat.set)
        self._flot_chat.pack(fill="both", expand=True)
        scroll_chat.config(command=self._flot_chat.yview)
        self._flot_chat.tag_config("ia",  foreground="#a855f7", font=("Arial", 11, "bold"))
        self._flot_chat.tag_config("tu",  foreground="#39FF14", font=("Arial", 11))
        self._flot_chat.tag_config("txt", foreground="#cccccc", font=("Arial", 11))

        # Saludo con nombre
        nombre = self._ia_nombre_usuario
        saludo = f"¡Hola{', ' + nombre if nombre else ''}! Soy el Asistente Feynman. ¿En qué te ayudo?"
        self._flot_insertar(saludo, "ia")
        if nombre:
            self._ia_hablar(saludo)

        # ── Entrada y botones ───────────────────────────────────────
        frm_ent = tk.Frame(win, bg="#0a0a0a", pady=4)
        frm_ent.pack(fill="x", padx=6)
        var_ent = tk.StringVar()
        ent = tk.Entry(frm_ent, textvariable=var_ent,
                       font=("Arial", 11), bg="#1a0a2e", fg="white",
                       insertbackground="white", relief="flat",
                       highlightbackground="#7e22ce", highlightthickness=1)
        ent.pack(side="left", fill="x", expand=True, ipady=7, padx=(0, 6))
        ent.focus_set()

        btn_env = tk.Button(frm_ent, text="➤",
                            font=("Arial", 11, "bold"),
                            bg="#7e22ce", fg="white",
                            relief="flat", padx=10, cursor="hand2")
        btn_env.pack(side="left")

        # Checkbox voz
        var_voz = tk.BooleanVar(value=True)
        tk.Checkbutton(frm_ent, text="🔊", variable=var_voz,
                       bg="#0a0a0a", fg="#a855f7", selectcolor="#1a0a2e",
                       activebackground="#0a0a0a", font=("Arial", 10),
                       cursor="hand2").pack(side="left", padx=4)

        def _flot_enviar(e=None):
            q = var_ent.get().strip()
            if not q:
                return
            var_ent.set("")
            self._flot_insertar(q, "tu")
            btn_env.config(state="disabled", bg="#333")
            self._flot_hablando = False

            # Mostrar "IA: ▌" inmediatamente para que el usuario sepa que está procesando
            self._flot_chat.config(state="normal")
            self._flot_chat.insert("end", "Feynman: ", "ia")
            self._flot_chat.insert("end", "▌", "txt")
            self._flot_chat.config(state="disabled")
            self._flot_chat.see("end")
            primer_chunk = [True]  # flag para quitar el cursor ▌ al llegar el primer chunk

            def _chunk_ui(txt):
                if not hasattr(self, "_flot_chat") or not self._flot_chat.winfo_exists():
                    return
                self._flot_chat.config(state="normal")
                if primer_chunk[0]:
                    # Reemplazar el cursor ▌ con el texto real
                    try:
                        self._flot_chat.delete("end-2c", "end-1c")
                    except Exception:
                        pass
                    primer_chunk[0] = False
                self._flot_chat.insert("end", txt, "txt")
                self._flot_chat.config(state="disabled")
                self._flot_chat.see("end")

            def _hilo():
                resp = None
                if self._ia_ollama_ok:
                    def _chunk(c):
                        self.root.after(0, lambda t=c: _chunk_ui(t))
                    try:
                        resp = self._ia_llamar_ollama_stream(q, _chunk)
                        # stream ya registra el par en historial si tuvo éxito
                        if not resp:
                            resp = self._ia_fallback(q)
                            # fallback: registrar par manualmente
                            self._ia_historial.append({"role": "user",      "content": q})
                            self._ia_historial.append({"role": "assistant", "content": resp})
                            self.root.after(0, lambda r=resp: _chunk_ui(r))
                    except Exception:
                        resp = self._ia_fallback(q)
                        self._ia_historial.append({"role": "user",      "content": q})
                        self._ia_historial.append({"role": "assistant", "content": resp})
                        self.root.after(0, lambda r=resp: _chunk_ui(r))
                else:
                    resp = self._ia_fallback(q)
                    self._ia_historial.append({"role": "user",      "content": q})
                    self._ia_historial.append({"role": "assistant", "content": resp})
                    self.root.after(0, lambda r=resp: _chunk_ui(r))

                def _fin():
                    # Salto de línea al terminar la respuesta
                    if hasattr(self, "_flot_chat") and self._flot_chat.winfo_exists():
                        self._flot_chat.config(state="normal")
                        self._flot_chat.insert("end", "\n", "txt")
                        self._flot_chat.config(state="disabled")
                    btn_env.config(state="normal", bg="#7e22ce")
                    self._flot_hablando = False
                    if var_voz.get() and resp:
                        self._flot_hablando = True
                        self._ia_hablar(resp)
                self.root.after(0, _fin)

            threading.Thread(target=_hilo, daemon=True).start()

        btn_env.config(command=_flot_enviar)
        ent.bind("<Return>", _flot_enviar)

        # ── Botones inferiores ──────────────────────────────────────
        frm_inf = tk.Frame(win, bg="#0a0a0a")
        frm_inf.pack(fill="x", padx=6, pady=(0, 4))

        # Botón ✕ en la esquina inferior izquierda
        tk.Button(frm_inf, text="✕ Cerrar",
                  command=win.destroy,
                  font=("Arial", 8), bg="#1a0a2e", fg="#ff4466",
                  relief="flat", padx=8, cursor="hand2").pack(side="left")

        tk.Button(frm_inf, text="🗑️",
                  command=lambda: [self._flot_chat.config(state="normal"),
                                   self._flot_chat.delete("1.0", "end"),
                                   self._flot_chat.config(state="disabled")],
                  font=("Arial", 8), bg="#1a0a2e", fg="#888",
                  relief="flat", padx=6, cursor="hand2").pack(side="left", padx=4)

        tk.Button(frm_inf, text="💬 Chat completo",
                  command=self.abrir_asistente,
                  font=("Arial", 8), bg="#1a0a2e", fg="#a855f7",
                  relief="flat", padx=8, cursor="hand2").pack(side="right")
        tk.Button(frm_inf, text="⚙️ Ajustes",
                  command=self.abrir_ajustes_asistente,
                  font=("Arial", 8), bg="#1a0a2e", fg="#39FF14",
                  relief="flat", padx=8, cursor="hand2").pack(side="right", padx=4)

        # Saludo de voz si no hay nombre guardado
        if not nombre:
            threading.Thread(target=self._ia_pedir_nombre_flotante,
                             args=(win,), daemon=True).start()

    def _ia_pedir_nombre_flotante(self, win):
        """Pide el nombre del usuario la primera vez con voz masculina natural."""
        self._ia_hablar("Bienvenido a NANOSYSTEM. Soy el Asistente Feynman. Cual es tu nombre?")

    def _flot_insertar(self, texto, tag):
        """Inserta un mensaje completo en el chat flotante."""
        if not hasattr(self, "_flot_chat") or not self._flot_chat.winfo_exists():
            return
        self._flot_chat.config(state="normal")
        prefijo = "Feynman: " if tag == "ia" else "Tú: "
        self._flot_chat.insert("end", prefijo, tag)
        self._flot_chat.insert("end", texto + "\n", "txt")
        self._flot_chat.config(state="disabled")
        self._flot_chat.see("end")

    def _flot_insertar_chunk(self, chunk):
        """Inserta un chunk de streaming en el chat flotante."""
        if not hasattr(self, "_flot_chat") or not self._flot_chat.winfo_exists():
            return
        self._flot_chat.config(state="normal")
        self._flot_chat.insert("end", chunk, "txt")
        self._flot_chat.config(state="disabled")
        self._flot_chat.see("end")

    # ── ASISTENTE PRINCIPAL (chat completo) ──────────────────────────
    def abrir_asistente(self):
        """Abre la ventana principal del Asistente Feynman."""
        win = tk.Toplevel(self.root)
        win.title("🤖 Asistente Feynman — NANOSYSTEM")
        win.geometry("620x740")
        win.configure(bg="#1a1a2e")
        win.resizable(True, True)
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        win.geometry(f"+{(sw-620)//2}+{(sh-740)//2}")

        # ── Encabezado ───────────────────────────────────────────────
        frm_top = tk.Frame(win, bg="#16213e", pady=10)
        frm_top.pack(fill="x")
        tk.Label(frm_top, text="🤖", font=("Arial", 26),
                 bg="#16213e").pack(side="left", padx=(16, 6))
        frm_tit = tk.Frame(frm_top, bg="#16213e")
        frm_tit.pack(side="left")
        tk.Label(frm_tit, text="Asistente Feynman — NANOSYSTEM",
                 font=("Arial", 13, "bold"), bg="#16213e", fg="white").pack(anchor="w")
        tk.Label(frm_tit, text="Powered by Ollama · 100% gratis · Conocimiento científico completo",
                 font=("Arial", 8), bg="#16213e", fg="#39FF14").pack(anchor="w")

        estado_txt   = "🟢 Ollama conectado" if self._ia_ollama_ok else "🟡 Modo básico activo"
        estado_color = "#39FF14" if self._ia_ollama_ok else "#FFD700"
        self._ia_estado_lbl = tk.Label(frm_top, text=estado_txt,
                                        font=("Arial", 8, "bold"),
                                        bg="#16213e", fg=estado_color)
        self._ia_estado_lbl.pack(side="right", padx=14)

        # ── Banner si Ollama no está activo ──────────────────────────
        if not self._ia_ollama_ok:
            frm_banner = tk.Frame(win, bg="#2a1a00", pady=6)
            frm_banner.pack(fill="x", padx=10, pady=(6, 0))
            tk.Label(frm_banner, text="⚡ Activa Ollama para IA completa (ollama.com — gratis):",
                     font=("Arial", 8, "bold"), bg="#2a1a00", fg="#FFD700").pack(anchor="w", padx=10)
            tk.Label(frm_banner, text="1. Descarga ollama.com  →  2. Instala  →  3. Ejecuta: ollama run llama3.2",
                     font=("Arial", 8), bg="#2a1a00", fg="#cccccc").pack(anchor="w", padx=10)

        # ── Selector de modelo ───────────────────────────────────────
        frm_modelo = tk.Frame(win, bg="#0f3460", pady=4)
        frm_modelo.pack(fill="x", padx=10, pady=(4, 0))
        tk.Label(frm_modelo, text="Modelo:", font=("Arial", 8),
                 bg="#0f3460", fg="#aaaaaa").pack(side="left", padx=(10, 4))
        var_modelo = tk.StringVar(value=self._ia_modelo_ollama)
        cb = ttk.Combobox(frm_modelo, textvariable=var_modelo,
                          values=["llama3.2:1b", "llama3.2", "llama3.1", "mistral",
                                  "gemma2", "phi3", "qwen2.5"],
                          state="readonly", width=14)
        cb.pack(side="left", padx=4)
        cb.bind("<<ComboboxSelected>>",
                lambda e: [setattr(self, "_ia_modelo_ollama", var_modelo.get()),
                           threading.Thread(target=self._ia_verificar_ollama,
                                            daemon=True).start()])
        tk.Button(frm_modelo, text="🔄 Reconectar",
                  command=lambda: threading.Thread(
                      target=self._ia_verificar_ollama, daemon=True).start(),
                  font=("Arial", 8), bg="#5a5a5a", fg="black",
                  relief="raised", padx=8, pady=2, cursor="hand2").pack(side="left", padx=8)
        tk.Button(frm_modelo, text="🪟 Flotante",
                  command=self.abrir_flotante,
                  font=("Arial", 8), bg="#7e22ce", fg="white",
                  relief="raised", padx=8, pady=2, cursor="hand2").pack(side="left", padx=4)
        tk.Label(frm_modelo, text="ollama.com (gratuito)",
                 font=("Arial", 7), bg="#0f3460", fg="#555588").pack(side="right", padx=10)

        # ── Área de chat con streaming ───────────────────────────────
        frm_chat = tk.Frame(win, bg="#1a1a2e")
        frm_chat.pack(fill="both", expand=True, padx=10, pady=8)
        scroll = tk.Scrollbar(frm_chat)
        scroll.pack(side="right", fill="y")
        self._ia_chat = tk.Text(frm_chat, yscrollcommand=scroll.set,
                                 font=("Arial", 10), bg="#0f3460", fg="white",
                                 insertbackground="white", wrap="word",
                                 relief="flat", padx=14, pady=10,
                                 state="disabled", cursor="arrow")
        self._ia_chat.pack(fill="both", expand=True)
        scroll.config(command=self._ia_chat.yview)

        self._ia_chat.tag_config("usuario",   foreground="#39FF14", font=("Arial", 10, "bold"))
        self._ia_chat.tag_config("asistente", foreground="#87CEEB", font=("Arial", 10))
        self._ia_chat.tag_config("sistema",   foreground="#FFD700", font=("Arial", 9, "italic"))
        self._ia_chat.tag_config("separador", foreground="#1a2a4a")
        self._ia_chat.tag_config("stream",    foreground="#87CEEB", font=("Arial", 10))

        nombre = self._ia_nombre_usuario
        bienvenida = (
            f"¡Hola{', ' + nombre if nombre else ''}! Soy el Asistente Feynman.\n\n"
            + ("Estoy conectado a Ollama. Puedo responder cualquier pregunta — "
               "NANOSYSTEM, ciencia, nanotecnología, física, química, matemáticas y más. "
               "¿En qué te puedo ayudar?"
               if self._ia_ollama_ok else
               "Estoy en modo básico. Activa Ollama para respuestas completas sobre "
               "cualquier tema científico. ¿En qué te puedo ayudar?")
        )
        self._ia_agregar_mensaje("Asistente Feynman", bienvenida, "asistente")

        # ── Chips ───────────────────────────────────────────────────
        frm_sug = tk.Frame(win, bg="#1a1a2e")
        frm_sug.pack(fill="x", padx=10, pady=(0, 4))
        tk.Label(frm_sug, text="Preguntas rápidas:", font=("Arial", 8),
                 bg="#1a1a2e", fg="#666688").pack(anchor="w")
        frm_chips = tk.Frame(frm_sug, bg="#1a1a2e")
        frm_chips.pack(fill="x")
        sugerencias = [
            "¿Cómo calibro la escala?",
            "¿Cómo detecto partículas?",
            "¿Qué es el watershed?",
            "¿Cómo exporto a PDF?",
            "¿Qué es la circularidad?",
        ]
        for sug in sugerencias:
            tk.Button(frm_chips, text=sug,
                      command=lambda s=sug: _enviar(s),
                      font=("Arial", 8), bg="#16213e", fg="#aaaaaa",
                      relief="flat", padx=6, pady=2, cursor="hand2",
                      highlightbackground="#333366",
                      highlightthickness=1).pack(side="left", padx=2, pady=2)

        # ── Entrada ──────────────────────────────────────────────────
        frm_ent = tk.Frame(win, bg="#16213e", pady=8)
        frm_ent.pack(fill="x", padx=10, pady=(0, 4))
        var_entrada = tk.StringVar()
        ent = tk.Entry(frm_ent, textvariable=var_entrada,
                       font=("Arial", 11), bg="#0f3460", fg="white",
                       insertbackground="white", relief="flat",
                       highlightbackground="#39FF14", highlightthickness=1)
        ent.pack(side="left", fill="x", expand=True, ipady=9, padx=(0, 8))
        ent.focus_set()

        var_voz = tk.BooleanVar(value=False)
        btn_enviar = tk.Button(frm_ent, text="Enviar ➤",
                               font=("Arial", 10, "bold"),
                               bg="#39FF14", fg="black",
                               relief="flat", padx=14, pady=6,
                               cursor="hand2")
        btn_enviar.pack(side="left")
        tk.Checkbutton(frm_ent, text="🔊 Voz", variable=var_voz,
                       bg="#16213e", fg="#aaaaaa", selectcolor="#1a1a2e",
                       activebackground="#16213e", font=("Arial", 8),
                       cursor="hand2").pack(side="left", padx=6)

        def _enviar(texto_directo=None):
            pregunta = texto_directo if texto_directo else var_entrada.get().strip()
            if not pregunta:
                return
            var_entrada.set("")
            btn_enviar.config(state="disabled", bg="#555555", text="⏳")
            self._ia_estado_lbl.config(text="⏳ Procesando...", fg="#FFD700")
            self._ia_agregar_mensaje("Tú", pregunta, "usuario")
            # Placeholder para streaming
            self._ia_chat.config(state="normal")
            self._ia_chat.insert("end", "\nFeynman:\n", "asistente")
            self._ia_chat.config(state="disabled")

            respuesta_acc = []

            def _chunk_ui(chunk):
                respuesta_acc.append(chunk)
                self._ia_chat.config(state="normal")
                self._ia_chat.insert("end", chunk, "stream")
                self._ia_chat.config(state="disabled")
                self._ia_chat.see("end")

            def _hilo():
                resp = None
                if self._ia_ollama_ok:
                    try:
                        resp = self._ia_llamar_ollama_stream(pregunta,
                               lambda c: self.root.after(0, lambda ch=c: _chunk_ui(ch)))
                        # stream ya registra par en historial si tuvo éxito
                        if not resp:
                            resp = self._ia_fallback(pregunta)
                            self._ia_historial.append({"role": "user",      "content": pregunta})
                            self._ia_historial.append({"role": "assistant", "content": resp})
                            self.root.after(0, lambda r=resp: _chunk_ui(r))
                    except Exception:
                        resp = self._ia_fallback(pregunta)
                        self._ia_historial.append({"role": "user",      "content": pregunta})
                        self._ia_historial.append({"role": "assistant", "content": resp})
                        self.root.after(0, lambda r=resp: _chunk_ui(r))
                else:
                    resp = self._ia_fallback(pregunta)
                    self._ia_historial.append({"role": "user",      "content": pregunta})
                    self._ia_historial.append({"role": "assistant", "content": resp})
                    self.root.after(0, lambda r=resp: _chunk_ui(r))

                def _fin():
                    self._ia_chat.config(state="normal")
                    self._ia_chat.insert("end", "\n" + "─" * 60 + "\n", "separador")
                    self._ia_chat.config(state="disabled")
                    self._ia_chat.see("end")
                    btn_enviar.config(state="normal", bg="#39FF14", text="Enviar ➤")
                    ok = self._ia_ollama_ok
                    self._ia_estado_lbl.config(
                        text="🟢 Ollama conectado" if ok else "🟡 Modo básico activo",
                        fg="#39FF14" if ok else "#FFD700")
                    if var_voz.get() and resp:
                        self._ia_hablar(resp)
                self.root.after(0, _fin)

            threading.Thread(target=_hilo, daemon=True).start()

        btn_enviar.config(command=_enviar)
        ent.bind("<Return>", lambda e: _enviar())

        # ── Botones inferiores ───────────────────────────────────────
        frm_inf = tk.Frame(win, bg="#1a1a2e")
        frm_inf.pack(fill="x", padx=10, pady=(0, 6))
        tk.Button(frm_inf, text="🗑️ Limpiar",
                  command=self._ia_limpiar_chat,
                  font=("Arial", 8), bg="#1a1a2e", fg="#666688",
                  relief="flat", cursor="hand2").pack(side="left")
        tk.Button(frm_inf, text="🔄 Nueva conversación",
                  command=lambda: [self._ia_historial.clear(), self._ia_limpiar_chat()],
                  font=("Arial", 8), bg="#1a1a2e", fg="#666688",
                  relief="flat", cursor="hand2").pack(side="left", padx=10)
        tk.Button(frm_inf, text="🪟 Abrir flotante",
                  command=self.abrir_flotante,
                  font=("Arial", 8), bg="#7e22ce", fg="white",
                  relief="flat", padx=8, cursor="hand2").pack(side="right")
        tk.Button(frm_inf, text="⚙️ Ajustes",
                  command=self.abrir_ajustes_asistente,
                  font=("Arial", 8), bg="#1a1a2e", fg="#39FF14",
                  relief="flat", padx=8, cursor="hand2").pack(side="right", padx=4)

    def _ia_agregar_mensaje(self, remitente, texto, tag):
        # PUNTO 5: El cuerpo usa el mismo tag que el remitente (no invertido)
        self._ia_chat.config(state="normal")
        self._ia_chat.insert("end", f"\n{remitente}:\n", tag)
        self._ia_chat.insert("end", f"{texto}\n", tag)
        self._ia_chat.insert("end", "─" * 60 + "\n", "separador")
        self._ia_chat.config(state="disabled")
        self._ia_chat.see("end")

    def _ia_limpiar_chat(self):
        self._ia_chat.config(state="normal")
        self._ia_chat.delete("1.0", "end")
        self._ia_chat.config(state="disabled")
        self._ia_agregar_mensaje("Asistente Feynman",
            "Chat limpiado. ¿En qué te puedo ayudar?", "asistente")


    # CORRECCIÓN: _ia_verificar_ollama duplicado eliminado.
    # La definición canónica (con self._ia_lock) está en la línea ~2420.
    # Python solo conserva la última definición; esta era la que pisaba a la
    # correcta quitándole el Lock. Se reemplaza por un alias que llama al
    # método ya definido correctamente en el primer bloque IA.
    # ── NO redefinir aquí ─────────────────────────────────────────────────

    def _ia_llamar_ollama(self, pregunta):
        """Llama a Ollama local via urllib. Sin costo, sin cuenta."""
        import urllib.request, urllib.error
        # Snapshot de turnos previos — el append user+assistant se hace
        # solo si hay respuesta exitosa, garantizando siempre pares completos.
        historial = list(self._ia_historial[-4:])
        payload = json.dumps({
            "model":    self._ia_modelo_ollama,
            "messages": [{"role": "system", "content": self._IA_SISTEMA}] + historial
                        + [{"role": "user", "content": pregunta}],
            "stream":   False,
            "keep_alive": "10m",
            "options": {
                "num_predict": 150,
                "num_ctx":     2048,
                "temperature": 0.5,
                "top_k":       10,
            }
        }).encode("utf-8")
        req = urllib.request.Request(
            "http://localhost:11434/api/chat",
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST"
        )
        try:
            with urllib.request.urlopen(req, timeout=15) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                respuesta = data["message"]["content"]
                # Registrar par completo user→assistant solo si hay respuesta
                if respuesta:
                    self._ia_historial.append({"role": "user",      "content": pregunta})
                    self._ia_historial.append({"role": "assistant", "content": respuesta})
                return respuesta
        except Exception:
            with self._ia_lock:  # PUNTO 9
                self._ia_ollama_ok = False
            return None

    # CORRECCIÓN: _ia_fallback duplicado eliminado.
    # La definición correcta (con scoring y normalización) ya existe en línea ~2548.
    # Esta segunda copia era idéntica pero su posición hacía que Python la usara
    # como definitiva, sin riesgo aquí porque el contenido es igual; se elimina
    # igualmente para claridad y evitar futuros problemas de mantenimiento.

    def _ia_responder(self, pregunta):
        """PUNTO 6: Sin doble try/except. _ia_llamar_ollama ya maneja errores."""
        with self._ia_lock:  # PUNTO 9: lectura segura
            ollama_ok = self._ia_ollama_ok
        if ollama_ok:
            resp = self._ia_llamar_ollama(pregunta)
            if resp:
                return resp
        return self._ia_fallback(pregunta)


if __name__ == "__main__":
    # "root" ya fue creado arriba, junto con la pantalla de carga,
    # para que esta apareciera de inmediato al abrir el programa.
    app = AnalizadorCientificoHJ(root)
    _arg_nano = next((a for a in _sys.argv[1:] if a.lower().endswith(NANO_EXT) and os.path.isfile(a)), None)
    if _arg_nano:            # doble clic sobre un archivo .nano
        root.after(900, lambda: app.cargar_proyecto(_arg_nano))
    root.mainloop()
