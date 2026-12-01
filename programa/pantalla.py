"""Tamaño y escala de las ventanas según la pantalla donde se ejecuta el agente.

Los diseños se pensaron para una pantalla de 1080 px de alto. En pantallas más chicas (portátiles de 768 px) las
fuentes bajan y la ventana se recorta a lo disponible; en pantallas más grandes las fuentes suben, con un límite
para que el texto no se vuelva desmesurado.
"""

REF_ALTO = 1080
ESCALA_MIN, ESCALA_MAX = 0.8, 1.3
MARGEN = 0.92          # fracción de la pantalla que ocupa una ventana como máximo (deja espacio a la barra de tareas)


def escala(ventana):
    """Factor de escala de fuentes y medidas: 1.0 en una pantalla de 1080 px de alto."""
    try:
        alto = ventana.winfo_screenheight()
    except Exception:
        alto = REF_ALTO
    return max(ESCALA_MIN, min(ESCALA_MAX, (alto or REF_ALTO) / REF_ALTO))


def tam(valor, factor):
    """Tamaño de fuente escalado (nunca menos de 7 pt)."""
    return max(7, round(valor * factor))


def tamano(ventana, ancho, alto, min_ancho, min_alto, centrar_arriba=True):
    """Fija el tamaño de la ventana (ideal: ancho x alto) sin pasar de la pantalla disponible y la centra."""
    sw, sh = ventana.winfo_screenwidth(), ventana.winfo_screenheight()
    max_w, max_h = int(sw * MARGEN), int(sh * MARGEN)
    w = min(ancho, max_w)
    h = min(alto, max_h)
    mw, mh = min(min_ancho, w), min(min_alto, h)
    x = max(0, (sw - w) // 2)
    y = max(0, ((sh - h) // 3) if centrar_arriba else (sh - h) // 2)
    ventana.geometry(f'{w}x{h}+{x}+{y}')
    ventana.minsize(mw, mh)


def ajustar_contenido(ventana):
    """Para ventanas sin tamaño fijo: si el contenido pide más de lo que cabe, se limita al tamaño de la pantalla."""
    ventana.update_idletasks()
    sw, sh = ventana.winfo_screenwidth(), ventana.winfo_screenheight()
    w = min(ventana.winfo_reqwidth(), int(sw * MARGEN))
    h = min(ventana.winfo_reqheight(), int(sh * MARGEN))
    x = max(0, (sw - w) // 2); y = max(0, (sh - h) // 3)
    ventana.geometry(f'{w}x{h}+{x}+{y}')
