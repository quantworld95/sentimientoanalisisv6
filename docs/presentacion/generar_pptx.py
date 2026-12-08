"""Genera docs/presentacion_sentimiento.pptx (14 diapositivas).

Uso (desde la raíz):
    python docs/presentacion/extraer_graficos.py   # una vez, saca los gráficos del notebook
    python docs/presentacion/generar_pptx.py

Las cifras salen del notebook ejecutado (notebooks/eda_y_experimentos.ipynb)
y de data/processed/stats.json / docs/informe.md. Los gráficos se leen de
docs/presentacion/img/. Las capturas de la aplicación se pegan en los
recuadros punteados (diapositivas 2, 3 y 13).
"""
import re
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

AQUI = Path(__file__).resolve().parent
IMG = AQUI / "img"
SALIDA = AQUI.parent / "presentacion_sentimiento.pptx"

# ---------- paleta azul ----------
NAVY = RGBColor(0x0B, 0x25, 0x45)
AZUL = RGBColor(0x1D, 0x4E, 0x89)
MEDIO = RGBColor(0x3A, 0x7C, 0xC4)
CLARO = RGBColor(0xDC, 0xEA, 0xF8)
PALIDO = RGBColor(0xF1, 0xF6, 0xFC)
BLANCO = RGBColor(0xFF, 0xFF, 0xFF)
TEXTO = RGBColor(0x1B, 0x2A, 0x3A)
GRIS = RGBColor(0x5B, 0x6B, 0x7B)
LINEA = RGBColor(0xB9, 0xCD, 0xE4)
FUENTE = "Calibri"

TOTAL = 14
ANCHO, ALTO = 13.333, 7.5
MARGEN = 0.6
ANCHO_UTIL = ANCHO - 2 * MARGEN

prs = Presentation()
prs.slide_width = Inches(ANCHO)
prs.slide_height = Inches(ALTO)
LAYOUT_VACIO = prs.slide_layouts[6]


# ---------- utilidades ----------
def rect(slide, x, y, w, h, relleno=None, linea=None, grosor=1.0, redondo=False, dash=False):
    forma = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if redondo else MSO_SHAPE.RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h),
    )
    if redondo:
        forma.adjustments[0] = 0.08
    if relleno is None:
        forma.fill.background()
    else:
        forma.fill.solid()
        forma.fill.fore_color.rgb = relleno
    if linea is None:
        forma.line.fill.background()
    else:
        forma.line.color.rgb = linea
        forma.line.width = Pt(grosor)
        if dash:
            forma.line.dash_style = MSO_LINE.DASH
    forma.shadow.inherit = False
    return forma


def _nb(t):
    """Espacio no separable en miles (48 000) para que la cifra no se parta en dos líneas."""
    return re.sub(r"(?<=\d) (?=\d{3}\b)", "\u00a0", t)


def _estilo_run(run, size, bold, color, italic):
    run.text = _nb(run.text)
    run.font.name = FUENTE
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color


def _vineta(p, sangria=0.2):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(sangria))))
    pPr.set("indent", str(-int(Inches(sangria))))
    bu = pPr.makeelement(qn("a:buChar"), {"char": "•"})
    pPr.append(bu)


def texto(slide, x, y, w, h, parrafos, size=14, bold=False, color=TEXTO, align=PP_ALIGN.LEFT,
          anchor=MSO_ANCHOR.TOP, italic=False, espacio=4, vinetas=False, forma=None, margen=0.05):
    """parrafos: str | list[str | list[(texto, dict)]]. dict: bold, color, size, italic."""
    if forma is None:
        forma = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = forma.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(margen)
    tf.margin_top = tf.margin_bottom = Inches(0.03)
    if isinstance(parrafos, str):
        parrafos = [parrafos]
    for i, par in enumerate(parrafos):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(espacio)
        runs = [(par, {})] if isinstance(par, str) else par
        for t, estilo in runs:
            r = p.add_run()
            r.text = t
            _estilo_run(r, estilo.get("size", size), estilo.get("bold", bold),
                        estilo.get("color", color), estilo.get("italic", italic))
        if vinetas:
            _vineta(p)
    return forma


def caja_texto(slide, x, y, w, h, parrafos, relleno=PALIDO, linea=None, **kw):
    """Rectángulo redondeado con texto dentro."""
    f = rect(slide, x, y, w, h, relleno, linea, redondo=True)
    kw.setdefault("margen", 0.15)
    texto(slide, x, y, w, h, parrafos, forma=f, **kw)
    return f


def nueva(numero, seccion, titulo, notas=""):
    s = prs.slides.add_slide(LAYOUT_VACIO)
    rect(s, 0.45, 0.42, 0.09, 0.82, relleno=MEDIO)
    texto(s, MARGEN, 0.34, 9, 0.3, seccion.upper(), size=12, bold=True, color=MEDIO)
    texto(s, MARGEN, 0.62, ANCHO_UTIL, 0.7, titulo, size=28, bold=True, color=NAVY)
    rect(s, 0.45, 7.02, ANCHO - 0.9, 0.012, relleno=LINEA)
    texto(s, MARGEN, 7.06, 9, 0.3, "Análisis de sentimiento de reseñas de restaurantes · UAGRM",
          size=10, color=GRIS)
    texto(s, ANCHO - MARGEN - 1.5, 7.06, 1.5, 0.3, f"{numero} / {TOTAL}", size=10, color=GRIS,
          align=PP_ALIGN.RIGHT)
    if notas:
        s.notes_slide.notes_text_frame.text = notas
    return s


def imagen(slide, nombre, x, y, w, h, tarjeta=True):
    """Coloca la imagen ajustada y centrada dentro del recuadro (x, y, w, h)."""
    ruta = IMG / nombre
    if tarjeta:
        rect(slide, x, y, w, h, relleno=BLANCO, linea=LINEA, grosor=0.75, redondo=True)
    pad = 0.08
    ancho_px, alto_px = Image.open(ruta).size
    ratio = ancho_px / alto_px
    iw, ih = w - 2 * pad, h - 2 * pad
    if iw / ih > ratio:
        pw, ph = ih * ratio, ih
    else:
        pw, ph = iw, iw / ratio
    slide.shapes.add_picture(str(ruta), Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2),
                             Inches(pw), Inches(ph))


def marcador_captura(slide, x, y, w, h, titulo, detalle):
    f = rect(slide, x, y, w, h, relleno=PALIDO, linea=MEDIO, grosor=1.5, redondo=True, dash=True)
    texto(slide, x, y, w, h, [
        [("Captura de la aplicación", {"bold": True, "size": 16, "color": AZUL})],
        [(titulo, {"size": 13, "color": TEXTO})],
        [(detalle, {"size": 11, "color": GRIS, "italic": True})],
    ], forma=f, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margen=0.2)


def decision(slide, x, y, w, h, etiqueta, mensaje, size=14):
    f = rect(slide, x, y, w, h, relleno=NAVY, redondo=True)
    texto(slide, x, y, w, h, [[
        (etiqueta + "  ", {"bold": True, "color": RGBColor(0x8F, 0xC1, 0xF2), "size": size - 2}),
        (mensaje, {"color": BLANCO, "size": size}),
    ]], forma=f, anchor=MSO_ANCHOR.MIDDLE, margen=0.18)


def circulo(slide, x, y, d, etiqueta, relleno=AZUL, size=14):
    c = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
    c.fill.solid()
    c.fill.fore_color.rgb = relleno
    c.line.fill.background()
    c.shadow.inherit = False
    texto(slide, x, y, d, d, etiqueta, forma=c, size=size, bold=True, color=BLANCO,
          align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margen=0)


def tabla(slide, x, y, w, filas, anchos, alto_fila=0.4, size=12, cab_size=None,
          alinear=None, negrita_ultima_col=False, resaltar_fila=None):
    n_filas, n_cols = len(filas), len(filas[0])
    gf = slide.shapes.add_table(n_filas, n_cols, Inches(x), Inches(y), Inches(w),
                                Inches(alto_fila * n_filas))
    t = gf.table
    total = sum(anchos)
    for j, a in enumerate(anchos):
        t.columns[j].width = Inches(w * a / total)
    for i in range(n_filas):
        t.rows[i].height = Inches(alto_fila)
        for j in range(n_cols):
            celda = t.cell(i, j)
            celda.margin_left = celda.margin_right = Inches(0.08)
            celda.margin_top = celda.margin_bottom = Inches(0.03)
            celda.vertical_anchor = MSO_ANCHOR.MIDDLE
            celda.fill.solid()
            es_cab = i == 0
            if es_cab:
                celda.fill.fore_color.rgb = AZUL
            elif resaltar_fila is not None and i == resaltar_fila:
                celda.fill.fore_color.rgb = CLARO
            else:
                celda.fill.fore_color.rgb = BLANCO if i % 2 else PALIDO
            tf = celda.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = (alinear[j] if alinear else PP_ALIGN.LEFT)
            r = p.add_run()
            r.text = str(filas[i][j])
            _estilo_run(
                r, (cab_size or size) if es_cab else size,
                es_cab or (j == 0) or (resaltar_fila == i) or (negrita_ultima_col and j == n_cols - 1),
                BLANCO if es_cab else TEXTO, False,
            )
    return gf


def tira_pipeline(slide, y, activos):
    pasos = ["Normalizar", "Tokenizar", "Stop words", "Stemming", "N-gramas", "TF-IDF", "Modelo"]
    w = ANCHO_UTIL / len(pasos)
    for i, nombre in enumerate(pasos):
        forma = slide.shapes.add_shape(MSO_SHAPE.CHEVRON if i else MSO_SHAPE.PENTAGON,
                                       Inches(MARGEN + i * w), Inches(y), Inches(w + 0.05), Inches(0.46))
        forma.adjustments[0] = 0.28
        forma.fill.solid()
        activo = i in activos
        forma.fill.fore_color.rgb = AZUL if activo else CLARO
        forma.line.color.rgb = BLANCO
        forma.line.width = Pt(1.5)
        forma.shadow.inherit = False
        texto(slide, 0, 0, 0, 0, nombre, forma=forma, size=12, bold=True,
              color=BLANCO if activo else MEDIO, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
              margen=0.02)


# =====================================================================
# 1. Portada y problema
# =====================================================================
s = prs.slides.add_slide(LAYOUT_VACIO)
rect(s, 0, 0, ANCHO, ALTO, relleno=NAVY)
rect(s, 8.1, 0, ANCHO - 8.1, ALTO, relleno=AZUL)
rect(s, 0.6, 1.25, 0.09, 2.55, relleno=MEDIO)
texto(s, 0.9, 0.55, 7, 0.4, "TÓPICOS Y PROGRAMACIÓN AVANZADA · UAGRM", size=13, bold=True,
      color=RGBColor(0x8F, 0xC1, 0xF2))
texto(s, 0.9, 1.2, 6.9, 1.9, "Análisis de sentimiento de reseñas de restaurantes", size=40,
      bold=True, color=BLANCO)
texto(s, 0.9, 3.05, 6.9, 1.0,
      "«De cientos de reseñas sin leer a saber en segundos dónde están las quejas»",
      size=20, italic=True, color=RGBColor(0xBF, 0xDB, 0xF7))
texto(s, 0.9, 5.7, 6.9, 0.9, [
    [("Paul Moreno Montenegro", {"bold": True})],
    [("Nataly Condori Verbo", {"bold": True})],
], size=16, color=BLANCO, espacio=2)
texto(s, 8.6, 0.6, 4.2, 0.4, "EL PROBLEMA", size=13, bold=True, color=RGBColor(0x8F, 0xC1, 0xF2))
texto(s, 8.6, 1.05, 4.2, 2.3, [
    "Un restaurante acumula reseñas en Google y TripAdvisor más rápido de lo que se pueden leer.",
    "Las quejas quedan mezcladas con los elogios y se atienden tarde.",
], size=17, color=BLANCO, espacio=10)
for i, (cifra, rotulo) in enumerate([("1 258 435", "reseñas en el dataset"),
                                      ("9 871", "restaurantes de Lima"),
                                      ("Google + TripAdvisor", "fuentes, 2010 a 2021")]):
    yy = 3.8 + i * 1.0
    rect(s, 8.6, yy, 4.2, 0.85, relleno=NAVY, redondo=True)
    texto(s, 8.75, yy + 0.04, 3.9, 0.45, cifra, size=22 if i < 2 else 18, bold=True, color=BLANCO)
    texto(s, 8.75, yy + 0.47, 3.9, 0.35, rotulo, size=12, color=RGBColor(0xBF, 0xDB, 0xF7))
s.notes_slide.notes_text_frame.text = (
    "Presentar el problema desde el restaurante: las reseñas llegan más rápido de lo que alguien "
    "puede leerlas y las quejas se pierden entre los elogios. El dataset tiene más de un millón de "
    "reseñas, imposible de leer a mano.")

# =====================================================================
# 2. Qué es y para quién
# =====================================================================
s = nueva(2, "Producto", "Un sistema que lee la reseña y dice cómo se siente el cliente",
          "Qué hace: recibe una reseña en español y devuelve negativa, neutra o positiva con la "
          "probabilidad de cada clase. Mencionar los tres perfiles de usuario. Aclarar el alcance: "
          "sentimiento general, no por aspecto.")
texto(s, MARGEN, 1.5, 6.9, 0.35, "QUÉ HACE", size=12, bold=True, color=MEDIO)
texto(s, MARGEN, 1.8, 6.9, 0.8,
      "Clasifica cada reseña en español en una de tres clases y entrega la probabilidad de cada una.",
      size=16, color=TEXTO)
for i, (nombre, tono) in enumerate([("Negativa", NAVY), ("Neutra", MEDIO), ("Positiva", RGBColor(0x4A, 0x90, 0xD9))]):
    caja_texto(s, MARGEN + i * 2.3, 2.7, 2.15, 0.55, nombre, relleno=tono, size=16, bold=True,
               color=BLANCO, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
texto(s, MARGEN, 3.55, 6.9, 0.35, "PARA QUIÉN", size=12, bold=True, color=MEDIO)
perfiles = [
    ("Dueño o gerente", "Ve cómo se sienten los clientes sin leer todas las reseñas."),
    ("Encargado de atención", "Prioriza las quejas negativas y responde primero."),
    ("Quien administra varios locales", "Compara restaurantes por sentimiento."),
]
for i, (rol, desc) in enumerate(perfiles):
    yy = 3.9 + i * 0.78
    rect(s, MARGEN, yy, 6.9, 0.68, relleno=PALIDO, redondo=True)
    rect(s, MARGEN, yy, 0.08, 0.68, relleno=AZUL)
    texto(s, MARGEN + 0.2, yy + 0.02, 6.6, 0.3, rol, size=14, bold=True, color=AZUL)
    texto(s, MARGEN + 0.2, yy + 0.32, 6.6, 0.34, desc, size=13, color=TEXTO)
marcador_captura(s, 7.9, 1.5, 4.85, 4.65, "Pestaña «Analizar reseña»",
                 "clase y probabilidades de una reseña")
caja_texto(s, MARGEN, 6.3, ANCHO_UTIL, 0.55, [[
    ("Alcance: ", {"bold": True, "color": AZUL}),
    ("el sentimiento general de la reseña. No indica si la queja es de la comida, del precio o de la atención.", {}),
]], relleno=CLARO, size=13, anchor=MSO_ANCHOR.MIDDLE)

# =====================================================================
# 3. Funciones y beneficios
# =====================================================================
s = nueva(3, "Producto", "Cuatro funciones para pasar de leer reseñas a decidir",
          "Cada función se cuenta como algo que el usuario hace. Cerrar con los tres beneficios y la "
          "nota de honestidad: dice cómo se siente el cliente, no de qué se queja.")
funciones = [
    ("Analizar una reseña", "Pega una reseña y sabe al instante cómo se siente el cliente."),
    ("Subir un archivo", "Revisa hasta 500 reseñas de una vez (.txt o .csv), con resumen por clase."),
    ("Ver restaurantes", "Mira qué locales tienen más quejas, con filtros por nombre, comida y distrito."),
    ("Consultar métricas", "Sabe cuánto puede confiar en el sistema: accuracy, F1 y matriz de confusión."),
]
for i, (titulo, desc) in enumerate(funciones):
    yy = 1.5 + i * 1.0
    rect(s, MARGEN, yy, 7.0, 0.88, relleno=PALIDO, redondo=True)
    circulo(s, MARGEN + 0.15, yy + 0.18, 0.52, str(i + 1))
    texto(s, MARGEN + 0.85, yy + 0.04, 6.0, 0.32, titulo, size=15, bold=True, color=AZUL)
    texto(s, MARGEN + 0.85, yy + 0.36, 6.05, 0.5, desc, size=12.5, color=TEXTO)
marcador_captura(s, 7.9, 1.5, 4.85, 3.2, "Pestaña «Restaurantes» o «Métricas»",
                 "sentimiento por restaurante")
caja_texto(s, 7.9, 4.85, 4.85, 0.65, [[
    ("Siguiente paso: ", {"bold": True, "color": AZUL}),
    ("análisis por aspectos (comida, precio, atención).", {}),
]], relleno=CLARO, size=12.5, anchor=MSO_ANCHOR.MIDDLE)
texto(s, MARGEN, 5.6, 4, 0.3, "BENEFICIOS", size=12, bold=True, color=MEDIO)
for i, (t1, t2) in enumerate([("Ver en segundos", "cómo se sienten los clientes"),
                              ("Priorizar", "las quejas más negativas"),
                              ("Atender antes", "lo que hoy se atiende tarde")]):
    xx = MARGEN + i * (ANCHO_UTIL / 3)
    f = rect(s, xx, 5.9, ANCHO_UTIL / 3 - 0.15, 0.95, relleno=AZUL, redondo=True)
    texto(s, xx, 5.9, ANCHO_UTIL / 3 - 0.15, 0.95, [
        [(t1, {"bold": True, "size": 18, "color": BLANCO})],
        [(t2, {"size": 13, "color": RGBColor(0xBF, 0xDB, 0xF7)})],
    ], forma=f, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# =====================================================================
# 4. Dataset y etiqueta
# =====================================================================
s = nueva(4, "Técnica · Datos", "Dataset: 1,26 millones de reseñas de restaurantes de Lima",
          "Peruvian Food Reviews de Kaggle. Explicar cómo se convierten las estrellas en clases y por "
          "qué el 3★ es neutro.")
filas = [
    ("Fuente", "Peruvian Food Reviews (Kaggle, autor lazaro97). Google Places y TripAdvisor, de 2010 a 2021"),
    ("Tamaño", "reviews.csv, 159 MB: 1 258 435 filas y 9 871 restaurantes"),
    ("Columnas usadas", "review (texto), score (estrellas 1 a 5) y service (restaurante)"),
    ("Licencia", "No especificada en Kaggle; uso académico. Descargado el 28/10/2026"),
    ("Repositorio", "El CSV no se sube: data/raw/ está en .gitignore"),
]
for i, (k, v) in enumerate(filas):
    yy = 1.55 + i * 0.95
    rect(s, MARGEN, yy, 6.4, 0.82, relleno=PALIDO, redondo=True)
    rect(s, MARGEN, yy, 0.08, 0.82, relleno=AZUL)
    texto(s, MARGEN + 0.2, yy + 0.03, 6.1, 0.3, k, size=13, bold=True, color=AZUL)
    texto(s, MARGEN + 0.2, yy + 0.32, 6.1, 0.5, v, size=12.5, color=TEXTO)
texto(s, 7.5, 1.5, 5.2, 0.35, "DE ESTRELLAS A CLASE", size=12, bold=True, color=MEDIO)
etiquetas = [("1–2 ★", "Negativo", NAVY), ("3 ★", "Neutro", MEDIO), ("4–5 ★", "Positivo", RGBColor(0x4A, 0x90, 0xD9))]
for i, (est, cl, col) in enumerate(etiquetas):
    yy = 1.95 + i * 1.1
    caja_texto(s, 7.5, yy, 1.9, 0.9, est, relleno=CLARO, size=24, bold=True, color=AZUL,
               align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    rect(s, 9.4, yy + 0.38, 0.5, 0.14, relleno=LINEA)
    caja_texto(s, 9.9, yy, 2.85, 0.9, cl, relleno=col, size=22, bold=True, color=BLANCO,
               align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
caja_texto(s, 7.5, 5.4, 5.25, 1.0,
           "El 3★ se trata como neutro porque esas reseñas suelen mezclar elogio y queja.",
           relleno=CLARO, size=13.5, color=TEXTO, anchor=MSO_ANCHOR.MIDDLE)

# =====================================================================
# 5. Análisis exploratorio
# =====================================================================
s = nueva(5, "Técnica · Análisis exploratorio", "Cada hallazgo del EDA se convirtió en una decisión",
          "Recorrer la tabla de arriba abajo: hallazgo, dato y decisión. Los gráficos muestran el desbalance "
          "y por qué «no» no es una stop word. Cerrar con el dataset de entrenamiento.")
tabla(s, MARGEN, 1.5, 6.55, [
    ("Hallazgo", "Dato", "Decisión"),
    ("Sin texto", "503 369 de 1 258 435 (40 %)", "Se eliminan"),
    ("Desbalance", "Positivo 79 %, neutro 12 %, negativo 9 %", "Muestra balanceada y F1-macro"),
    ("Reseñas cortas", "Mediana de 7 palabras; 22 % con menos de 3", "Se descartan (quedan 588 340)"),
    ("Duplicados y contradicciones", "2 715 textos con clases distintas", "Se quitan; dedup. antes del split (537 838 únicas)"),
    ("Palabras frecuentes", "«no» domina en las negativas", "No es stop word"),
], anchos=[1.5, 2.3, 2.4], alto_fila=0.66, size=11, cab_size=12)
imagen(s, "1.2_1_celda7.png", 7.35, 1.5, 5.4, 1.95)
imagen(s, "1.5_1_celda16.png", 7.35, 3.55, 5.4, 1.95)
texto(s, 7.35, 5.52, 5.4, 0.3, "Clases (arriba) y palabras más frecuentes por clase (abajo)", size=11,
      color=GRIS, italic=True, align=PP_ALIGN.CENTER)
decision(s, MARGEN, 5.95, ANCHO_UTIL, 0.9, "ENTRENAMIENTO",
         "20 000 reseñas por clase · split 80/20 estratificado, semilla 42 → 48 000 para entrenar "
         "(16 000 por clase) y 12 000 para prueba (4 000 por clase)", size=14)

# =====================================================================
# 6. Normalización, tokenización y stop words
# =====================================================================
s = nueva(6, "Técnica · Pipeline de NLP", "Pipeline de NLP: preparar el texto antes de medir",
          "El modelo guardado aplica toda esta cadena y recibe el texto crudo. Resaltar que no se quitan "
          "las negaciones: sin «no», «no me gustó» quedaría como «gustó».")
tira_pipeline(s, 1.5, activos=[0, 1, 2])
pasos = [
    ("Normalización", "Minúsculas; quita URLs, tildes (conserva la ñ), números, signos y emojis; "
                      "reduce letras repetidas.",
     "«riquísimaaa»", "«riquisimaa»", "Une variantes de la misma palabra. La ñ cambia el significado (año ≠ ano)."),
    ("Tokenización", "Separación por espacios. Tras normalizar ya no quedan signos.",
     "«la comida muy rica»", "[la, comida, muy, rica]", "Cada palabra pasa a ser una unidad."),
    ("Stop words", "Lista de NLTK en español, sin quitar las negaciones ni los intensificadores.",
     "«no me gusto»", "«no gusto»", "Sin «no» quedaría «gusto» y se invertiría el sentido."),
]
ancho_p = (ANCHO_UTIL - 0.5) / 3
for i, (nombre, que, antes, despues, porque) in enumerate(pasos):
    xx = MARGEN + i * (ancho_p + 0.25)
    rect(s, xx, 2.3, ancho_p, 3.45, relleno=PALIDO, redondo=True)
    texto(s, xx + 0.1, 2.38, ancho_p - 0.2, 0.4, nombre, size=18, bold=True, color=AZUL)
    texto(s, xx + 0.1, 2.82, ancho_p - 0.2, 1.0, que, size=12.5, color=TEXTO)
    caja_texto(s, xx + 0.15, 3.85, ancho_p - 0.3, 0.42, [[("Antes  ", {"bold": True, "color": GRIS, "size": 11}), (antes, {})]],
               relleno=BLANCO, linea=LINEA, size=13, anchor=MSO_ANCHOR.MIDDLE)
    caja_texto(s, xx + 0.15, 4.33, ancho_p - 0.3, 0.42, [[("Después  ", {"bold": True, "color": GRIS, "size": 11}), (despues, {"bold": True, "color": AZUL})]],
               relleno=BLANCO, linea=LINEA, size=13, anchor=MSO_ANCHOR.MIDDLE)
    texto(s, xx + 0.1, 4.88, ancho_p - 0.2, 0.85, porque, size=12, color=GRIS, italic=True)
decision(s, MARGEN, 5.95, ANCHO_UTIL, 0.9, "SE CONSERVAN",
         "no · ni · sin · nada · nunca · tampoco · muy · poco · mucho · más · pero  "
         "(negaciones, intensificadores y el contraste típico de las neutras)", size=14)

# =====================================================================
# 7. Stemming y n-gramas
# =====================================================================
s = nueva(7, "Técnica · Pipeline de NLP", "Stemming y n-gramas: dos decisiones sobre las palabras",
          "Primero se compara reducir las palabras a su raíz (stemming) frente a lematizar con spaCy: "
          "el F1 es casi igual, pero stemming es mucho más rápido. Después se prueban unigramas frente a "
          "unigramas + bigramas: los bigramas suben el F1-macro de 0,6875 a 0,7021. Validación cruzada de 5 folds.")
tira_pipeline(s, 1.5, activos=[3, 4])
mitad = (ANCHO_UTIL - 0.3) / 2
for i, (archivo, cap) in enumerate([("2.4_1_celda34.png", "Stemming frente a lematización"),
                                    ("2.5_1_celda40.png", "Unigramas frente a unigramas + bigramas")]):
    xx = MARGEN + i * (mitad + 0.3)
    imagen(s, archivo, xx, 2.2, mitad, 3.3)
decision(s, MARGEN, 5.65, mitad, 1.2, "STEMMING",
         "F1-macro 0,6875 frente a 0,6871 de la lematización (spaCy). Rinden igual y stemming es mucho "
         "más rápido, clave para reentrenar.", size=13)
decision(s, MARGEN + mitad + 0.3, 5.65, mitad, 1.2, "UNI + BIGRAMAS",
         "F1-macro 0,7021 frente a 0,6875 y accuracy 0,7052 frente a 0,6903. Capturan «no_gust» o "
         "«muy_buen». Van unidos con «_».", size=13)

# =====================================================================
# 8. TF-IDF
# =====================================================================
s = nueva(8, "Técnica · Pipeline de NLP", "TF-IDF: cuántos términos conservar",
          "Primero se varía solo el tope de vocabulario (max_features). Gana 200k con F1-macro 0,7026, "
          "pero la diferencia con todos los términos (0,7021) está dentro de la desviación: todas las "
          "opciones rinden casi igual. Después se compara 200k contra el filtro de frecuencia: gana 200k.")
tira_pipeline(s, 1.5, activos=[5])
for i, (archivo, cap) in enumerate([("2.6_2_celda49.png", ""), ("2.6_3_celda52.png", "")]):
    xx = MARGEN + i * (mitad + 0.3)
    imagen(s, archivo, xx, 2.2, mitad, 3.3)
texto(s, MARGEN, 5.55, mitad, 0.3, "1) F1-macro según max_features", size=12, bold=True, color=AZUL,
      align=PP_ALIGN.CENTER)
texto(s, MARGEN + mitad + 0.3, 5.55, mitad, 0.3, "2) El mejor max_features frente al filtro de frecuencia",
      size=12, bold=True, color=AZUL, align=PP_ALIGN.CENTER)
decision(s, MARGEN, 5.95, 7.9, 0.9, "CONFIGURACIÓN ELEGIDA",
         "min_df=1 · max_df=1.0 · max_features=200 000 (F1-macro 0,7026). "
         "ngram_range=(1,1): los bigramas ya vienen armados.", size=13)
caja_texto(s, MARGEN + 8.05, 5.95, ANCHO_UTIL - 8.05, 0.9,
           "Las diferencias caen dentro de la desviación entre folds (≈0,005): todas rinden casi igual.",
           relleno=CLARO, size=12, anchor=MSO_ANCHOR.MIDDLE)

# =====================================================================
# 9. Modelos: pipeline fijado y GridSearch
# =====================================================================
s = nueva(9, "Técnica · Modelos", "Con el texto ya fijado, cada modelo busca su mejor hiperparámetro",
          "El texto y el TF-IDF quedan fijos. Naive Bayes y regresión logística se ajustan por separado con "
          "GridSearchCV de 5 folds y F1-macro. El conjunto de prueba no se usa para elegir nada. Notar que "
          "alpha=1 es el borde del grid y la curva seguía subiendo.")
texto(s, MARGEN, 1.45, 6, 0.3, "PIPELINE FIJADO", size=12, bold=True, color=MEDIO)
fijos = ["Normalización + stop words", "Stemming", "Uni + bigramas", "TF-IDF (200 000)", "5 folds · semilla 42"]
w_f = ANCHO_UTIL / len(fijos)
for i, t in enumerate(fijos):
    caja_texto(s, MARGEN + i * w_f, 1.8, w_f - 0.12, 0.55, t, relleno=AZUL, size=12.5, bold=True,
               color=BLANCO, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margen=0.05)
imagen(s, "3.1_1_celda60.png", MARGEN, 2.6, 7.3, 3.0)
tabla(s, 8.1, 2.6, 4.65, [
    ("Modelo", "Parámetro", "Valores", "Mejor"),
    ("Regresión logística", "C", "0,1 · 0,5 · 1 · 2 · 5 · 10", "0,5"),
    ("Naive Bayes", "alpha", "0,01 · 0,1 · 0,5 · 1", "1"),
], anchos=[1.45, 1.1, 1.75, 0.65], alto_fila=0.62, size=11, cab_size=11, negrita_ultima_col=True,
    alinear=[PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.CENTER])
caja_texto(s, 8.1, 4.6, 4.65, 1.0, [
    [("F1-macro del mejor valor (CV): ", {"bold": True, "color": AZUL})],
    [("Regresión logística 0,7029 · Naive Bayes 0,6926", {})],
], relleno=CLARO, size=12.5, anchor=MSO_ANCHOR.MIDDLE)
decision(s, MARGEN, 5.85, ANCHO_UTIL, 1.0, "GRIDSEARCHCV",
         "5 folds estratificados y F1-macro, cada modelo por separado. Este puntaje no elige al modelo "
         "de producción. Nota: alpha = 1 es el borde del grid y la curva seguía subiendo.", size=13)

# =====================================================================
# 10. Comparación de mejores versiones
# =====================================================================
s = nueva(10, "Técnica · Modelos", "Mejores versiones frente a frente: gana la regresión logística",
          "Se compara la mejor versión de cada modelo con los mismos folds y la misma semilla, solo con "
          "entrenamiento. La regresión logística gana en las cuatro métricas. La línea base predice siempre "
          "la misma clase. El conjunto de prueba no participa.")
imagen(s, "3.2_1_celda63.png", MARGEN, 1.5, 6.5, 3.45)
texto(s, 7.4, 1.45, 5.3, 0.3, "VALIDACIÓN CRUZADA · MEDIA ± DESVIACIÓN (5 FOLDS)", size=11, bold=True,
      color=MEDIO)
tabla(s, 7.4, 1.8, 5.35, [
    ("Métrica", "Naive Bayes", "Reg. logística", "Línea base"),
    ("Accuracy", "0,6956 ± 0,0049", "0,7064 ± 0,0057", "0,3333"),
    ("F1-macro", "0,6926 ± 0,0051", "0,7029 ± 0,0058", "0,1667"),
    ("Precision-macro", "0,6910 ± 0,0052", "0,7013 ± 0,0059", "0,1111"),
    ("Recall-macro", "0,6956 ± 0,0049", "0,7064 ± 0,0057", "0,3333"),
], anchos=[1.45, 1.4, 1.4, 1.0], alto_fila=0.5, size=11, cab_size=11,
    alinear=[PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.CENTER])
caja_texto(s, 7.4, 4.45, 5.35, 0.5, "Línea base: predecir siempre la misma clase.",
           relleno=PALIDO, size=12, color=GRIS, italic=True, anchor=MSO_ANCHOR.MIDDLE)
decision(s, MARGEN, 5.3, ANCHO_UTIL, 1.55, "DECISIÓN",
         "Gana la regresión logística con C = 0,5: +0,0103 de F1-macro sobre Naive Bayes (unas 1,9 "
         "desviaciones, no es ruido de un fold) y +0,536 sobre la línea base. Además entrega "
         "probabilidades por clase, que la aplicación muestra.", size=17)

# =====================================================================
# 11. Entrenamiento y evaluación en prueba
# =====================================================================
s = nueva(11, "Técnica · Modelos", "Entrenamiento con 48 000 reseñas, evaluación única en 12 000",
          "Con todo fijado, el modelo se entrena con el conjunto de entrenamiento y se evalúa una sola vez "
          "con el de prueba. Accuracy 0,7087 y F1-macro 0,7056. El neutro es la clase más débil. La matriz "
          "muestra que negativo y positivo casi no se confunden entre sí.")
ancho_a, ancho_b, ancho_c = 3.75, 4.35, 3.55
x_a = MARGEN
x_b = x_a + ancho_a + 0.225
x_c = x_b + ancho_b + 0.225
rect(s, x_a, 1.5, ancho_a, 5.35, relleno=PALIDO, redondo=True)
texto(s, x_a + 0.1, 1.55, ancho_a - 0.2, 0.35, "FIJADO ANTES DE EVALUAR", size=12, bold=True, color=MEDIO)
texto(s, x_a + 0.1, 1.95, ancho_a - 0.2, 4.8, [
    [("Datos: ", {"bold": True, "color": AZUL}), ("48 000 de entrenamiento y 12 000 de prueba (4 000 por clase)", {})],
    [("Texto: ", {"bold": True, "color": AZUL}), ("stemming + unigramas y bigramas", {})],
    [("TF-IDF: ", {"bold": True, "color": AZUL}), ("min_df=1, max_df=1.0, max_features=200 000", {})],
    [("Modelo: ", {"bold": True, "color": AZUL}), ("regresión logística, C=0,5, max_iter=1000", {})],
    [("Semilla: ", {"bold": True, "color": AZUL}), ("42 en el split y en el modelo", {})],
    [("Evaluación: ", {"bold": True, "color": AZUL}), ("una sola vez; la prueba no se usó para elegir nada", {})],
], size=14, vinetas=True, espacio=11)
for i, (cifra, rot) in enumerate([("0,7087", "Accuracy"), ("0,7056", "F1-macro")]):
    xx = x_b + i * (ancho_b / 2 + 0.05)
    f = rect(s, xx, 1.5, ancho_b / 2 - 0.05, 1.05, relleno=AZUL, redondo=True)
    texto(s, xx, 1.5, ancho_b / 2 - 0.05, 1.05, [
        [(cifra, {"bold": True, "size": 28, "color": BLANCO})],
        [(rot, {"size": 12, "color": RGBColor(0xBF, 0xDB, 0xF7)})],
    ], forma=f, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
tabla(s, x_b, 2.75, ancho_b, [
    ("Clase", "Precision", "Recall", "F1"),
    ("Negativo", "0,7561", "0,7890", "0,7722"),
    ("Neutro", "0,6125", "0,5527", "0,5811"),
    ("Positivo", "0,7441", "0,7843", "0,7636"),
    ("Macro", "0,7042", "0,7087", "0,7056"),
], anchos=[1.3, 1.0, 1.0, 1.0], alto_fila=0.46, size=12, cab_size=12,
    alinear=[PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.CENTER], resaltar_fila=4)
caja_texto(s, x_b, 5.25, ancho_b, 1.6, [
    [("Línea base en prueba: ", {"bold": True, "color": AZUL}), ("accuracy 0,333 y F1-macro 0,167.", {})],
    [("El neutro es la clase más débil ", {"bold": True, "color": AZUL}), ("(F1 0,5811).", {})],
], relleno=CLARO, size=12.5, anchor=MSO_ANCHOR.MIDDLE, espacio=6)
imagen(s, "3.3_1_celda67.png", x_c, 1.5, ancho_c, 3.85)
texto(s, x_c, 5.4, ancho_c, 0.3, "Matriz de confusión (cada fila suma 4 000)", size=11, color=GRIS,
      italic=True, align=PP_ALIGN.CENTER)
caja_texto(s, x_c, 5.8, ancho_c, 1.05, "Negativo y positivo casi no se confunden entre sí: 164 y 144 errores.",
           relleno=PALIDO, size=12, anchor=MSO_ANCHOR.MIDDLE)

# =====================================================================
# 12. Análisis de errores
# =====================================================================
s = nueva(12, "Técnica · Errores", "El error se concentra en el neutro",
          "3 496 errores de 12 000. El neutro falla porque una reseña de 3 estrellas mezcla elogio y queja. "
          "El ejemplo de abajo es una reseña real del conjunto de prueba.")
for i, (cifra, rot) in enumerate([("3 496", "errores de 12 000"), ("29,1 %", "de error total"),
                                  ("1 789", "errores del neutro (de 4 000)")]):
    xx = MARGEN + i * (ANCHO_UTIL / 3)
    f = rect(s, xx, 1.5, ANCHO_UTIL / 3 - 0.15, 1.0, relleno=AZUL if i < 2 else NAVY, redondo=True)
    texto(s, xx, 1.5, ANCHO_UTIL / 3 - 0.15, 1.0, [
        [(cifra, {"bold": True, "size": 26, "color": BLANCO})],
        [(rot, {"size": 12, "color": RGBColor(0xBF, 0xDB, 0xF7)})],
    ], forma=f, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
datos = CategoryChartData()
datos.categories = ["Negativo", "Neutro", "Positivo"]
datos.add_series("Errores", (844, 1789, 863))
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(MARGEN), Inches(2.75),
                        Inches(5.4), Inches(3.0), datos)
ch = gf.chart
ch.has_legend = False
ch.has_title = True
ch.chart_title.text_frame.text = "Errores por clase real"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(13)
ch.chart_title.text_frame.paragraphs[0].runs[0].font.bold = True
ch.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = NAVY
plot = ch.plots[0]
plot.gap_width = 70
plot.has_data_labels = True
plot.data_labels.font.size = Pt(13)
plot.data_labels.font.bold = True
plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
for idx, col in enumerate([MEDIO, NAVY, MEDIO]):
    pt = plot.series[0].points[idx]
    pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = col
ch.value_axis.visible = False
ch.value_axis.has_major_gridlines = False
ch.category_axis.tick_labels.font.size = Pt(13)
ch.value_axis.maximum_scale = 2100
texto(s, 6.4, 2.75, 6.35, 0.3, "QUÉ PASA", size=12, bold=True, color=MEDIO)
texto(s, 6.4, 3.05, 6.35, 2.8, [
    [("El neutro es la clase difícil: ", {"bold": True, "color": AZUL}),
     ("de 4 000 acierta 2 211 y reparte el resto casi por igual: 874 hacia negativo y 915 hacia positivo.", {})],
    [("Los extremos se separan bien: ", {"bold": True, "color": AZUL}),
     ("solo 164 negativas se predicen positivas y 144 positivas, negativas.", {})],
    [("Causas típicas: ", {"bold": True, "color": AZUL}),
     ("ironía, elogio a la comida con crítica al servicio, y estrellas que no coinciden con el texto "
      "(ruido de la etiqueta).", {})],
], size=15, vinetas=True, espacio=11)
decision(s, MARGEN, 5.95, ANCHO_UTIL, 0.9, "EJEMPLO REAL",
         "«Excelentes productos, calidad de atención presencial deficiente.»  →  real: neutro · predicho: positivo",
         size=14)

# =====================================================================
# 13. Arquitectura
# =====================================================================
s = nueva(13, "Sistema", "Del CSV a una aplicación que cualquiera puede usar",
          "El flujo completo: preparación, entrenamiento, modelo guardado, API y frontend. La API carga el "
          "pipeline guardado y no reimplementa el NLP. Se reentrena con un solo comando.")
flujo = [("reviews.csv", "datos crudos"), ("prepare.py", "limpieza, etiquetas, split"),
         ("train.py", "NLP → TF-IDF → modelo"), ("modelo.joblib", "pipeline completo"),
         ("API · FastAPI", "carga el pipeline"), ("Frontend · React", "consume la API")]
w_fl = ANCHO_UTIL / len(flujo)
for i, (a, b) in enumerate(flujo):
    xx = MARGEN + i * w_fl
    f = rect(s, xx, 1.5, w_fl - 0.3, 0.95, relleno=AZUL if i in (3,) else (NAVY if i in (4, 5) else AZUL), redondo=True)
    texto(s, xx, 1.5, w_fl - 0.3, 0.95, [
        [(a, {"bold": True, "size": 13.5, "color": BLANCO})],
        [(b, {"size": 10.5, "color": RGBColor(0xBF, 0xDB, 0xF7)})],
    ], forma=f, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margen=0.03)
    if i < len(flujo) - 1:
        fl = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(xx + w_fl - 0.3), Inches(1.82), Inches(0.3), Inches(0.22))
        fl.fill.solid()
        fl.fill.fore_color.rgb = MEDIO
        fl.line.fill.background()
        fl.shadow.inherit = False
col_w = (ANCHO_UTIL - 0.5) / 3
x1, x2, x3 = MARGEN, MARGEN + col_w + 0.25, MARGEN + 2 * (col_w + 0.25)
texto(s, x1, 2.7, col_w, 0.3, "BACKEND · FASTAPI", size=12, bold=True, color=MEDIO)
tabla(s, x1, 3.0, col_w, [
    ("Ruta", "Función"),
    ("GET /health", "Estado de la API"),
    ("POST /predict", "Clase y probabilidades"),
    ("POST /predict/batch", "Hasta 500 reseñas"),
    ("POST /preprocess", "Pasos del NLP"),
    ("GET /metrics", "Métricas y matriz"),
    ("GET /restaurantes", "Catálogo y filtros"),
], anchos=[1.6, 1.8], alto_fila=0.4, size=11, cab_size=11)
caja_texto(s, x1, 5.9, col_w, 0.95, "Validación en español y 16 pruebas con pytest.", relleno=CLARO,
           size=12.5, anchor=MSO_ANCHOR.MIDDLE)
texto(s, x2, 2.7, col_w, 0.3, "FRONTEND · REACT 19 + VITE", size=12, bold=True, color=MEDIO)
for i, (t1, t2) in enumerate([("Analizar", "una reseña, con probabilidades y pasos del NLP"),
                              ("Subir archivo", "lote de reseñas con resumen por clase"),
                              ("Restaurantes", "sentimiento de sus reseñas"),
                              ("Métricas", "comparación de modelos y matriz (Recharts)")]):
    yy = 3.0 + i * 0.7
    rect(s, x2, yy, col_w, 0.6, relleno=PALIDO, redondo=True)
    rect(s, x2, yy, 0.08, 0.6, relleno=AZUL)
    texto(s, x2 + 0.18, yy + 0.02, col_w - 0.25, 0.58, [[(t1 + ": ", {"bold": True, "color": AZUL}), (t2, {})]],
          size=12, anchor=MSO_ANCHOR.MIDDLE)
caja_texto(s, x2, 5.9, col_w, 0.95, [[("Reproducible: ", {"bold": True, "color": AZUL}),
                                      ("python -m src.models.train va del CSV al modelo.", {})]],
           relleno=CLARO, size=12, anchor=MSO_ANCHOR.MIDDLE)
marcador_captura(s, x3, 2.7, col_w, 4.15, "Vista de la aplicación", "pestaña Restaurantes o Métricas")

# =====================================================================
# 14. Limitaciones, conclusiones y uso de IA
# =====================================================================
s = nueva(14, "Cierre", "Un buen clasificador de extremos, con el neutro como reto",
          "Limitaciones honestas, la conclusión con los números del modelo final y la declaración del uso "
          "de IA. Cada integrante puede explicar y modificar su parte.")
col_w = (ANCHO_UTIL - 0.5) / 3
bloques = [
    ("LIMITACIONES Y TRABAJO FUTURO", [
        [("No dice de qué se queja el cliente. ", {"bold": True, "color": AZUL}), ("Un análisis por aspectos (comida, precio, atención) cubriría ese hueco.", {})],
        [("El neutro es la clase débil ", {"bold": True, "color": AZUL}), ("(F1 0,5811). Un modelo de lenguaje en español, como BETO, es el candidato natural.", {})],
        [("La etiqueta sale de las estrellas. ", {"bold": True, "color": AZUL}), ("Si texto y estrellas no coinciden, el error es de la etiqueta.", {})],
    ]),
    ("CONCLUSIÓN", [
        [("Con stemming, uni + bigramas y TF-IDF, la regresión logística llega a ", {}),
         ("0,7087 de accuracy y 0,7056 de F1-macro", {"bold": True, "color": AZUL}),
         (" en 12 000 reseñas balanceadas.", {})],
        [("Supera a Naive Bayes y a la línea base, y separa bien negativo de positivo.", {})],
        [("El mismo pipeline queda servido por una API y una aplicación web, y se reentrena con un comando.", {})],
    ]),
    ("USO DE INTELIGENCIA ARTIFICIAL", [
        [("Se usó Claude (Anthropic) para planificar el proyecto, revisar el dataset, generar y revisar código, "
          "redactar documentación y explicar conceptos.", {})],
        [("El grupo revisó, probó y adaptó todo el código. Cada integrante puede explicar y modificar su parte.", {})],
    ]),
]
for i, (titulo, parrafos) in enumerate(bloques):
    xx = MARGEN + i * (col_w + 0.25)
    rect(s, xx, 1.5, col_w, 5.35, relleno=PALIDO, redondo=True)
    rect(s, xx, 1.5, col_w, 0.55, relleno=AZUL if i != 1 else NAVY, redondo=True)
    texto(s, xx + 0.1, 1.5, col_w - 0.2, 0.55, titulo, size=13, bold=True, color=BLANCO,
          anchor=MSO_ANCHOR.MIDDLE)
    texto(s, xx + 0.12, 2.25, col_w - 0.24, 4.55, parrafos, size=16, vinetas=True, espacio=16)

prs.save(SALIDA)
print("Guardado:", SALIDA)
