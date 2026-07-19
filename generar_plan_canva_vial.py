# -*- coding: utf-8 -*-
"""
Genera el plan de contenido en formato Word (.docx):
"Plan de 7 días: videos en Canva para una campaña de educación vial".

Serie "¿Sabías que...?" con datos comprobables (OMS/OPS y ANSV Colombia),
pensada para producirse íntegramente con los segmentos de video de stock
que Canva ya incluye en su librería de Elementos (sin filmación propia).
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT_NAME = "Calibri"
COLOR_ACCENT = RGBColor(0xC0, 0x1F, 0x1F)   # rojo vial
COLOR_DARK = RGBColor(0x1A, 0x1A, 0x1A)
COLOR_GRAY = RGBColor(0x5B, 0x5B, 0x5B)
COLOR_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
COLOR_HEADER_BG = "C01F1F"
COLOR_LABEL_BG = "F2E4E4"


# ----------------------------------------------------------------------
# Utilidades de formato
# ----------------------------------------------------------------------

def set_document_defaults(doc):
    style = doc.styles["Normal"]
    style.font.name = FONT_NAME
    style.font.size = Pt(11)
    style.font.color.rgb = COLOR_DARK
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), FONT_NAME)
    rfonts.set(qn("w:hAnsi"), FONT_NAME)
    rfonts.set(qn("w:cs"), FONT_NAME)
    pf = style.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    pf.space_after = Pt(6)
    pf.space_before = Pt(0)


def set_margins(doc, cm=2.2):
    for section in doc.sections:
        section.top_margin = Cm(cm)
        section.bottom_margin = Cm(cm)
        section.left_margin = Cm(cm)
        section.right_margin = Cm(cm)


def _apply_run_font(run, size=11, bold=False, italic=False, color=COLOR_DARK):
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), FONT_NAME)
    rfonts.set(qn("w:hAnsi"), FONT_NAME)
    rfonts.set(qn("w:cs"), FONT_NAME)


def add_paragraph(doc, text="", size=11, bold=False, italic=False,
                   align=WD_ALIGN_PARAGRAPH.LEFT, space_after=6,
                   space_before=0, color=COLOR_DARK):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    if text:
        run = p.add_run(text)
        _apply_run_font(run, size=size, bold=bold, italic=italic, color=color)
    return p


def add_title(doc, text, size=24, color=COLOR_ACCENT, space_after=4, space_before=0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    run = p.add_run(text)
    _apply_run_font(run, size=size, bold=True, color=color)
    return p


def add_h2(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(18)
    pf.space_after = Pt(8)
    pf.keep_with_next = True
    run = p.add_run(text)
    _apply_run_font(run, size=15, bold=True, color=COLOR_ACCENT)
    _add_bottom_border(p, color=COLOR_HEADER_BG, size=6)
    return p


def add_day_header(doc, day_label, title_text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(20)
    pf.space_after = Pt(2)
    pf.keep_with_next = True
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), COLOR_HEADER_BG)
    p.paragraph_format.element.get_or_add_pPr().append(shd)
    r1 = p.add_run(f"  {day_label} — ")
    _apply_run_font(r1, size=13, bold=True, color=COLOR_WHITE)
    r2 = p.add_run(f"{title_text}  ")
    _apply_run_font(r2, size=13, bold=True, color=COLOR_WHITE)
    return p


def _add_bottom_border(paragraph, color="C01F1F", size=6):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_bullets(doc, items, size=11):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(3)
        run = p.add_run(item)
        _apply_run_font(run, size=size)


def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def set_cell_text(cell, text, bold=False, size=10.5, color=COLOR_DARK, align=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.space_before = Pt(2)
    run = p.add_run(text)
    _apply_run_font(run, size=size, bold=bold, color=color)


def add_field_table(doc, rows, col_widths=(3.1, 13.5)):
    """Tabla de 2 columnas: etiqueta | contenido."""
    table = doc.add_table(rows=0, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for label, content in rows:
        row = table.add_row()
        row.cells[0].width = Cm(col_widths[0])
        row.cells[1].width = Cm(col_widths[1])
        set_cell_bg(row.cells[0], COLOR_LABEL_BG)
        set_cell_text(row.cells[0], label, bold=True, size=10, color=COLOR_ACCENT)
        set_cell_text(row.cells[1], content, size=10.5)
    _set_table_borders(table)
    return table


def _set_table_borders(table, color="D9C6C6", size=4):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.append(borders)


def add_page_break(doc):
    doc.add_page_break()


# ----------------------------------------------------------------------
# Contenido
# ----------------------------------------------------------------------

DAYS = [
    dict(
        label="DÍA 1 · Lunes",
        title="El problema, en números",
        dato='"¿Sabías que cada año mueren 1,19 millones de personas en el mundo por '
             'siniestros de tránsito? Eso equivale a más de 3.200 personas cada día."',
        fuente="OMS, Global status report on road safety 2023 (datos 2021).",
        angulo="Video de apertura de la serie. Establece la magnitud del problema y crea "
               "la expectativa de los 6 datos siguientes.",
        segmentos="\"tráfico ciudad hora pico\", \"carros en avenida\", \"semáforo "
                  "intersección\", \"luces de ambulancia\", \"vista aérea de vía\"",
        texto_pantalla="¿SABÍAS QUE...? · Cada día mueren +3.200 personas en accidentes "
                       "de tránsito en el mundo · Fuente: OMS 2023",
        cta="Esta semana te contamos 7 datos que pueden salvarte la vida. Activa las "
            "notificaciones 🔔",
        publicacion="Lunes, 7:00–9:00 a.m. (salida al trabajo/estudio).",
    ),
    dict(
        label="DÍA 2 · Martes",
        title="¿Quiénes son las víctimas?",
        dato='"¿Sabías que el 53% de las muertes en el tránsito son de peatones (23%), '
             'motociclistas (21%) y ciclistas (6%): los usuarios más vulnerables de la vía?"',
        fuente="OMS, Traumatismos causados por el tránsito (fact sheet).",
        angulo="Humaniza la cifra del día 1: no es solo un problema \"de carros\", es un "
               "problema de personas caminando, pedaleando y montando moto junto al tráfico.",
        segmentos="\"peatones cruzando la calle\", \"cruce peatonal cebra\", \"motociclista "
                  "en ciudad\", \"ciclista en carretera\", \"parada de bus gente esperando\"",
        texto_pantalla="23% peatones · 21% motociclistas · 6% ciclistas = 53% de las "
                       "muertes viales",
        cta="Comparte si crees que todos merecemos llegar bien a casa.",
        publicacion="Martes, 12:00–1:00 p.m. (hora de almuerzo, movilidad peatonal alta).",
    ),
    dict(
        label="DÍA 3 · Miércoles",
        title="El cinturón que salva vidas",
        dato='"¿Sabías que usar el cinturón de seguridad reduce hasta en un 50% el riesgo '
             'de morir en un choque?"',
        fuente="OMS, Traumatismos causados por el tránsito (fact sheet).",
        angulo="Dato de acción simple e inmediata: no requiere comprar nada, toma "
               "3 segundos y aplica a cualquier asiento del vehículo.",
        segmentos="\"persona abrochando cinturón de seguridad\", \"interior de auto "
                  "conduciendo\", \"familia subiendo al carro\", \"tablero de auto en "
                  "movimiento\"",
        texto_pantalla="3 SEGUNDOS que reducen a la mitad el riesgo de morir en un choque",
        cta="Abróchate. Siempre. En cualquier asiento, incluido el de atrás.",
        publicacion="Miércoles, 6:00–8:00 p.m. (regreso a casa).",
    ),
    dict(
        label="DÍA 4 · Jueves",
        title="El casco no es opcional",
        dato='"¿Sabías que usar el casco correctamente reduce el riesgo de morir en un '
             'accidente más de 6 veces, y el de sufrir una lesión cerebral grave hasta en '
             'un 74%?"',
        fuente="OMS, Traumatismos causados por el tránsito (fact sheet).",
        angulo="Gancho local: en Colombia, solo entre enero y abril de 2025 murieron 1.564 "
               "motociclistas en las vías (ANSV). Conecta el dato global con la realidad "
               "cercana de la audiencia.",
        segmentos="\"motociclista con casco en ciudad\", \"moto en carretera\", \"cerrando "
                  "correa de casco\", \"parqueadero de motos\"",
        texto_pantalla="×6 menos riesgo de morir · −74% riesgo de lesión cerebral, solo "
                       "por usar bien el casco",
        cta="Etiqueta a un motociclista que conozcas y recuérdale usar el casco siempre.",
        publicacion="Jueves, 7:00–9:00 a.m.",
    ),
    dict(
        label="DÍA 5 · Viernes",
        title="El celular espera",
        dato='"¿Sabías que conducir usando el celular multiplica por 4 el riesgo de sufrir '
             'un choque?"',
        fuente="OMS, Traumatismos causados por el tránsito (fact sheet).",
        angulo="Se publica un viernes, cuando aumentan los desplazamientos de fin de "
               "semana y la tentación de \"solo ver un mensaje\" en medio del tráfico.",
        segmentos="\"persona mirando celular mientras maneja\", \"notificación en "
                  "pantalla de teléfono\", \"tráfico nocturno luces de carros\", \"mano "
                  "sosteniendo volante\"",
        texto_pantalla="4X más riesgo de choque por mirar el celular al conducir",
        cta="Guarda el celular antes de arrancar. Ningún mensaje vale una vida.",
        publicacion="Viernes, 4:00–6:00 p.m. (salida hacia el fin de semana).",
    ),
    dict(
        label="DÍA 6 · Sábado",
        title="Velocidad + alcohol: la combinación mortal",
        dato='"¿Sabías que, según la OMS, el exceso de velocidad y conducir bajo los '
             'efectos del alcohol siguen siendo las principales causas de muerte en las '
             'vías del mundo?"',
        fuente="OMS, Traumatismos causados por el tránsito (fact sheet).",
        angulo="Publicado un sábado, antes de las salidas nocturnas: mensaje preventivo "
               "en el momento de mayor riesgo de la semana.",
        segmentos="\"carro a alta velocidad en carretera nocturna\", \"luces de ciudad de "
                  "noche\", \"grupo de amigos saliendo de fiesta\", \"control policial de "
                  "tránsito\"",
        texto_pantalla="La velocidad no perdona. El alcohol tampoco.",
        cta="Si vas a tomar, no manejes: pide un conductor designado, un taxi o una app "
            "de transporte.",
        publicacion="Sábado, 6:00–8:00 p.m. (antes de las salidas nocturnas).",
    ),
    dict(
        label="DÍA 7 · Domingo",
        title="Los más pequeños también cuentan — cierre de la semana",
        dato='"¿Sabías que usar la silla de retención infantil adecuada reduce hasta en un '
             '71% el riesgo de muerte de un niño en un choque?" Y una buena noticia para '
             'cerrar: entre enero y abril de 2025, Colombia registró 137 vidas salvadas '
             'frente al mismo periodo de 2024, una reducción del 5,14% en muertes viales.',
        fuente="OMS, Traumatismos causados por el tránsito (fact sheet) · ANSV Colombia, "
               "cifras 2025 (recogidas por El Tiempo, junio 2025).",
        angulo="Cierre emotivo y esperanzador de la serie: familia, niños y una cifra "
               "positiva que demuestra que la prevención sí funciona. Ideal como video "
               "recopilatorio con un clip de cada día anterior.",
        segmentos="\"niño en silla de auto\", \"familia en viaje en carro\", \"padre "
                  "asegurando a hijo en el carro\", \"carretera al atardecer\", \"familia "
                  "feliz llegando a casa\"",
        texto_pantalla="−71% riesgo de muerte infantil con silla de auto · Esta semana: "
                       "7 datos que pueden salvar tu vida",
        cta="Comparte esta serie completa. Cada dato compartido puede salvar una vida. "
            "#[HashtagDeLaCampaña]",
        publicacion="Domingo, 5:00–7:00 p.m. (previo al inicio de semana, mayor consumo "
                    "reflexivo de contenido).",
    ),
]

FUENTES = [
    ("OMS — Traumatismos causados por el tránsito (fact sheet)",
     "https://www.who.int/es/news-room/fact-sheets/detail/road-traffic-injuries"),
    ("OMS — A pesar de los notorios progresos, la seguridad vial sigue siendo un problema "
     "apremiante (dic. 2023)",
     "https://www.who.int/es/news/item/13-12-2023-despite-notable-progress-road-safety-remains-urgent-global-issue"),
    ("OPS/PAHO — Salvar vidas promoviendo un enfoque de sistemas de tránsito seguros en "
     "las Américas",
     "https://www.paho.org/pub/es/salvar-vidas-promoviendo-enfoque-sistemas-seguros-americas/magnitud-problema-muertes-siniestros-transito.html"),
    ("ONU Noticias — Los accidentes viales matan a 110.000 personas cada año en América "
     "Latina (ago. 2024)",
     "https://news.un.org/es/story/2024/08/1532166"),
    ("ANSV Colombia — Observatorio de estadísticas",
     "https://ansv.gov.co/observatorio/estad%C3%ADsticas"),
    ("ANSV Colombia — Colombia experimenta la mayor reducción en víctimas fatales por "
     "siniestros viales en 6 años",
     "https://ansv.gov.co/es/prensa-comunicados/11889"),
    ("El Tiempo — 'Se han reducido las víctimas fatales por siniestros viales en 2025': "
     "ANSV (jun. 2025)",
     "https://www.eltiempo.com/mas-contenido/se-han-reducido-las-victimas-fatales-por-siniestros-viales-en-2025-ansv-3455307"),
]


def build():
    doc = Document()
    set_document_defaults(doc)
    set_margins(doc)

    # Portada / encabezado
    add_title(doc, "Plan de 7 días", size=28)
    add_title(doc, "Videos en Canva para una campaña de educación vial", size=16,
              color=COLOR_DARK, space_after=2)
    add_paragraph(doc, "Serie \"¿Sabías que...?\" con datos comprobables (OMS/OPS y ANSV "
                        "Colombia) — producida con segmentos de video de stock que Canva ya "
                        "incluye en su librería de Elementos.",
                  size=11.5, italic=True, color=COLOR_GRAY, space_after=14)

    # 1. Resumen
    add_h2(doc, "1. Objetivo y formato")
    add_bullets(doc, [
        "Un video corto vertical (9:16) por día durante 7 días, entre 15 y 25 segundos, "
        "para Instagram Reels, TikTok y YouTube Shorts.",
        "Cada video se construye alrededor de un solo dato \"¿Sabías que...?\" verificable, "
        "con la fuente visible en pantalla.",
        "No requiere grabación propia: todo el material audiovisual se arma con videos de "
        "stock de la librería de Elementos de Canva, buscados por palabras clave.",
        "Estructura y plantilla idénticas los 7 días (mismo intro, tipografía, colores y "
        "cierre) para generar reconocimiento de marca de la campaña.",
    ])

    # 2. Configuración inicial en Canva
    add_h2(doc, "2. Antes de empezar: configuración única en Canva")
    add_bullets(doc, [
        "Crea una carpeta de proyecto llamada \"Educación Vial\" para reunir las 7 piezas.",
        "Define un Kit de marca (Brand Kit) con los colores de la campaña (por ejemplo, "
        "rojo/negro/blanco tipo señalización vial), la tipografía y el logo.",
        "Busca en Plantillas términos como \"Sabías que\", \"Dato curioso\", \"Estadística "
        "animada\" o \"Reel Instagram\" y elige una plantilla base: será la \"plantilla "
        "madre\" que se duplica cada día, cambiando solo el dato y el video de fondo.",
        "Diseña un intro (2 seg.) y un outro (con logo, hashtag de campaña y la fuente del "
        "dato) reutilizables en las 7 piezas.",
        "Activa subtítulos automáticos (menú Texto > Subtítulos, o la función \"Transcribir "
        "video\") en cada pieza: mejora la accesibilidad y la retención de quienes ven sin "
        "sonido.",
        "Guarda la plantilla madre en \"Tus proyectos\" para reutilizarla cada día de la "
        "semana.",
    ])

    # 3. Estructura estándar del guion
    add_h2(doc, "3. Estructura de guion estándar (igual los 7 días)")
    add_field_table(doc, [
        ("0:00–0:02", "Gancho visual: segmento de video de stock relacionado con el tema del "
                      "día + texto grande \"¿SABÍAS QUE...?\"."),
        ("0:02–0:06", "Dato / estadística: texto animado con la cifra en grande y la fuente "
                      "en letra pequeña, siempre visible."),
        ("0:06–0:14", "Contexto: segundo segmento de video de stock que ilustra la situación, "
                      "con texto breve explicando por qué importa el dato."),
        ("0:14–0:20", "Consejo accionable: una recomendación concreta y corta (\"abróchate\", "
                      "\"usa casco\", \"guarda el celular\")."),
        ("0:20–0:25", "Cierre de marca: outro con logo, hashtag de la campaña y la fuente "
                      "completa del dato."),
    ], col_widths=(3.1, 13.5))

    add_page_break(doc)

    # 4. Plan día por día
    add_h2(doc, "4. Plan día por día")
    for d in DAYS:
        add_day_header(doc, d["label"], d["title"])
        add_field_table(doc, [
            ("Dato \"¿Sabías que...?\"", d["dato"]),
            ("Fuente", d["fuente"]),
            ("Ángulo / objetivo", d["angulo"]),
            ("Segmentos de video a buscar en Canva\n(Elementos > Videos)", d["segmentos"]),
            ("Texto en pantalla", d["texto_pantalla"]),
            ("Llamado a la acción (CTA)", d["cta"]),
            ("Horario sugerido de publicación", d["publicacion"]),
        ])

    add_page_break(doc)

    # 5. Recursos de Canva
    add_h2(doc, "5. Recursos de Canva a usar cada día (chuleta rápida)")
    add_bullets(doc, [
        "Elementos > Videos: usa la barra de búsqueda con las palabras clave sugeridas en "
        "cada día (en español e inglés aumenta el número de resultados).",
        "Plantillas: busca \"Sabías que\", \"Dato curioso\", \"Estadística\" o \"Reel\" "
        "para partir de una base ya animada.",
        "Texto animado: aplica combinaciones de entrada/salida a las cifras para que "
        "destaquen; usa tipografía grande y de alto contraste con el fondo.",
        "Subtítulos automáticos: Texto > Subtítulos o \"Transcribir video\", para que el "
        "mensaje se entienda sin sonido.",
        "Audio de stock: Elementos > Audio; ajusta el tono al día (urgencia los días 1 y 6, "
        "cercanía/esperanza el día 7).",
        "Kit de marca: aplica colores, tipografía y logo de la campaña con un clic para "
        "mantener consistencia visual toda la semana.",
        "Redimensionar con Magic Switch: convierte cada video ya diseñado a los formatos "
        "de Instagram Reels, TikTok, YouTube Shorts y Facebook sin rediseñar.",
        "Planificador de contenido (Content Planner, Canva Pro): programa la publicación "
        "de los 7 videos directamente desde Canva en los horarios sugeridos.",
    ])

    # 6. Fuentes citadas
    add_h2(doc, "6. Fuentes citadas (datos verificables)")
    add_paragraph(doc, "Cada dato de la serie debe mostrarse en pantalla con su fuente. "
                        "Antes de publicar, verifica la cifra directamente en el enlace "
                        "oficial correspondiente:",
                  size=10.5, color=COLOR_GRAY, space_after=8)
    for nombre, url in FUENTES:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(3)
        r1 = p.add_run(f"{nombre}: ")
        _apply_run_font(r1, size=10, bold=True)
        r2 = p.add_run(url)
        _apply_run_font(r2, size=10, color=RGBColor(0x1A, 0x5A, 0xA8))

    doc.save("/home/user/TESIS/Plan_7_Dias_Videos_Canva_Educacion_Vial.docx")
    print("Documento generado.")


if __name__ == "__main__":
    build()
