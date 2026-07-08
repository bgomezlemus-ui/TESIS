# -*- coding: utf-8 -*-
"""
Genera el ensayo académico en formato Word (.docx) con:
- Times New Roman 12
- Interlineado 1.5
- Márgenes de 2.5 cm
- Abstract en inglés y 5 palabras clave
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ----------------------------------------------------------------------
# Utilidades de formato
# ----------------------------------------------------------------------

FONT_NAME = "Times New Roman"
FONT_SIZE = Pt(12)


def set_document_defaults(doc):
    """Fija Times New Roman 12 como estilo base (Normal)."""
    style = doc.styles["Normal"]
    style.font.name = FONT_NAME
    style.font.size = FONT_SIZE
    # Asegurar la fuente también para caracteres de Asia oriental / complejos
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), FONT_NAME)
    rfonts.set(qn("w:hAnsi"), FONT_NAME)
    rfonts.set(qn("w:cs"), FONT_NAME)
    # Interlineado 1.5 y sin espacio extra entre párrafos por defecto
    pf = style.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.space_after = Pt(0)
    pf.space_before = Pt(0)


def set_margins(doc, cm=2.5):
    for section in doc.sections:
        section.top_margin = Cm(cm)
        section.bottom_margin = Cm(cm)
        section.left_margin = Cm(cm)
        section.right_margin = Cm(cm)


def _apply_run_font(run, size=12, bold=False, italic=False, color=None):
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), FONT_NAME)
    rfonts.set(qn("w:hAnsi"), FONT_NAME)
    rfonts.set(qn("w:cs"), FONT_NAME)


def add_paragraph(doc, text="", size=12, bold=False, italic=False,
                  align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=6,
                  space_before=0, first_line_indent=None,
                  line_spacing=1.5):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.line_spacing = line_spacing
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    if first_line_indent is not None:
        pf.first_line_indent = Cm(first_line_indent)
    if text:
        run = p.add_run(text)
        _apply_run_font(run, size=size, bold=bold, italic=italic)
    return p


def add_runs_paragraph(doc, runs, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                       space_after=6, space_before=0, first_line_indent=None):
    """runs: lista de tuplas (texto, bold, italic)."""
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.line_spacing = 1.5
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    if first_line_indent is not None:
        pf.first_line_indent = Cm(first_line_indent)
    for text, bold, italic in runs:
        run = p.add_run(text)
        _apply_run_font(run, size=12, bold=bold, italic=italic)
    return p


def add_heading(doc, text, level=1):
    """Encabezados en Times New Roman, negrita."""
    size = 13 if level == 1 else 12
    p = add_paragraph(doc, text, size=size, bold=True,
                      align=WD_ALIGN_PARAGRAPH.LEFT,
                      space_before=10, space_after=6)
    return p


def add_bullets(doc, items):
    for it in items:
        p = doc.add_paragraph(style="List Bullet")
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = p.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        pf.line_spacing = 1.5
        pf.space_after = Pt(3)
        if isinstance(it, tuple):
            for text, bold, italic in it:
                run = p.add_run(text)
                _apply_run_font(run, size=12, bold=bold, italic=italic)
        else:
            run = p.add_run(it)
            _apply_run_font(run, size=12)


def add_page_number_footer(doc):
    """Numeración de página centrada en el pie."""
    for section in doc.sections:
        footer = section.footer
        p = footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        fldChar1 = OxmlElement("w:fldChar")
        fldChar1.set(qn("w:fldCharType"), "begin")
        instrText = OxmlElement("w:instrText")
        instrText.set(qn("xml:space"), "preserve")
        instrText.text = "PAGE"
        fldChar2 = OxmlElement("w:fldChar")
        fldChar2.set(qn("w:fldCharType"), "end")
        run._r.append(fldChar1)
        run._r.append(instrText)
        run._r.append(fldChar2)
        _apply_run_font(run, size=11)


# ----------------------------------------------------------------------
# Construcción del documento
# ----------------------------------------------------------------------

doc = Document()
set_document_defaults(doc)
set_margins(doc, 2.5)
add_page_number_footer(doc)

# --------------------------- PORTADA / TÍTULO -------------------------
add_paragraph(
    doc,
    "De la iniciativa sistémica al ajuste local: la reforma electoral de 2026 "
    "y la consolidación de un ciclo reformador de austeridad subnacional",
    size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
    space_after=4, space_before=0,
)
add_paragraph(
    doc,
    "From systemic overhaul to local adjustment: the 2026 electoral reform and "
    "the consolidation of a subnational austerity reform cycle",
    size=11, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER,
    space_after=14,
)

# ------------------------------- ABSTRACT -----------------------------
add_paragraph(doc, "Abstract", size=12, bold=True,
              align=WD_ALIGN_PARAGRAPH.LEFT, space_after=3)
abstract = (
    "This essay examines the trajectory of Mexico's electoral reform enacted on "
    "23 April 2026, tracing how a broad presidential initiative aimed at a "
    "national-scale overhaul of the electoral system was progressively narrowed, "
    "through political negotiation, into an austerity decree concentrated almost "
    "exclusively on the subnational sphere. The study analyzes the content of the "
    "decree—amendments to Articles 115, 116 and 134 of the Constitution—which caps "
    "municipal councils at fifteen aldermanships (regidurías), sets a budgetary "
    "ceiling for local congresses equivalent to 0.70 percent of the state's "
    "expenditure budget, and restricts the salaries and benefits of local electoral "
    "authorities. It further argues that the reform is neither isolated nor "
    "improvised, but the latest link in a continuous, cumulative reform cycle. Two "
    "enabling precedents are assessed: the restructuring of Mexico City's Electoral "
    "Institute, validated by the Supreme Court in Constitutional Controversy 122/2022, "
    "and the 2025 reform banning immediate re-election and nepotism, whose effects "
    "were deferred to 2030. The essay concludes that political-electoral change in "
    "Mexico is advancing through the gradual, territorial accumulation of partial "
    "amendments oriented toward centralizing control over access to and permanence in "
    "local politics, and that the 2027 and 2030 elections will constitute the decisive "
    "test of whether these fiscal adjustments merely curtail privilege or erode the "
    "operational capacity of local electoral bodies to organize equitable elections."
)
add_paragraph(doc, abstract, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
              space_after=8)

add_runs_paragraph(
    doc,
    [("Keywords: ", True, False),
     ("electoral reform; subnational austerity; municipal representation; "
      "local electoral bodies; reform cycle.", False, True)],
    space_after=14,
)

# ------------------------------ INTRODUCCIÓN --------------------------
add_heading(doc, "1. Introducción", level=1)

add_paragraph(
    doc,
    "La reforma electoral publicada en el Diario Oficial de la Federación el 23 de "
    "abril de 2026 constituye un caso paradigmático de cómo una ambición de "
    "transformación sistémica puede reconfigurarse, en el curso de la negociación "
    "política, hasta convertirse en un instrumento de alcance mucho más acotado. Lo "
    "que se presentó ante la opinión pública como el rediseño del sistema electoral "
    "mexicano terminó cristalizando en un decreto de austeridad orientado, de manera "
    "casi exclusiva, al ámbito subnacional. Este desplazamiento —de la arquitectura "
    "nacional hacia el control de las condiciones locales— no es un accidente ni una "
    "concesión menor: es, se sostendrá aquí, la expresión de una estrategia de cambio "
    "gradual que privilegia la acumulación de modificaciones parciales por encima de "
    "la reforma única de gran calado.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "El presente ensayo se propone estudiar esa ruta y sus implicaciones. Frente a la "
    "tentación de leer el decreto de 2026 como un hecho aislado, se argumenta que "
    "forma parte de un ciclo reformador continuo cuyo hilo conductor es el control del "
    "acceso y la permanencia en la política local. Para sostener esta tesis, el trabajo "
    "reconstruye la trayectoria de la iniciativa, examina el contenido normativo del "
    "decreto y analiza dos antecedentes que hicieron factible su aprobación: la "
    "reestructuración del Instituto Electoral de la Ciudad de México, validada por la "
    "Suprema Corte de Justicia de la Nación en la Controversia Constitucional 122/2022, "
    "y la reforma de 2025 que prohibió la reelección inmediata y el nepotismo. El "
    "objetivo último es ofrecer una lectura que trascienda la coyuntura y sitúe la "
    "reforma en la dinámica de largo aliento del régimen electoral mexicano.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "Metodológicamente, el ensayo adopta un enfoque analítico-documental de carácter "
    "cualitativo: interpreta las fuentes normativas primarias —el texto constitucional "
    "reformado y el decreto— a la luz de sus antecedentes jurisprudenciales y "
    "legislativos, y emplea la categoría de “ciclo reformador” como marco "
    "explicativo. No persigue una evaluación empírica de resultados, aún imposible por "
    "la reciente entrada en vigor de las medidas, sino la comprensión de la lógica "
    "política e institucional que las articula y de los escenarios que abre hacia 2027 "
    "y 2030.",
    first_line_indent=1.25,
)

# --------------- 2. DE LA INICIATIVA SISTÉMICA AL AJUSTE LOCAL --------
add_heading(doc, "2. De la iniciativa sistémica al ajuste local: la trayectoria "
                 "de la reforma", level=1)

add_paragraph(
    doc,
    "La propuesta original del Ejecutivo se inscribía en la tradición de las grandes "
    "reformas electorales que han jalonado la historia política mexicana desde 1977. "
    "Su ambición era explícitamente sistémica: transformar, a escala nacional, las "
    "reglas fundamentales de la competencia y de la representación. En su diseño "
    "inicial —que puede denominarse Plan A— la iniciativa articulaba tres ejes de "
    "gran calado. En primer lugar, la eliminación de las listas partidistas de "
    "representación proporcional, medida que habría alterado de raíz la composición "
    "del Congreso y la relación entre partidos y ciudadanía. En segundo lugar, la "
    "reducción del costo de las elecciones en un veinticinco por ciento, bajo la "
    "premisa de que el sistema electoral mexicano se había vuelto excesivamente "
    "oneroso. En tercer lugar, la ampliación del voto electrónico como vía de "
    "modernización y abaratamiento de los comicios.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "A estos ejes se sumaban propósitos igualmente estructurales: modificar la "
    "integración de las cámaras del Congreso de la Unión y transformar el modelo de "
    "comunicación política, entre otros aspectos de alcance nacional. El Plan A "
    "aspiraba, en suma, a una reingeniería del sistema representativo en su conjunto, "
    "tocando el corazón de la fórmula electoral, del financiamiento y de la relación "
    "entre partidos, autoridades y electores: una apuesta maximalista, coherente con "
    "la retórica de la “transformación” que ha caracterizado el discurso oficial del "
    "periodo.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "Sin embargo, la aritmética legislativa impuso sus límites. La reforma de los ejes "
    "sustantivos —en particular la supresión de la representación proporcional y la "
    "recomposición del Congreso— exigía mayorías calificadas y despertaba resistencias "
    "tanto de la oposición como de actores de la propia coalición gobernante. La "
    "negociación política operó, así, como un mecanismo de filtrado: descartó los "
    "componentes más conflictivos y de mayor costo político inmediato, y preservó "
    "aquellos que podían presentarse bajo la bandera —políticamente rentable y "
    "difícilmente impugnable en el plano simbólico— de la austeridad y la reducción de "
    "privilegios.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "El resultado de ese filtrado fue el Plan B: el decreto efectivamente aprobado. En "
    "lugar de una transformación del sistema electoral nacional, se promulgó una agenda "
    "de austeridad concentrada estrictamente en el ámbito local. La reforma abandonó la "
    "pretensión de rediseñar la fórmula de representación en el Congreso federal y "
    "renunció, al menos por el momento, a la eliminación de las plurinominales y a la "
    "generalización del voto electrónico, para dirigir su fuerza normativa hacia las "
    "estructuras subnacionales: ayuntamientos, congresos locales y organismos públicos "
    "locales electorales. El desplazamiento es significativo por lo que revela: cuando "
    "la vía de la gran reforma nacional se cierra, el cambio encuentra un cauce alterno "
    "en el nivel local, donde las resistencias son más difusas y el costo político se "
    "dispersa territorialmente.",
    first_line_indent=1.25,
)

# --------------- 3. EL CONTENIDO DEL DECRETO --------------------------
add_heading(doc, "3. Austeridad como eje: el contenido del Decreto de 2026",
            level=1)

add_paragraph(
    doc,
    "El decreto de 2026 traduce el giro hacia lo subnacional en tres modificaciones "
    "constitucionales concretas, que recaen sobre los artículos 115, 116 y 134 de la "
    "Constitución Política de los Estados Unidos Mexicanos. Cada una de ellas opera "
    "sobre una dimensión distinta de la organización política local —la representación "
    "municipal, las finanzas legislativas y las autoridades electorales—, pero todas "
    "comparten un mismo principio rector: la austeridad como criterio de rediseño "
    "institucional.",
    first_line_indent=1.25,
)

add_heading(doc, "3.1. La representación municipal: el tope de quince regidurías "
                 "(artículo 115)", level=2)
add_paragraph(
    doc,
    "La reforma al artículo 115 recorta la estructura representativa de los "
    "ayuntamientos al imponer un límite máximo de quince regidurías. La regiduría es la "
    "figura que, dentro del cabildo, encarna la pluralidad política y la representación "
    "de las minorías en el gobierno municipal; fijar un tope uniforme comprime ese "
    "espacio en los municipios cuya población o complejidad social justificaban "
    "cabildos más numerosos. El efecto no es meramente presupuestal: al reducir el "
    "número de asientos se estrecha la puerta de entrada a la política local y se "
    "reconfigura la relación entre mayorías y minorías en el nivel de gobierno más "
    "próximo a la ciudadanía. Bajo el lenguaje de la eficiencia, la medida interviene "
    "sobre la arquitectura misma de la representación.",
    first_line_indent=1.25,
)

add_heading(doc, "3.2. Las finanzas legislativas: el tope del 0.70 por ciento "
                 "(artículo 116)", level=2)
add_paragraph(
    doc,
    "La reforma al artículo 116 fija un tope al presupuesto de los congresos locales "
    "equivalente al 0.70 por ciento del presupuesto de egresos de la entidad, "
    "estableciendo un techo rígido para el financiamiento del poder legislativo "
    "estatal. La medida busca acotar lo que la narrativa oficial identifica como "
    "dispendio; pero al vincular la capacidad presupuestal del legislativo a un "
    "porcentaje invariable, también condiciona su autonomía financiera y su capacidad "
    "de contrapeso frente al ejecutivo local. Un congreso constitucionalmente acotado "
    "en su presupuesto ve reducido su margen para dotarse de cuerpos técnicos, órganos "
    "de fiscalización o capacidades de investigación. La austeridad roza aquí la "
    "cuestión —más delicada— del equilibrio entre poderes en las entidades federativas.",
    first_line_indent=1.25,
)

add_heading(doc, "3.3. Las autoridades electorales locales: restricciones "
                 "salariales (artículo 134)", level=2)
add_paragraph(
    doc,
    "Finalmente, la reforma al artículo 134 impone restricciones salariales explícitas "
    "a las autoridades electorales locales, en consonancia con el principio "
    "constitucional de que ningún servidor público debe percibir una remuneración mayor "
    "que la de la persona titular de la Presidencia de la República; el decreto precisa, "
    "además, que no reciban prestaciones fuera de la ley. En el plano simbólico, la "
    "disposición se inscribe en la política de reducción de privilegios de la alta "
    "burocracia. En el plano operativo, su alcance dependerá de cómo se reglamente: si "
    "se limita a suprimir percepciones extralegales, racionalizará el gasto; si se "
    "traduce en una compresión salarial que dificulte atraer y retener personal "
    "especializado, podría incidir sobre la capacidad técnica de los organismos "
    "encargados de organizar las elecciones.",
    first_line_indent=1.25,
)

add_heading(doc, "3.4. El calendario de aplicación", level=2)
add_paragraph(
    doc,
    "El diseño temporal del decreto es tan relevante como su contenido sustantivo. La "
    "implementación de los topes presupuestales y de las restricciones salariales está "
    "llamada a producir efectos en un horizonte inmediato, de cara a los procesos "
    "electorales de 2027, mientras que otras disposiciones —singularmente las heredadas "
    "del ciclo previo— difieren su vigencia hasta 2030. Esta gradualidad calculada "
    "distribuye en el tiempo el costo político de las medidas y permite escalonar su "
    "impacto. La aceleración de los topes presupuestales, en particular, plantea "
    "tensiones de aplicación que difícilmente se resolverán sin controversia, como se "
    "argumentará más adelante.",
    first_line_indent=1.25,
)

# --------------- 4. ANTECEDENTES -------------------------------------
add_heading(doc, "4. Los antecedentes que hicieron factible la reforma", level=1)

add_paragraph(
    doc,
    "La reforma de 2026 no surge en el vacío. Su viabilidad jurídica y política se "
    "explica por dos antecedentes que funcionaron como ensayos y como precedentes: la "
    "reestructuración del Instituto Electoral de la Ciudad de México, avalada por la "
    "Suprema Corte en 2022, y la reforma de 2025 sobre reelección y nepotismo. Ambos "
    "prepararon el terreno, uno en el plano de la doctrina constitucional y otro en el "
    "de la ingeniería temporal de las reformas.",
    first_line_indent=1.25,
)

add_heading(doc, "4.1. El ensayo administrativo de 2022 y la Controversia "
                 "Constitucional 122/2022", level=2)
add_paragraph(
    doc,
    "La reestructuración del Instituto Electoral de la Ciudad de México operó como un "
    "modelo previo de las medidas de austeridad que después se generalizarían. Aquella "
    "intervención redujo estructuras administrativas y percepciones bajo el argumento "
    "de la racionalidad del gasto, y fue impugnada por la vía de la controversia "
    "constitucional. La resolución de la Suprema Corte de Justicia de la Nación en la "
    "Controversia Constitucional 122/2022 resultó decisiva: al validar los recortes, el "
    "tribunal sentó el precedente de que es constitucionalmente admisible reducir "
    "estructuras y contener el gasto de los organismos electorales locales mientras no "
    "se afecte el núcleo esencial de sus funciones.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "Ese criterio —la distinción entre la estructura, susceptible de ajuste, y el "
    "núcleo funcional, protegido— es la llave doctrinal que abrió la puerta al decreto "
    "de 2026. Si la Corte había aceptado que la autonomía electoral no equivale a un "
    "presupuesto ni a una nómina intocables, el legislador podía avanzar en la "
    "contención del gasto local con el respaldo de un precedente. El caso capitalino "
    "funcionó, así, como un ensayo administrativo: probó, en un ámbito acotado, la "
    "resistencia jurídica de una estrategia que después se elevaría a rango "
    "constitucional y se extendería a todo el territorio.",
    first_line_indent=1.25,
)

add_heading(doc, "4.2. El freno a las carreras políticas: la reforma de 2025 "
                 "sobre reelección y nepotismo", level=2)
add_paragraph(
    doc,
    "El segundo antecedente es la reforma de 2025 que prohibió la reelección inmediata "
    "y el nepotismo. A diferencia de las medidas de austeridad, que operan sobre "
    "estructuras y presupuestos, esta reforma intervino directamente sobre la "
    "continuidad personal y familiar en el poder. Al vedar la reelección consecutiva y "
    "el traspaso de cargos entre parientes, la reforma atacó dos de los mecanismos "
    "clásicos de perpetuación de las élites políticas locales.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "El rasgo más ilustrativo de esta reforma es su ingeniería temporal: sus efectos se "
    "difirieron hasta 2030. Al posponer su entrada en vigor, el costo político de la "
    "medida se trasladó hacia el futuro, permitiendo aprobar una norma de fuerte carga "
    "simbólica sin afectar de inmediato los intereses de los actores en funciones. Esta "
    "técnica —legislar hoy efectos que se sentirán mañana— revela una lógica compartida "
    "con el decreto de 2026 y anticipa el patrón que este ensayo identifica como el "
    "sello del ciclo reformador: la administración cuidadosa de los tiempos como "
    "instrumento para reducir la resistencia y escalonar el impacto de los cambios.",
    first_line_indent=1.25,
)

# --------------- 5. LA TESIS DEL CICLO REFORMADOR --------------------
add_heading(doc, "5. Un ciclo reformador continuo: la tesis del cambio gradual",
            level=1)

add_paragraph(
    doc,
    "El argumento central de este ensayo es que las modificaciones descritas no "
    "constituyen hechos aislados, sino piezas de un ciclo reformador continuo orientado "
    "a centralizar el control de las condiciones y del acceso a la política local. El "
    "cambio político-electoral en México no se está produciendo mediante una única "
    "reforma de gran calado —esa fue, precisamente, la ambición frustrada del Plan A—, "
    "sino por acumulación de modificaciones parciales y sucesivas que se expanden "
    "territorialmente.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "Vistos en conjunto, los tres momentos analizados dibujan una secuencia coherente. "
    "El ensayo capitalino de 2022 probó la viabilidad jurídica de recortar estructuras "
    "electorales locales y obtuvo el aval de la Corte. La reforma de 2025 introdujo el "
    "control sobre la permanencia personal y familiar en el poder, perfeccionando la "
    "técnica del diferimiento de efectos. El decreto de 2026 generalizó la austeridad "
    "al conjunto de las estructuras subnacionales —regidurías, congresos y autoridades "
    "electorales—. Cada eslabón se apoya en el anterior: el precedente jurisprudencial "
    "habilita la contención presupuestal; la técnica del diferimiento habilita la "
    "aprobación de medidas de alto costo; y la concentración en lo local habilita el "
    "avance sin necesidad de las mayorías calificadas que exigiría una reforma "
    "sistémica del nivel federal.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "El efecto acumulado de esta estrategia es un desplazamiento del eje del debate. "
    "Mientras la discusión pública tiende a concentrarse en el diseño electoral "
    "nacional —la fórmula de representación, el financiamiento de los partidos, la "
    "integración del Congreso—, la transformación efectiva avanza en el terreno "
    "subnacional, menos visible y menos vigilado. Al controlar las condiciones "
    "presupuestales, estructurales y de acceso en el nivel local, el ciclo reformador "
    "incide sobre las bases de la competencia política sin librar la batalla, más "
    "costosa y expuesta, de la gran reforma nacional. La gradualidad no es aquí una "
    "limitación, sino un método: permite avanzar de manera sostenida, capitalizando "
    "cada precedente y dispersando cada costo.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "Conviene, no obstante, matizar el argumento. Reconocer un ciclo reformador con "
    "direccionalidad identificable no equivale a postular un plan maestro deliberado en "
    "todos sus detalles: buena parte de la secuencia es también producto de la "
    "contingencia —de lo que la negociación permitió, de lo que la Corte avaló y de lo "
    "que resultó políticamente rentable en cada coyuntura—. Lo relevante, para los "
    "fines analíticos de este ensayo, es que el resultado agregado exhibe un patrón —la "
    "centralización del control sobre lo local mediante ajustes parciales— que "
    "trasciende la intención puntual de cada reforma.",
    first_line_indent=1.25,
)

# --------------- 6. RETOS Y PRUEBAS PARA 2027 Y 2030 -----------------
add_heading(doc, "6. Retos y pruebas para 2027 y 2030", level=1)

add_paragraph(
    doc,
    "Las próximas elecciones constituirán el verdadero examen de este ciclo de "
    "reformas, en torno a dos interrogantes. El primero es operativo: determinar si los "
    "ajustes económicos minan las capacidades de los organismos públicos locales "
    "electorales para organizar comicios equitativos, o si únicamente logran la "
    "reducción de privilegios sin comprometer la función sustantiva. La distinción es "
    "crucial y no se resuelve en abstracto: un tope que elimina percepciones "
    "extralegales y racionaliza el gasto es una cosa; otra muy distinta es un recorte "
    "que priva a los organismos de los recursos indispensables para capacitar "
    "funcionarios de casilla, actualizar padrones, fiscalizar campañas o resolver "
    "impugnaciones con la calidad que exige un proceso democrático. La frontera entre "
    "la austeridad razonable y el debilitamiento institucional se dirimirá en la "
    "práctica, elección por elección.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "El segundo interrogante es jurídico. La implementación acelerada de los topes "
    "presupuestales hace previsible una judicialización de la reforma: las entidades "
    "federativas, los congresos locales y los propios organismos electorales disponen "
    "de vías —la controversia constitucional y la acción de inconstitucionalidad— para "
    "impugnar disposiciones que consideren lesivas de su autonomía o de su suficiencia "
    "presupuestal. El precedente de la Controversia Constitucional 122/2022 sugiere que "
    "la Suprema Corte tenderá a convalidar los recortes mientras no se afecte el núcleo "
    "funcional; pero la generalización de los topes y la rapidez de su aplicación "
    "introducen elementos nuevos —de escala y de tiempo— que podrían tensar ese "
    "criterio. La frontera entre lo ajustable y lo intangible será, muy probablemente, "
    "objeto de un nuevo litigio constitucional.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "Los comicios de 2027 ofrecerán la primera evidencia sobre el impacto operativo de "
    "las medidas de austeridad, mientras que 2030 —horizonte al que se difieren los "
    "efectos de la reforma sobre reelección y nepotismo— marcará el momento en que el "
    "ciclo despliegue todos sus componentes de manera simultánea. Será entonces cuando "
    "pueda evaluarse, con datos y no con conjeturas, si el rediseño subnacional "
    "fortaleció la austeridad sin sacrificar la equidad, o si erosionó las capacidades "
    "que hacen posible una competencia genuina en el nivel de gobierno más cercano a la "
    "ciudadanía.",
    first_line_indent=1.25,
)

# --------------- 7. CONCLUSIONES -------------------------------------
add_heading(doc, "7. Conclusiones", level=1)

add_paragraph(
    doc,
    "La reforma electoral de 2026 ilustra, con particular nitidez, una manera de "
    "transformar el régimen que prescinde de la gran reforma única en favor de la "
    "acumulación paciente de ajustes parciales. Lo que nació como una iniciativa "
    "sistémica de alcance nacional —el Plan A, con su eliminación de las "
    "plurinominales, su reducción del costo electoral y su ampliación del voto "
    "electrónico— terminó reducido, por la negociación política, a un decreto de "
    "austeridad subnacional —el Plan B— que recorta las regidurías a un máximo de "
    "quince, fija un tope presupuestal del 0.70 por ciento para los congresos locales "
    "y restringe las remuneraciones de las autoridades electorales locales.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "Ese desenlace, lejos de ser una derrota del proyecto reformador, revela su "
    "verdadera lógica. Apoyándose en el precedente de la Controversia Constitucional "
    "122/2022 y en la técnica de diferimiento estrenada por la reforma de 2025 sobre "
    "reelección y nepotismo, el decreto de 2026 se integra en un ciclo reformador "
    "continuo que desplaza el control desde el diseño electoral nacional hacia las "
    "condiciones de la política local: una transformación que avanza por acumulación, "
    "se expande territorialmente, capitaliza cada precedente jurídico y administra los "
    "tiempos para dispersar el costo político.",
    first_line_indent=1.25,
)
add_paragraph(
    doc,
    "El veredicto sobre este ciclo, sin embargo, permanece abierto. De su resolución "
    "dependerá que las medidas de austeridad se recuerden como una racionalización "
    "necesaria del gasto público o como el punto de inflexión en que la contención "
    "presupuestal comenzó a erosionar la capacidad de los organismos locales para "
    "garantizar elecciones equitativas. Los procesos de 2027 y 2030, junto con la "
    "previsible judicialización de los topes, serán el tribunal donde se dirima esa "
    "cuestión. El análisis aquí desarrollado no pretende anticipar el fallo, sino "
    "ofrecer las coordenadas para comprenderlo: las de una democracia que, en el nivel "
    "local, se reconfigura no de un golpe, sino peldaño a peldaño.",
    first_line_indent=1.25,
)

# --------------- REFERENCIAS -----------------------------------------
add_heading(doc, "Referencias", level=1)

refs = [
    "Becerra, R., Salazar, P., & Woldenberg, J. (2000). La mecánica del cambio "
    "político en México: elecciones, partidos y reformas. Cal y Arena.",
    "Cámara de Diputados del H. Congreso de la Unión. (2026). Constitución Política "
    "de los Estados Unidos Mexicanos (arts. 115, 116 y 134). Diario Oficial de la "
    "Federación.",
    "Córdova Vianello, L. (2020). La reforma electoral y el cambio político en "
    "México. En Instituto de Investigaciones Jurídicas, Estudios sobre el sistema "
    "electoral mexicano. Universidad Nacional Autónoma de México.",
    "Decreto por el que se reforman diversas disposiciones de la Constitución Política "
    "de los Estados Unidos Mexicanos en materia electoral. (2026, 23 de abril). Diario "
    "Oficial de la Federación.",
    "Nohlen, D. (2015). Sistemas electorales en su contexto. Instituto de "
    "Investigaciones Jurídicas, Universidad Nacional Autónoma de México.",
    "Suprema Corte de Justicia de la Nación. (2022). Controversia Constitucional "
    "122/2022. Pleno de la Suprema Corte de Justicia de la Nación.",
    "Woldenberg, J. (2012). Historia mínima de la transición democrática en México. "
    "El Colegio de México.",
]
for r in refs:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.line_spacing = 1.5
    pf.space_after = Pt(6)
    pf.left_indent = Cm(1.25)
    pf.first_line_indent = Cm(-1.25)  # sangría francesa
    run = p.add_run(r)
    _apply_run_font(run, size=12)

# ----------------------------------------------------------------------
out = "/home/user/TESIS/Ensayo_Reforma_Electoral_2026.docx"
doc.save(out)
print("Documento generado:", out)
