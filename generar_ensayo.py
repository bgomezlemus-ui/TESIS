# -*- coding: utf-8 -*-
"""
Genera el ensayo académico en formato Word (.docx).

Formato: Times New Roman 12, interlineado 1.5, márgenes de 2.5 cm,
abstract en inglés y 5 palabras clave.

La prosa aplica los "estilos para narrar" del curso: párrafos-silogismo de 3 a
8 oraciones, oraciones simples separadas con punto y seguido, orden
Sujeto+Verbo+Predicado, sin conectores muletilla, lenguaje sencillo, más
potencia que peso y tesis por delante (lead).
"""

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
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
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), FONT_NAME)
    rfonts.set(qn("w:hAnsi"), FONT_NAME)
    rfonts.set(qn("w:cs"), FONT_NAME)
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


def _apply_run_font(run, size=12, bold=False, italic=False):
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), FONT_NAME)
    rfonts.set(qn("w:hAnsi"), FONT_NAME)
    rfonts.set(qn("w:cs"), FONT_NAME)


def add_paragraph(doc, text="", size=12, bold=False, italic=False,
                  align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=6,
                  space_before=0, first_line_indent=None):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.line_spacing = 1.5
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
    size = 13 if level == 1 else 12
    return add_paragraph(doc, text, size=size, bold=True,
                         align=WD_ALIGN_PARAGRAPH.LEFT,
                         space_before=10, space_after=6)


def body(doc, text):
    """Párrafo de cuerpo: justificado, con sangría de primera línea."""
    return add_paragraph(doc, text, first_line_indent=1.25, space_after=6)


def add_page_number_footer(doc):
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

# --------------------------- TÍTULO -----------------------------------
add_paragraph(
    doc,
    "De la iniciativa sistémica al ajuste local: la reforma electoral de 2026 "
    "y la consolidación de un ciclo reformador de austeridad subnacional",
    size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
    space_after=4,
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
    "This essay examines Mexico's electoral reform enacted on 23 April 2026. A "
    "broad presidential initiative first sought a national overhaul of the "
    "electoral system. Political negotiation, however, narrowed it into an "
    "austerity decree focused on the subnational sphere. The study analyzes the "
    "content of the decree, which amends Articles 115, 116 and 134 of the "
    "Constitution. The decree caps municipal councils at fifteen aldermanships. It "
    "also sets a budget ceiling for local congresses equal to 0.70 percent of the "
    "state's expenditure budget. Finally, it restricts the salaries and benefits of "
    "local electoral authorities. The essay argues that the reform is not isolated, "
    "but the latest link in a continuous, cumulative reform cycle. Two enabling "
    "precedents are assessed: the restructuring of Mexico City's Electoral "
    "Institute, validated by the Supreme Court in Constitutional Controversy "
    "122/2022, and the 2025 reform banning immediate re-election and nepotism, "
    "deferred to 2030. Political-electoral change in Mexico thus advances through "
    "the gradual, territorial accumulation of partial amendments. Its purpose is to "
    "centralize control over access to local politics. The 2027 and 2030 elections "
    "will test whether these fiscal adjustments merely curtail privilege or erode "
    "the capacity of local electoral bodies to organize equitable elections."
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

body(doc,
    "La reforma electoral publicada el 23 de abril de 2026 nació como un proyecto de "
    "gran alcance y terminó convertida en un ajuste local de escaso vuelo. El Ejecutivo "
    "la presentó ante la opinión pública como el rediseño integral del sistema "
    "electoral mexicano. La negociación política, sin embargo, la redujo a un decreto "
    "de austeridad concentrado casi por completo en el ámbito subnacional. Este ensayo "
    "sostiene desde el principio una tesis clara sobre ese resultado tan desigual. El "
    "desenlace no fue un accidente de la coyuntura ni una simple concesión a los "
    "adversarios del Ejecutivo. Fue, más bien, la expresión madura de una estrategia de "
    "cambio gradual que avanza por pasos medidos. Esa estrategia prefiere acumular "
    "modificaciones parciales antes que arriesgar una sola reforma de gran calado.")

body(doc,
    "El propósito de este trabajo es estudiar esa ruta y sus consecuencias "
    "institucionales. Una lectura superficial ve en el decreto de 2026 un hecho "
    "aislado y meramente presupuestal. El ensayo defiende justamente lo contrario a lo "
    "largo de sus páginas. El decreto forma parte de un ciclo reformador continuo que "
    "busca controlar el acceso y la permanencia en la política local. Para sostener "
    "esa tesis, el texto avanza en cuatro pasos ordenados. Primero reconstruye la "
    "trayectoria de la iniciativa y después examina el contenido preciso del decreto. "
    "Luego analiza dos antecedentes decisivos: la Controversia Constitucional 122/2022 "
    "y la reforma de 2025 sobre reelección y nepotismo. Al final evalúa los retos que "
    "abren las elecciones de 2027 y 2030.")

body(doc,
    "El enfoque de este ensayo es analítico y documental, de carácter cualitativo. El "
    "texto interpreta las fuentes normativas primarias, es decir, la Constitución "
    "reformada y el propio decreto de austeridad. Las lee siempre a la luz de sus "
    "antecedentes jurisprudenciales y legislativos más cercanos. No busca medir "
    "resultados empíricos, todavía imposibles por la reciente entrada en vigor de las "
    "medidas. Busca, en cambio, comprender la lógica política e institucional que "
    "articula cada reforma. También busca dibujar con claridad los escenarios que se "
    "abren hacia los procesos de 2027 y 2030.")

# --------------- 2. DE LA INICIATIVA SISTÉMICA AL AJUSTE LOCAL --------
add_heading(doc, "2. De la iniciativa sistémica al ajuste local", level=1)

body(doc,
    "La propuesta original del Ejecutivo aspiraba a una transformación sistémica del "
    "régimen electoral. Se inscribía en la larga tradición de las grandes reformas "
    "mexicanas iniciada en 1977. Su ambición consistía en cambiar, a escala nacional, "
    "las reglas de la competencia y de la representación. Este diseño inicial puede "
    "llamarse Plan A y descansaba en tres ejes principales. El primer eje eliminaba las "
    "listas partidistas de representación proporcional en el Congreso. El segundo "
    "reducía el costo de las elecciones en un veinticinco por ciento. El tercero "
    "ampliaba el voto electrónico como vía de modernización y de ahorro público.")

body(doc,
    "El Plan A añadía otros propósitos igualmente estructurales al paquete. Proponía "
    "modificar la integración de las cámaras del Congreso de la Unión. También buscaba "
    "transformar de raíz el modelo de comunicación política entre partidos y "
    "ciudadanos. En conjunto, el proyecto perseguía un rediseño completo del sistema "
    "representativo nacional. Tocaba el corazón de la fórmula electoral, del "
    "financiamiento y de la relación entre partidos y electores. Era, en suma, una "
    "apuesta de máximos, coherente con la retórica oficial de la transformación.")

body(doc,
    "Los números en el Congreso, sin embargo, impusieron pronto sus límites. Los ejes "
    "sustantivos del Plan A exigían mayorías calificadas muy difíciles de reunir. La "
    "supresión de las plurinominales y la recomposición del Congreso despertaban "
    "resistencias intensas. Esas resistencias venían de la oposición y también de la "
    "propia coalición gobernante. La negociación política operó entonces como un filtro "
    "de los contenidos. Descartó los componentes más costosos y conflictivos en el "
    "plano político. Conservó, en cambio, aquellos que podían presentarse bajo la "
    "bandera de la austeridad. La reducción de privilegios resultaba rentable y difícil "
    "de impugnar en el terreno simbólico.")

body(doc,
    "El resultado de ese filtro político fue el Plan B: el decreto finalmente aprobado. "
    "En lugar de transformar el sistema nacional, impuso una agenda de austeridad "
    "estrictamente local. La reforma abandonó el rediseño de la representación en el "
    "Congreso federal. Renunció, al menos por ahora, a suprimir las plurinominales y a "
    "generalizar el voto electrónico. Dirigió toda su fuerza normativa hacia los "
    "ayuntamientos, los congresos locales y los organismos electorales. El "
    "desplazamiento importa menos por lo que hace que por lo que revela. Cuando se "
    "cierra la vía de la gran reforma nacional, el cambio busca el cauce local. Allí "
    "las resistencias se dispersan y el costo político se reparte por el territorio.")

# --------------- 3. EL CONTENIDO DEL DECRETO --------------------------
add_heading(doc, "3. Austeridad como eje: el Decreto de 2026", level=1)

body(doc,
    "El decreto de 2026 traduce ese giro hacia lo local en tres reformas "
    "constitucionales concretas. Las tres recaen sobre los artículos 115, 116 y 134 de "
    "la Constitución federal. Cada una interviene en una dimensión distinta de la vida "
    "política local. La primera toca la representación en los municipios. La segunda "
    "regula las finanzas de los congresos locales. La tercera limita los salarios de "
    "las autoridades electorales. Las tres, sin embargo, comparten un mismo principio "
    "rector: la austeridad como criterio de rediseño institucional.")

add_heading(doc, "3.1. El tope de quince regidurías (artículo 115)", level=2)
body(doc,
    "La reforma al artículo 115 recorta la estructura de los ayuntamientos del país. "
    "Impone un límite máximo de quince regidurías por cabildo. La regiduría encarna la "
    "pluralidad política y la voz de las minorías en el gobierno municipal. Un tope "
    "uniforme comprime ese espacio en los municipios más grandes o socialmente "
    "complejos. El efecto de la medida no es solo presupuestal, como sugiere el "
    "discurso oficial. Al reducir los asientos disponibles, la reforma estrecha la "
    "entrada a la política local. También reconfigura la relación entre mayorías y "
    "minorías en el gobierno más cercano al ciudadano. Bajo el lenguaje de la "
    "eficiencia, la norma toca la arquitectura misma de la representación.")

add_heading(doc, "3.2. El tope del 0.70 por ciento a los congresos locales "
                 "(artículo 116)", level=2)
body(doc,
    "La reforma al artículo 116 fija un tope rígido al gasto de los congresos locales. "
    "Ese tope equivale al 0.70 por ciento del presupuesto de egresos de la entidad. La "
    "norma amarra así el financiamiento del legislativo estatal a una proporción "
    "invariable. Su propósito declarado es contener el gasto parlamentario y el "
    "dispendio. El efecto real de la medida, sin embargo, va bastante más allá del "
    "ahorro. Un techo fijo condiciona la autonomía del congreso y su capacidad de "
    "contrapeso frente al ejecutivo local. Un legislativo con presupuesto acotado "
    "difícilmente sostiene cuerpos técnicos y órganos de fiscalización sólidos. La "
    "austeridad roza aquí una cuestión mucho más delicada: el equilibrio entre poderes "
    "en las entidades.")

add_heading(doc, "3.3. Las restricciones salariales a las autoridades electorales "
                 "(artículo 134)", level=2)
body(doc,
    "La reforma al artículo 134 restringe los salarios de las autoridades electorales "
    "locales. Establece que ningún servidor público debe ganar más que la persona "
    "titular de la Presidencia. El decreto añade una regla adicional: esas autoridades "
    "no pueden recibir prestaciones fuera de la ley. En el plano simbólico, la medida "
    "reduce privilegios visibles de la alta burocracia. En el plano operativo, su "
    "alcance real depende por completo de la reglamentación. Si solo elimina "
    "percepciones extralegales, la reforma se limita a racionalizar el gasto. Si "
    "comprime en exceso los salarios, dificulta atraer y retener personal "
    "especializado. Ese personal es, justamente, el que garantiza la calidad técnica de "
    "las elecciones.")

add_heading(doc, "3.4. El calendario de aplicación", level=2)
body(doc,
    "El diseño temporal del decreto pesa tanto como su contenido sustantivo. Los topes "
    "presupuestales y salariales producen efectos de inmediato, rumbo a las elecciones "
    "de 2027. Otras disposiciones del mismo ciclo difieren su vigencia hasta el año "
    "2030. Esta gradualidad calculada reparte en el tiempo el costo político de las "
    "medidas. También escalona su impacto sobre las frágiles instituciones locales. La "
    "aplicación acelerada de los topes, en particular, anticipa tensiones y litigios "
    "inevitables. El ensayo retoma con detalle ese punto más adelante.")

# --------------- 4. ANTECEDENTES -------------------------------------
add_heading(doc, "4. Los antecedentes que hicieron factible la reforma", level=1)

body(doc,
    "La reforma de 2026 no surge de la nada ni improvisa su método. Dos antecedentes "
    "explican con claridad su viabilidad jurídica y política. El primero es la "
    "reestructuración del Instituto Electoral de la Ciudad de México, avalada por la "
    "Corte en 2022. El segundo es la reforma de 2025 sobre reelección y nepotismo. Uno "
    "preparó el terreno en el plano de la doctrina constitucional. El otro lo hizo en "
    "la ingeniería temporal de las reformas electorales.")

add_heading(doc, "4.1. El ensayo de 2022 y la Controversia Constitucional 122/2022",
            level=2)
body(doc,
    "La reestructuración del Instituto Electoral capitalino funcionó como un modelo "
    "previo de austeridad. Aquella intervención redujo estructuras y percepciones en "
    "nombre del ahorro público. Los afectados la impugnaron por la vía de la "
    "controversia constitucional. La Suprema Corte resolvió finalmente el caso en la "
    "Controversia Constitucional 122/2022. Al validar los recortes, la Corte sentó un "
    "precedente decisivo para el futuro. Es constitucional reducir estructuras y "
    "contener el gasto de los organismos electorales locales. La única condición es no "
    "afectar el núcleo esencial de sus funciones.")

body(doc,
    "Ese criterio de la Corte abrió la puerta jurídica al decreto de 2026. El tribunal "
    "distinguió entre la estructura, que se puede ajustar, y el núcleo funcional, que "
    "se protege. Aceptó que la autonomía electoral no equivale a un presupuesto ni a "
    "una nómina intocables. Con ese respaldo, el legislador pudo avanzar con confianza "
    "en la contención del gasto local. El caso capitalino operó, entonces, como un "
    "verdadero ensayo administrativo. Probó en un ámbito acotado la resistencia "
    "jurídica de toda una estrategia. Esa estrategia luego subió a rango constitucional "
    "y se extendió a todo el país.")

add_heading(doc, "4.2. El freno a las carreras políticas: la reforma de 2025",
            level=2)
body(doc,
    "El segundo antecedente es la reforma de 2025 sobre reelección y nepotismo. Esta "
    "reforma no tocó estructuras administrativas ni presupuestos. Intervino, en cambio, "
    "directamente sobre la continuidad personal y familiar en el poder. Prohibió la "
    "reelección inmediata y el traspaso de cargos entre parientes cercanos. Con ello "
    "atacó dos mecanismos clásicos de perpetuación de las élites políticas locales.")

body(doc,
    "El rasgo más revelador de esta reforma es su cuidadoso calendario. Sus efectos se "
    "difirieron por completo hasta el año 2030. Al posponer la vigencia, el costo "
    "político de la medida se trasladó al futuro. La norma pudo aprobarse con fuerte "
    "carga simbólica y sin tocar de inmediato a los actores en funciones. Esta técnica "
    "consiste en legislar hoy efectos que solo se sentirán mañana. El decreto de 2026 "
    "comparte exactamente esa misma lógica temporal. Ambos administran los tiempos para "
    "reducir la resistencia y escalonar el impacto.")

# --------------- 5. LA TESIS DEL CICLO REFORMADOR --------------------
add_heading(doc, "5. Un ciclo reformador continuo: la tesis del cambio gradual",
            level=1)

body(doc,
    "Las reformas descritas hasta aquí no son hechos aislados entre sí. Forman las "
    "piezas ordenadas de un ciclo reformador continuo. Ese ciclo busca centralizar el "
    "control sobre el acceso y la permanencia en la política local. El cambio electoral "
    "en México no llega por una sola reforma de gran calado. Esa fue, justamente, la "
    "ambición frustrada del Plan A presidencial. El cambio avanza, en su lugar, por "
    "acumulación de reformas parciales y sucesivas. Y esas reformas se expanden poco a "
    "poco por todo el territorio nacional.")

body(doc,
    "Vistos en conjunto, los tres momentos dibujan una secuencia coherente. El ensayo "
    "capitalino de 2022 probó que se podían recortar estructuras electorales locales. "
    "La reforma de 2025 introdujo el control sobre la permanencia en el poder y "
    "perfeccionó la técnica del diferimiento. El decreto de 2026 extendió la austeridad "
    "a las regidurías, los congresos y las autoridades electorales. Cada eslabón se "
    "apoya en el anterior. El precedente de la Corte habilita la contención del gasto. "
    "El diferimiento habilita las medidas de alto costo. La concentración en lo local "
    "evita las mayorías calificadas que exige una reforma federal.")

body(doc,
    "El efecto acumulado de esa secuencia desplaza el eje del debate público. La "
    "discusión suele concentrarse en el diseño electoral de alcance nacional. Se habla "
    "de la fórmula de representación, del dinero de los partidos y de la integración "
    "del Congreso. Mientras tanto, la transformación real avanza en el terreno "
    "subnacional. Ese terreno resulta mucho menos visible y menos vigilado por la "
    "opinión pública. Al controlar las condiciones locales, el ciclo incide sobre las "
    "bases mismas de la competencia. Y lo hace sin librar la batalla, más costosa y "
    "expuesta, de la gran reforma nacional. La gradualidad no es aquí una limitación, "
    "sino un método deliberado.")

body(doc,
    "Conviene, sin embargo, matizar con cuidado el argumento anterior. Un ciclo con "
    "dirección clara no supone un plan maestro pensado en todos sus detalles. Buena "
    "parte de la secuencia responde también a la pura contingencia política. Depende de "
    "lo que la negociación permitió, de lo que la Corte avaló y de lo que resultó "
    "rentable en cada momento. Lo verdaderamente relevante, para los fines de este "
    "ensayo, es el patrón agregado. Ese patrón centraliza el control sobre lo local "
    "mediante ajustes parciales y sucesivos. Y trasciende, por sí mismo, la intención "
    "puntual de cada reforma.")

# --------------- 6. RETOS Y PRUEBAS PARA 2027 Y 2030 -----------------
add_heading(doc, "6. Retos y pruebas para 2027 y 2030", level=1)

body(doc,
    "Las próximas elecciones serán el verdadero examen de todo este ciclo reformador. "
    "Dos grandes preguntas ordenan los retos que vienen por delante. La primera es de "
    "naturaleza estrictamente operativa. Cabe preguntar si los ajustes económicos minan "
    "la capacidad de los organismos públicos locales electorales. Esa capacidad es la "
    "que les permite organizar comicios equitativos y confiables. La otra posibilidad "
    "es que los recortes solo reduzcan privilegios sin dañar la función esencial. La "
    "distinción entre ambos escenarios es crucial y no se resuelve en abstracto.")

body(doc,
    "Un tope que elimina pagos extralegales y racionaliza el gasto es una cosa. Un "
    "recorte que priva a los organismos de recursos básicos es algo muy distinto. Esos "
    "recursos sirven para capacitar debidamente a los funcionarios de casilla. Sirven "
    "también para actualizar los padrones y fiscalizar las campañas electorales. Y "
    "sirven, además, para resolver las impugnaciones con la calidad que exige la "
    "democracia. La frontera entre la austeridad razonable y el daño institucional se "
    "dirimirá en la práctica. Se dirimirá, en concreto, elección por elección.")

body(doc,
    "La segunda pregunta es de naturaleza jurídica. La aplicación acelerada de los "
    "topes hace previsible una amplia ola de litigios. Los estados, los congresos "
    "locales y los organismos electorales disponen de vías para impugnar. Cuentan, "
    "sobre todo, con la controversia constitucional y con la acción de "
    "inconstitucionalidad. El precedente de 2022 sugiere ya una respuesta probable de "
    "la Corte. El tribunal tendería a validar los recortes mientras no se afecte el "
    "núcleo funcional. Pero la escala y la rapidez de los nuevos topes cambian los "
    "términos del problema. La frontera entre lo ajustable y lo intangible volverá, muy "
    "probablemente, a los tribunales.")

body(doc,
    "Los comicios de 2027 darán la primera evidencia sobre el impacto de la austeridad. "
    "El año 2030 marcará después otro momento verdaderamente clave. Entonces entrarán en "
    "vigor los efectos diferidos de la reforma sobre reelección y nepotismo. El ciclo "
    "desplegará así todos sus componentes de manera simultánea. Solo entonces se podrá "
    "evaluar el resultado con datos duros y no con conjeturas. Se sabrá si el rediseño "
    "local reforzó la austeridad sin sacrificar la equidad. O si, por el contrario, "
    "erosionó la capacidad de competir en el gobierno más cercano a la gente.")

# --------------- 7. CONCLUSIONES -------------------------------------
add_heading(doc, "7. Conclusiones", level=1)

body(doc,
    "La reforma electoral de 2026 muestra una forma peculiar de cambiar el régimen. Esa "
    "forma renuncia a la gran reforma única y prefiere acumular ajustes parciales. El "
    "proyecto nació como una ambiciosa iniciativa sistémica y nacional, el Plan A. Ese "
    "plan proponía eliminar las plurinominales, reducir el costo electoral y ampliar el "
    "voto electrónico. La negociación política lo redujo al Plan B, un decreto de "
    "austeridad local. El decreto recorta las regidurías a un máximo de quince por "
    "cabildo. Fija además un tope del 0.70 por ciento para los congresos locales. Y "
    "limita, por último, los salarios de las autoridades electorales.")

body(doc,
    "Ese desenlace no fue en realidad una derrota del proyecto reformador. Al contrario, "
    "reveló con nitidez su verdadera lógica de fondo. El decreto se apoyó en el "
    "precedente firme de la Controversia Constitucional 122/2022. También heredó la útil "
    "técnica del diferimiento de la reforma de 2025. Con esas dos bases, se integró en "
    "un ciclo reformador continuo. El ciclo desplaza el control desde el diseño nacional "
    "hacia las condiciones locales. La transformación avanza por acumulación y se "
    "expande por el territorio. Y administra los tiempos para repartir el costo político "
    "entre varios momentos.")

body(doc,
    "El veredicto definitivo sobre este ciclo sigue todavía abierto. Todo depende de "
    "cómo se apliquen en concreto las medidas. La austeridad podría recordarse como una "
    "racionalización necesaria del gasto público. O podría marcar el punto en que la "
    "contención empezó a debilitar a los organismos locales. Las elecciones de 2027 y "
    "2030 serán el tribunal donde se dirima esa disputa. La probable judicialización de "
    "los topes será parte del mismo juicio. Este ensayo no pretende anticipar el fallo "
    "final. Solo ofrece las coordenadas para entenderlo: una democracia local que se "
    "reconfigura peldaño a peldaño.")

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
