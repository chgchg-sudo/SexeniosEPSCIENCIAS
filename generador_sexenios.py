# -*- coding: utf-8 -*-
"""
Generador de informe para evaluación de sexenios (Biblioteca UAM)
Excel (informe 680 de iMarina)  ->  Word con el formato de la plantilla de sexenios.

Módulo de generación (sin interfaz). La interfaz web está en app.py (Streamlit).
Requisitos: pandas, openpyxl, python-docx
La plantilla Word (PLANTILLA) debe estar en la misma carpeta que este script.
Si no se encuentra, se usa un documento en blanco (con estilos por defecto).
"""
import os
import re
import io
import pandas as pd
from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor, Twips

try:
    _CARPETA = os.path.dirname(os.path.abspath(__file__))
except NameError:            # en Jupyter/Colab no existe __file__
    _CARPETA = os.getcwd()
PLANTILLA = os.path.join(_CARPETA, "plantilla_sexenio_Ciencias_EPS_1.docx")
SALTO_PAGINA = True   # una aportación por página
COLOR_VINETA_ANIDADA = "0070C0"   # color (hex) de las viñetas de Autor de correspondencia, etc.

SIN_INFO = "Sin información"
PENDIENTE = "Añadir valor"   # marca verde en los campos que se rellenan a mano
COLOR_SIN_INFO = RGBColor(0xC0, 0x00, 0x00)   # rojo oscuro para destacar "Sin información"


# ----------------------------------------------------------------------
#  Utilidades de datos
# ----------------------------------------------------------------------
def val(row, col):
    """Devuelve el valor de la columna como texto limpio, o '' si no hay dato."""
    v = row.get(col, None)
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(v, pd.Timestamp):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    s = str(v).strip()
    return "" if s in ("-", "nan", "NaN", "None") else s


def primero(row, *cols):
    """Primer valor no vacío entre varias posibles columnas."""
    for c in cols:
        s = val(row, c)
        if s:
            return s
    return ""


def formatear_issn_isbn(valor):
    """Devuelve (issn1, issn2). Acepta ISSN (8), ISBN (13), dos ISSN con o sin espacio."""
    s = str(valor).strip() if valor is not None else ""
    if s.lower() in ("", "-", "nan", "none"):
        return "", ""
    if " " in s:
        g = s.split()
        if len(g) == 2 and all(len(x) == 8 for x in g):
            return f"{g[0][:4]}-{g[0][4:]}", f"{g[1][:4]}-{g[1][4:]}"
    if len(s) == 8:
        return f"{s[:4]}-{s[4:]}", ""
    if len(s) == 16:
        return f"{s[:4]}-{s[4:8]}", f"{s[8:12]}-{s[12:]}"
    return s, ""


def formatear_autores(texto):
    if not texto or (isinstance(texto, float) and pd.isna(texto)):
        return ""
    salida = []
    for autor in str(texto).split(";"):
        autor = autor.strip()
        if not autor:
            continue
        partes = autor.split(",")
        nombre = partes[1].strip() if len(partes) > 1 else ""
        if nombre:
            salida.append(f"{partes[0].strip()} {nombre[0]}")
        else:
            salida.append(partes[0].strip())
    return ", ".join(salida).replace(".", "")


# ----------------------------------------------------------------------
#  Utilidades de Word
# ----------------------------------------------------------------------
def add_hyperlink(p, url, texto):
    if not url:
        return
    r_id = p.part.relate_to(
        url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True)
    h = OxmlElement("w:hyperlink")
    h.set(qn("r:id"), r_id)
    h.set(qn("w:history"), "1")
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    st = OxmlElement("w:rStyle")
    st.set(qn("w:val"), "Hipervnculo")      # estilo "Hyperlink" de la plantilla
    rpr.append(st)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rpr.append(u)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.text = texto
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    h.append(r)
    p._p.append(h)


_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
NUM_O, NUM_COLOR = 90, 91   # ids de las listas añadidas


def _asegurar_numeraciones(doc):
    """Añade dos listas: viñeta 'o' de segundo nivel y viñeta de color."""
    numbering = doc.part.numbering_part.element
    simbolo = "\uf0b7"
    abs_o = parse_xml(f'''<w:abstractNum {_NS} w:abstractNumId="{NUM_O}">
      <w:multiLevelType w:val="hybridMultilevel"/>
      <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="{simbolo}"/>
        <w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr>
        <w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/></w:rPr></w:lvl>
      <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/>
        <w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
        <w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New" w:hint="default"/></w:rPr></w:lvl>
    </w:abstractNum>''')
    abs_c = parse_xml(f'''<w:abstractNum {_NS} w:abstractNumId="{NUM_COLOR}">
      <w:multiLevelType w:val="hybridMultilevel"/>
      <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="{simbolo}"/>
        <w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
        <w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/>
        <w:color w:val="{COLOR_VINETA_ANIDADA}"/></w:rPr></w:lvl>
    </w:abstractNum>''')
    primera_num = numbering.find(qn("w:num"))
    for a in (abs_o, abs_c):
        if primera_num is not None:
            primera_num.addprevious(a)      # los abstractNum deben ir antes de los num
        else:
            numbering.append(a)
    for num_id, abs_id in ((NUM_O, NUM_O), (NUM_COLOR, NUM_COLOR)):
        numbering.append(parse_xml(
            f'<w:num {_NS} w:numId="{num_id}"><w:abstractNumId w:val="{abs_id}"/></w:num>'))


def _texto(p, texto, bold=False, italic=False, underline=False):
    """Añade texto al párrafo. 'Sin información' se destaca en rojo (negrita y cursiva);
    'Añadir valor' lleva resaltado verde para indicar que hay que cumplimentarlo."""
    for trozo in re.split(f"({re.escape(SIN_INFO)}|{re.escape(PENDIENTE)})", texto):
        if not trozo:
            continue
        r = p.add_run(trozo)
        if trozo == SIN_INFO:
            r.bold, r.italic = True, True
            r.font.color.rgb = COLOR_SIN_INFO
        elif trozo == PENDIENTE:
            r.font.highlight_color = WD_COLOR_INDEX.BRIGHT_GREEN
        else:
            r.bold = bold or None
            r.italic = italic or None
            r.underline = underline or None


def _rellenar(p, partes, etiqueta_negrita=False):
    """partes: str | ('b', txt) | ('u', txt) | ('i', txt) | ('link', url, txt).
    Con etiqueta_negrita, si la primera parte es texto con ':', la etiqueta (hasta ':') va en negrita."""
    partes = list(partes)
    if etiqueta_negrita and partes and isinstance(partes[0], str) and ":" in partes[0]:
        txt = partes[0]
        i = txt.index(":") + 1
        partes[0:1] = [("b", txt[:i]), txt[i:]]
    for parte in partes:
        if isinstance(parte, str):
            _texto(p, parte)
        elif parte[0] == "link":
            add_hyperlink(p, parte[1], parte[2])
        else:
            _texto(p, parte[1], bold=parte[0] == "b", italic=parte[0] == "i",
                   underline=parte[0] == "u")


def vineta(doc, partes, nivel=0):
    """Viñeta; nivel=1 añade una sangría extra (viñeta anidada)."""
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent = Twips(360 * (1 + nivel))
    p.paragraph_format.first_line_indent = Twips(-360)   # las líneas largas quedan alineadas
    _rellenar(p, partes, etiqueta_negrita=True)
    return p


def _lista(p, num_id, ilvl):
    numpr = p._p.get_or_add_pPr().get_or_add_numPr()
    numpr.get_or_add_ilvl().val = ilvl
    numpr.get_or_add_numId().val = num_id


def vineta_o(doc, partes):
    """Viñeta de segundo nivel con 'o' (sub-elementos de Scopus y WoS)."""
    p = doc.add_paragraph(style="List Bullet")
    _lista(p, NUM_O, 1)
    p.paragraph_format.left_indent = Twips(720)
    p.paragraph_format.first_line_indent = Twips(-360)
    _rellenar(p, partes, etiqueta_negrita=True)
    return p


def vineta_color(doc, partes):
    """Viñeta anidada con la viñeta de color COLOR_VINETA_ANIDADA."""
    p = doc.add_paragraph(style="List Bullet")
    _lista(p, NUM_COLOR, 0)
    p.paragraph_format.left_indent = Twips(720)
    p.paragraph_format.first_line_indent = Twips(-360)
    _rellenar(p, partes)
    return p


def sin_vineta(doc, partes, sangrado=0):
    """Línea sin viñeta; sangrado en twips (0 = al margen, 360 = a la altura del texto de las viñetas)."""
    p = doc.add_paragraph(style="List Bullet")
    numpr = p._p.get_or_add_pPr().get_or_add_numPr()
    numpr.get_or_add_ilvl().val = 0
    numpr.get_or_add_numId().val = 0
    p.paragraph_format.left_indent = Twips(sangrado)
    p.paragraph_format.first_line_indent = Twips(0)
    _rellenar(p, partes)
    return p


# 'cabecera' y 'sub' se mantienen por claridad del código, pero ahora también llevan viñeta
cabecera = vineta
sub = vineta


def campo(doc, etiqueta, valor, url=""):
    """Línea 'Etiqueta:<tab>valor' de la cabecera de cada aportación (con enlace si hay url)."""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Twips(4000)
    p.paragraph_format.first_line_indent = Twips(-4000)
    p.paragraph_format.tab_stops.add_tab_stop(Twips(4000))   # valores alineados en columna
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)               # campos juntos, como una ficha
    p.add_run(f"{etiqueta}:\t").bold = True
    if url and valor:
        add_hyperlink(p, url, valor)
    else:
        _texto(p, valor or SIN_INFO)
    return p


def doi_o_isbn(row):
    """Devuelve (texto, url). DOI de 'Doi/ISBN…' como https://doi.org/...; si no hay DOI,
    el ISBN de 13 cifras de 'ISSN/ISBN' (sin enlace)."""
    doi = val(row, "Doi/ISBN…")
    if doi:
        url = doi if doi.lower().startswith("http") else f"https://doi.org/{doi}"
        return url, url
    bruto = val(row, "ISSN/ISBN")
    if len(re.sub(r"\D", "", bruto)) == 13 and not re.search(r"[A-Za-z]", bruto):
        return bruto, ""
    return "", ""


def con_ver(etiqueta, url, extra=""):
    """Partes de una viñeta del tipo 'Etiqueta: [Ver]' (el enlace solo si hay url)."""
    partes = [etiqueta + (extra if extra else ":") + " "]
    if url:
        partes.append(("link", url, "Comprobar"))
    else:
        partes.append(SIN_INFO)
    return partes


# ----------------------------------------------------------------------
#  Bloques del documento
# ----------------------------------------------------------------------
def _linea_inferior(p, color="7F7F7F"):
    """Línea fina bajo un párrafo (separa visualmente cada aportación)."""
    ppr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    for k, v in (("val", "single"), ("sz", "8"), ("space", "4"), ("color", color)):
        b.set(qn(f"w:{k}"), v)
    bdr.append(b)
    ppr.insert_element_before(
        bdr, "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap",
        "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi",
        "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing",
        "w:mirrorIndents", "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
        "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr",
        "w:pPrChange")


def bloque_cabecera(doc, row, n):
    h = doc.add_heading(level=1)
    h.add_run(f"Aportación {n}: ").bold = True
    h.add_run(val(row, "DocType"))
    if SALTO_PAGINA and n > 1:
        h.paragraph_format.page_break_before = True
    _linea_inferior(h)

    issn1, issn2 = formatear_issn_isbn(row.get("ISSN/ISBN", ""))
    campo(doc, "Autores", formatear_autores(row.get("Author", "")))
    campo(doc, "Fecha de publicación", val(row, "PubYear"))
    campo(doc, "Título", primero(row, "Titulo", "Title"))
    campo(doc, "Referencia bibliográfica", val(row, "rfRef"))
    handle = val(row, "Handle")
    campo(doc, "Handle repositorio Biblos-e Archivo",
          f"http://hdl.handle.net/{handle}" if handle else "",
          url=f"http://hdl.handle.net/{handle}" if handle else "")
    campo(doc, "Revista o Publicación fuente", val(row, "Source"))
    texto_doi, url_doi = doi_o_isbn(row)
    campo(doc, "DOI o ISBN", texto_doi, url=url_doi)
    ultimo = campo(doc, "ISSN o ISBN", ", ".join(x for x in (issn1, issn2) if x))
    ultimo.paragraph_format.space_after = Pt(10)


def bloque_enlaces(doc, row):
    doc.add_heading("Enlaces a fuentes consultadas", level=2)
    doi, eid, ut = val(row, "Doi/ISBN…"), val(row, "EID"), val(row, "UT")
    item, handle = val(row, "idItem"), val(row, "Handle")
    enlaces = [
        ("DOI", f"https://doi.org/{doi}" if doi else ""),
        ("Scopus", f"https://www.scopus.com/record/display.uri?eid={eid}&origin=inward&txGid" if eid else ""),
        ("WoS", f"https://www.webofscience.com/wos/woscc/full-record/{ut}" if ut else ""),
        ("iMarina", f"https://portalcientifico.uam.es/es/ipublic/item/{item}" if item else ""),
        ("Biblos-e Archivo", f"https://repositorio.uam.es/handle/{handle}" if handle else ""),
    ]
    for nombre, url in enlaces:
        if url:
            vineta(doc, [("link", url, nombre)])


def bloque_contribucion(doc, row):
    ut = val(row, "UT")
    doc.add_heading("Contribución al progreso del conocimiento del área", level=2)

    sin_vineta(doc, [("u", "Información para incluir en el resumen:")])
    cabecera(doc, [("b", "Autoría")])
    intl = val(row, "InternationalCol")
    intl = {"Y": "Sí", "N": "No"}.get(intl.upper(), intl)
    vineta_o(doc, [f"Autor de correspondencia: {PENDIENTE}"])
    vineta_o(doc, ["Coautoría internacional: ", intl or SIN_INFO])
    vineta_o(doc, [f"Posición dentro de la firma: {PENDIENTE}"])
    vineta_o(doc, [("b", "Taxonomía CRediT:"), " ", ("link", "https://credit.niso.org/", "Comprobar")])

    cabecera(doc, [("b", "Proyectos")])
    proyectos = [x.strip() for x in val(row, "Funding").split(";") if x.strip()]
    for proyecto in proyectos or [SIN_INFO]:      # un proyecto por línea
        sin_vineta(doc, [proyecto], sangrado=360)

    vineta(doc, [("b", "Objetivos de Desarrollo Sostenible:"),
                 " comprobar en el apartado "
                 "\"Categories/Classification\" de la página web de la publicación en WoS: ",
                 ("link", f"https://www.webofscience.com/wos/woscc/full-record/{ut}", "Comprobar")
                 if ut else SIN_INFO])


def bloque_indicios(doc, row):
    doi, eid, ut = val(row, "Doi/ISBN…"), val(row, "EID"), val(row, "UT")
    handle = val(row, "Handle")
    doc.add_heading("Indicios de calidad", level=2)

    # --- Uso de la publicación
    doc.add_heading("Uso de la publicación", level=3)
    vineta(doc, con_ver("Estadísticas de uso de la publicación en la revista",
                        f"https://doi.org/{doi}" if doi else ""))
    vineta(doc, con_ver("Estadísticas de uso en el repositorio Biblos-e Archivo (pulsar en el "
                        "apartado 'Estadísticas' de la publicación en el Repositorio)",
                        f"https://hdl.handle.net/{handle}" if handle else ""))

    vineta(doc, [("b", "Scopus")])
    p = vineta_o(doc, [f"Número de citas: {val(row, 'CitesSJR') or SIN_INFO} "])
    if eid:
        add_hyperlink(p, f"https://www.scopus.com/record/display.uri?eid={eid}", "Comprobar")
    vineta_o(doc, [f"Percentil de cita: {PENDIENTE}"])
    vineta_o(doc, [f"FWCI: {PENDIENTE}"])

    vineta(doc, [("b", "WoS")])
    p = vineta_o(doc, [f"Número de citas: {val(row, 'CitesWoS') or SIN_INFO} "])
    if ut:
        add_hyperlink(p, f"https://www.webofscience.com/wos/woscc/full-record/{ut}", "Comprobar")
    vineta_o(doc, [f"Percentil de cita: {PENDIENTE}"])
    vineta_o(doc, [f"CNCI: {PENDIENTE}"])

    vineta(doc, con_ver("Número de citas en Dimensions",
                        f"https://badge.dimensions.ai/details/doi/{doi}" if doi else ""))

    # --- Impacto científico
    doc.add_heading("Impacto Científico a nivel del Medio de difusión", level=3)

    def indicadores(titulo, categoria, valores):
        """Viñeta con título en negrita y una subviñeta 'o' por indicador."""
        vineta(doc, [("b", titulo)])
        etiquetas = ["IF", "Cuartil", "Decil", "Tercil", "Mejor posición", categoria]
        for etiqueta, valor in zip(etiquetas, valores):
            vineta_o(doc, [f"{etiqueta}: {valor or SIN_INFO}"])

    indicadores("Impacto WoS", "Categoría en JCR",
                [val(row, "IFWoS"), val(row, "CuartilWoS"), val(row, "DecilWoS"),
                 val(row, "TercilWoS"), val(row, "BestPositionWoS"), val(row, "BestCategoryWoS")])
    vineta(doc, [f"Journal Citation Indicator: {PENDIENTE}"])
    vineta(doc, [f"Article Influence Score: {PENDIENTE}"])

    # Scopus/SJR: se rellena solo si el Excel trae estas columnas (nombres supuestos)
    indicadores("Impacto Scopus", "Categoría en SJR",
                [primero(row, "IFSJR", "SJR"), val(row, "CuartilSJR"), val(row, "DecilSJR"),
                 val(row, "TercilSJR"), val(row, "BestPositionSJR"), val(row, "BestCategorySJR")])
    sub(doc, [f"Bases de datos que indexan la publicación: {PENDIENTE}"])
    sub(doc, [f"Información sobre la editorial y la revista: {PENDIENTE}"])

    # --- Impacto social
    doc.add_heading("Impacto Social", level=3)
    plumx = f"https://plu.mx/plum/a/?doi={doi}" if doi else ""
    vineta(doc, con_ver("Número de menciones en PlumX", plumx))
    vineta(doc, con_ver("Número de menciones en The Lens",
                        f"https://www.lens.org/lens/search/scholar/list?q=ids.doi:{doi}" if doi else ""))
    vineta(doc, con_ver("Número de interacciones en Almetrics",
                        f"https://www.altmetric.com/details/doi/{doi}" if doi else ""))
    vineta(doc, con_ver("Número de interacciones en PlumX", plumx))


def bloque_open_access(doc, row):
    doi, handle = val(row, "Doi/ISBN…"), val(row, "Handle")
    doc.add_heading("Evidencias de contribución al acceso abierto y la Ciencia Abierta", level=2)

    oa = val(row, "Open Access")
    oa_texto = SIN_INFO if not oa else ("No" if oa.upper() == "N" else "Sí")
    vineta(doc, [f"¿La publicación es Open Access?: {oa_texto}"])
    vineta(doc, con_ver("Confirmar aquí la política Open Access de la publicación",
                        f"https://doi.org/{doi}" if doi else ""))
    vineta(doc, [f"Vía de cumplimiento de Open Access: {PENDIENTE}"])
    vineta(doc, [f"Uso de licencias Creative Commons: {PENDIENTE}"])
    doc.add_heading("Depósito en repositorios", level=3)
    sub(doc, [f"Depósito en repositorios de impacto: {PENDIENTE}"])
    sub(doc, [f"Datasets disponibles en abierto: {PENDIENTE}"])
    p = vineta(doc, ["Enlace estable en Biblos-e Archivo (UAM): "])
    if handle:
        add_hyperlink(p, f"http://hdl.handle.net/{handle}", f"http://hdl.handle.net/{handle}")
    else:
        _texto(p, SIN_INFO)
    vineta(doc, [f"Enlace/s en otro/s repositorio/s: {PENDIENTE}"])


# ----------------------------------------------------------------------
#  Generación
# ----------------------------------------------------------------------
def _documento_base():
    """Abre la plantilla y vacía su contenido para heredar sus estilos."""
    if os.path.exists(PLANTILLA):
        doc = Document(PLANTILLA)
        body = doc.element.body
        for el in list(body):
            if not el.tag.endswith("}sectPr"):
                body.remove(el)
        _asegurar_numeraciones(doc)
        return doc
    doc = Document()
    _asegurar_numeraciones(doc)
    return doc


def plantilla_disponible():
    """True si se ha encontrado la plantilla Word junto al script."""
    return os.path.exists(PLANTILLA)


def generar_docx(excel):
    """Genera el informe Word a partir del Excel (ruta o archivo subido).
    Devuelve (bytes del .docx, número de aportaciones)."""
    df = pd.read_excel(excel)
    doc = _documento_base()
    for i, (_, row) in enumerate(df.iterrows(), start=1):
        bloque_cabecera(doc, row, i)
        bloque_enlaces(doc, row)
        bloque_contribucion(doc, row)
        bloque_indicios(doc, row)
        bloque_open_access(doc, row)
    for seccion in doc.sections:          # márgenes verticales algo menores: cabe más por página
        seccion.top_margin = Cm(2)
        seccion.bottom_margin = Cm(2)
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue(), len(df)
