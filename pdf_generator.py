"""
pdf_generator.py  — v3
Fix definitivo de links internos:
- Eliminado NumberedCanvas (interfería con bookmarkPage)
- Numeración de página con onFirstPage/onLaterPages callbacks
- bookmarkPage correcto por página
- <a href="#key"> confirmado funcionando
"""

from datetime import datetime
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    PageBreak, HRFlowable
)
from reportlab.lib.colors import HexColor
from reportlab.platypus.flowables import Flowable

# ── Colores ───────────────────────────────────────────────────────────────────
COLOR_BG_DARK    = HexColor("#1A1A2E")
COLOR_PRIMARY    = HexColor("#E94560")
COLOR_ACCENT     = HexColor("#0F3460")
COLOR_LIGHT_TEXT = HexColor("#FFFFFF")
COLOR_DARK_TEXT  = HexColor("#1A1A2E")
COLOR_ROW_EVEN   = HexColor("#F4F6FF")
COLOR_ROW_ODD    = HexColor("#FFFFFF")
COLOR_HEADER_ROW = HexColor("#0F3460")
COLOR_BORDER     = HexColor("#D0D8F0")
COLOR_PRICE      = HexColor("#E94560")
COLOR_MUTED      = HexColor("#8899BB")

PAGE_W, PAGE_H = A4
MARGIN = 18 * mm


# ── Anchor flowable ───────────────────────────────────────────────────────────
class AnchorFlowable(Flowable):
    """
    Named destination para links internos del PDF.
    Debe ir al INICIO de la página (justo después del PageBreak).
    bookmarkPage registra la página actual en el momento en que draw() se llama.
    NO usar NumberedCanvas junto con esto — interfiere.
    """
    def __init__(self, key, title=""):
        Flowable.__init__(self)
        self.key   = key
        self.title = title

    def wrap(self, *args):
        return (0, 0)   # no ocupa espacio visual

    def draw(self):
        c = self.canv
        # Destino: página actual, vista desde el tope
        c.bookmarkPage(self.key, fit="XYZ", left=0, top=PAGE_H, zoom=0)
        # Outline / marcadores laterales del PDF viewer
        if self.title:
            c.addOutlineEntry(self.title, self.key, level=0, closed=False)


# ── Callback de pie de página (reemplaza NumberedCanvas) ─────────────────────
def _page_footer(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica", 7)
    canvas.setFillColor(COLOR_MUTED)
    canvas.drawRightString(PAGE_W - MARGIN, 8 * mm, f"Página {doc.page}")
    canvas.setStrokeColor(COLOR_BORDER)
    canvas.setLineWidth(0.4)
    canvas.line(MARGIN, 11 * mm, PAGE_W - MARGIN, 11 * mm)
    canvas.restoreState()


# ── Generador principal ───────────────────────────────────────────────────────
def generate_pdf(output_path: str, categories: dict, lista_name: str):
    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        rightMargin=MARGIN,
        leftMargin=MARGIN,
        topMargin=MARGIN,
        bottomMargin=20 * mm,
        title=f"Lista de Precios — {lista_name}",
        author="Generador de Lista de Precios",
        subject=f"Lista de Precios — {lista_name}",
    )

    styles = _build_styles()
    story  = []

    # Anchor del índice (página 1)
    story.append(AnchorFlowable("__indice__", "Índice"))
    story += _build_cover(styles, lista_name, categories)

    # Secciones por categoría
    for cat_key, cat_data in categories.items():
        story.append(PageBreak())
        # El AnchorFlowable va PRIMERO en la nueva página
        story.append(AnchorFlowable(cat_key, cat_data["name"]))
        story += _build_category_section(styles, cat_key, cat_data)

    # SIN canvasmaker — los callbacks manejan el pie de página
    doc.build(
        story,
        onFirstPage=_page_footer,
        onLaterPages=_page_footer,
    )


# ── Portada + Índice ──────────────────────────────────────────────────────────
def _build_cover(styles, lista_name, categories):
    elems = []
    fecha = datetime.now().strftime("%d/%m/%Y")

    # Encabezado oscuro
    hdr = Table(
        [[Paragraph('<font color="white"><b>LISTA DE PRECIOS</b></font>',
                    styles["cover_title"])]],
        colWidths=[PAGE_W - 2 * MARGIN]
    )
    hdr.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,-1), COLOR_BG_DARK),
        ("TOPPADDING",    (0,0),(-1,-1), 20),
        ("BOTTOMPADDING", (0,0),(-1,-1), 20),
        ("LEFTPADDING",   (0,0),(-1,-1), 20),
    ]))
    elems.append(hdr)

    # Barra roja con nombre de lista y fecha
    sub = Table(
        [[Paragraph(
            f'<font color="white">&#9654; {lista_name}'
            f'&nbsp;&nbsp;|&nbsp;&nbsp;Generado: {fecha}</font>',
            styles["cover_sub"]
        )]],
        colWidths=[PAGE_W - 2 * MARGIN]
    )
    sub.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,-1), COLOR_PRIMARY),
        ("TOPPADDING",    (0,0),(-1,-1), 9),
        ("BOTTOMPADDING", (0,0),(-1,-1), 9),
        ("LEFTPADDING",   (0,0),(-1,-1), 20),
    ]))
    elems.append(sub)
    elems.append(Spacer(1, 16))

    elems.append(Paragraph("ÍNDICE DE CATEGORÍAS", styles["toc_title"]))
    elems.append(HRFlowable(width="100%", thickness=2,
                             color=COLOR_PRIMARY, spaceAfter=6))

    # Filas del índice — link a cada categoría
    rows = []
    for cat_key, cat_data in categories.items():
        qty      = len(cat_data["products"])
        cat_name = cat_data["name"]

        rows.append([
            Paragraph(
                f'<a href="#{cat_key}" color="#0F3460"><u><b>{cat_name}</b></u></a>',
                styles["toc_link"]
            ),
            Paragraph(
                f'<font color="#888888">{qty} productos</font>',
                styles["toc_qty"]
            ),
            Paragraph(
                f'<a href="#{cat_key}" color="#E94560"><b>&#187;</b></a>',
                styles["toc_arrow"]
            ),
        ])

    if rows:
        cw = [
            (PAGE_W - 2 * MARGIN) * 0.68,
            (PAGE_W - 2 * MARGIN) * 0.22,
            (PAGE_W - 2 * MARGIN) * 0.10,
        ]
        t = Table(rows, colWidths=cw)
        t.setStyle(TableStyle([
            ("ROWBACKGROUNDS", (0,0),(-1,-1), [COLOR_ROW_EVEN, COLOR_ROW_ODD]),
            ("TOPPADDING",     (0,0),(-1,-1), 10),
            ("BOTTOMPADDING",  (0,0),(-1,-1), 10),
            ("LEFTPADDING",    (0,0),(-1,-1), 14),
            ("RIGHTPADDING",   (0,0),(-1,-1), 14),
            ("LINEBELOW",      (0,0),(-1,-1), 0.5, COLOR_BORDER),
            ("VALIGN",         (0,0),(-1,-1), "MIDDLE"),
            ("ALIGN",          (1,0),(1,-1),  "RIGHT"),
            ("ALIGN",          (2,0),(2,-1),  "CENTER"),
        ]))
        elems.append(t)

    return elems


# ── Sección de categoría ──────────────────────────────────────────────────────
def _build_category_section(styles, cat_key, cat_data):
    """
    NOTA: el AnchorFlowable ya fue agregado ANTES de llamar a esta función
    en generate_pdf(). Esta función solo construye el contenido visual.
    """
    elems = []

    # Encabezado con link de regreso al índice
    hdr = Table(
        [[
            Paragraph(
                f'<font color="white"><b>{cat_data["name"].upper()}</b></font>',
                styles["cat_header"]
            ),
            Paragraph(
                '<a href="#__indice__" color="#AABBDD">'
                '<font size="8">&#8593; Volver al Índice</font></a>',
                styles["cat_header_right"]
            ),
        ]],
        colWidths=[
            (PAGE_W - 2 * MARGIN) * 0.75,
            (PAGE_W - 2 * MARGIN) * 0.25,
        ]
    )
    hdr.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,-1), COLOR_BG_DARK),
        ("TOPPADDING",    (0,0),(-1,-1), 13),
        ("BOTTOMPADDING", (0,0),(-1,-1), 13),
        ("LEFTPADDING",   (0,0),(-1,-1), 16),
        ("RIGHTPADDING",  (0,0),(-1,-1), 16),
        ("VALIGN",        (0,0),(-1,-1), "MIDDLE"),
        ("ALIGN",         (1,0),(1,0),   "RIGHT"),
    ]))
    elems.append(hdr)

    # Barra decorativa roja
    bar = Table([[""]], colWidths=[PAGE_W - 2 * MARGIN])
    bar.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,-1), COLOR_PRIMARY),
        ("TOPPADDING",    (0,0),(-1,-1), 2),
        ("BOTTOMPADDING", (0,0),(-1,-1), 2),
    ]))
    elems.append(bar)
    elems.append(Spacer(1, 6))

    products = cat_data["products"]
    if not products:
        elems.append(Paragraph("Sin productos disponibles en esta lista.",
                               styles["body"]))
        return elems

    # Tabla de productos
    header_row = [
        Paragraph("<b>Producto</b>", styles["table_header"]),
        Paragraph("<b>Precio</b>",   styles["table_header_right"]),
    ]
    rows = [header_row]
    for prod in products:
        rows.append([
            Paragraph(prod["name"],             styles["product_name"]),
            Paragraph(f'<b>{prod["price"]}</b>', styles["product_price"]),
        ])

    cw = [(PAGE_W - 2 * MARGIN) * 0.72, (PAGE_W - 2 * MARGIN) * 0.28]
    t  = Table(rows, colWidths=cw, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,0),  COLOR_HEADER_ROW),
        ("TEXTCOLOR",     (0,0),(-1,0),  COLOR_LIGHT_TEXT),
        ("FONTNAME",      (0,0),(-1,0),  "Helvetica-Bold"),
        ("FONTSIZE",      (0,0),(-1,0),  9),
        ("TOPPADDING",    (0,0),(-1,0),  7),
        ("BOTTOMPADDING", (0,0),(-1,0),  7),
        ("ROWBACKGROUNDS",(0,1),(-1,-1), [COLOR_ROW_EVEN, COLOR_ROW_ODD]),
        ("FONTSIZE",      (0,1),(-1,-1), 8),
        ("TOPPADDING",    (0,1),(-1,-1), 5),
        ("BOTTOMPADDING", (0,1),(-1,-1), 5),
        ("LEFTPADDING",   (0,0),(-1,-1), 10),
        ("RIGHTPADDING",  (0,0),(-1,-1), 10),
        ("VALIGN",        (0,0),(-1,-1), "MIDDLE"),
        ("LINEBELOW",     (0,0),(-1,-1), 0.3, COLOR_BORDER),
        ("LINEAFTER",     (0,0),(0,-1),  0.3, COLOR_BORDER),
    ]))
    elems.append(t)
    return elems


# ── Estilos ───────────────────────────────────────────────────────────────────
def _build_styles():
    def s(name, **kw):
        return ParagraphStyle(name=name, **kw)

    return {
        "cover_title": s("cover_title",
            fontName="Helvetica-Bold", fontSize=26,
            textColor=COLOR_LIGHT_TEXT, alignment=TA_CENTER),
        "cover_sub": s("cover_sub",
            fontName="Helvetica", fontSize=11,
            textColor=COLOR_LIGHT_TEXT, alignment=TA_LEFT),
        "toc_title": s("toc_title",
            fontName="Helvetica-Bold", fontSize=15,
            textColor=COLOR_BG_DARK, alignment=TA_LEFT,
            spaceBefore=8, spaceAfter=4),
        "toc_link": s("toc_link",
            fontName="Helvetica", fontSize=11,
            textColor=COLOR_ACCENT, alignment=TA_LEFT),
        "toc_qty": s("toc_qty",
            fontName="Helvetica", fontSize=9,
            textColor=HexColor("#888888"), alignment=TA_RIGHT),
        "toc_arrow": s("toc_arrow",
            fontName="Helvetica-Bold", fontSize=14,
            textColor=COLOR_PRIMARY, alignment=TA_CENTER),
        "cat_header": s("cat_header",
            fontName="Helvetica-Bold", fontSize=14,
            textColor=COLOR_LIGHT_TEXT, alignment=TA_LEFT),
        "cat_header_right": s("cat_header_right",
            fontName="Helvetica", fontSize=9,
            textColor=HexColor("#AABBDD"), alignment=TA_RIGHT),
        "table_header": s("table_header",
            fontName="Helvetica-Bold", fontSize=9,
            textColor=COLOR_LIGHT_TEXT, alignment=TA_LEFT),
        "table_header_right": s("table_header_right",
            fontName="Helvetica-Bold", fontSize=9,
            textColor=COLOR_LIGHT_TEXT, alignment=TA_RIGHT),
        "product_name": s("product_name",
            fontName="Helvetica", fontSize=8,
            textColor=COLOR_DARK_TEXT, alignment=TA_LEFT),
        "product_price": s("product_price",
            fontName="Helvetica-Bold", fontSize=8,
            textColor=COLOR_PRICE, alignment=TA_RIGHT),
        "body": s("body",
            fontName="Helvetica", fontSize=9,
            textColor=COLOR_DARK_TEXT),
    }
