"""
Motor de procesamiento y adaptación de exámenes PDF (Ilerna).
Extrae la estructura completa del examen (Portada, Páginas en blanco, Instrucciones,
Preguntas con imágenes/código y opciones, Hojas borrador) y genera:
1. PDF adaptado (mínimo 20pt fuera de cabecera/pie, Arial en preguntas/respuestas,
   interlineado 1.5, sin justificar, centrado conservado, enunciados y letras de
   opción en negrita, sangría, sin viudas/huérfanas, corrección de '::' -> ':',
   cabecera y pie originales con paginación actualizada).
2. Word (.docx) adaptado con exactamente el mismo formato editable.
3. Word (.docx) original sin editar (exportación directa de la estructura original).
"""

import io
import os
import re
import pymupdf

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    BaseDocTemplate,
    PageTemplate,
    Frame,
    Paragraph,
    Spacer,
    Image as RLImage,
    KeepTogether,
    PageBreak,
    NextPageTemplate,
    Flowable,
)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER

import docx
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


# ---------------------------------------------------------------------------
# Registro de fuentes TTF (Arial y Times New Roman) para ReportLab
# ---------------------------------------------------------------------------
FONT_FAMILY_SANS = "Helvetica"
FONT_FAMILY_SANS_BOLD = "Helvetica-Bold"
FONT_FAMILY_SERIF_BOLD = "Times-Bold"

def _register_fonts():
    global FONT_FAMILY_SANS, FONT_FAMILY_SANS_BOLD, FONT_FAMILY_SERIF_BOLD
    win_fonts = r"C:\Windows\Fonts"
    arial_reg = os.path.join(win_fonts, "arial.ttf")
    arial_bold = os.path.join(win_fonts, "arialbd.ttf")
    times_bold = os.path.join(win_fonts, "timesbd.ttf")

    try:
        if os.path.exists(arial_reg) and os.path.exists(arial_bold):
            pdfmetrics.registerFont(TTFont("Arial", arial_reg))
            pdfmetrics.registerFont(TTFont("Arial-Bold", arial_bold))
            pdfmetrics.registerFontFamily("Arial", normal="Arial", bold="Arial-Bold")
            FONT_FAMILY_SANS = "Arial"
            FONT_FAMILY_SANS_BOLD = "Arial-Bold"
        if os.path.exists(times_bold):
            pdfmetrics.registerFont(TTFont("TimesNewRoman-Bold", times_bold))
            FONT_FAMILY_SERIF_BOLD = "TimesNewRoman-Bold"
    except Exception:
        pass

_register_fonts()


# ---------------------------------------------------------------------------
# 1. EXTRACCIÓN Y PARSEO DEL PDF ORIGINAL
# ---------------------------------------------------------------------------

def _clean_double_colon(text: str) -> str:
    """Si algún enunciado termina por error en doble dos puntos ('::' o ': :'), lo deja con uno solo."""
    t = text.strip()
    t = re.sub(r'(?::\s*){2,}$', ':', t)
    return t


def _smart_join(prev: str, nxt: str) -> str:
    if not prev:
        return nxt
    if not nxt:
        return prev
    if prev.endswith((" ", "\n")) or nxt.startswith(" "):
        return prev + nxt
    if nxt.startswith(".") and not prev.endswith("."):
        return prev + nxt
    if nxt[0] in (",", ";", ")", "]", "}"):
        return prev + nxt
    return prev + " " + nxt


def _extract_page_lines_and_images(page):
    """Extrae líneas de texto (uniendo fragmentos de una misma línea justificada) e imágenes del cuerpo."""
    d = page.get_text("dict")
    raw_text_lines = []
    images = []

    for b in d["blocks"]:
        bbox = b["bbox"]
        # Ignorar cabecera (y < 75) y pie de página (y > 760)
        if bbox[1] < 75 or bbox[1] > 760:
            continue
        if b["type"] == 0:
            for l in b["lines"]:
                lt = "".join(s["text"] for s in l["spans"]).strip()
                if lt:
                    s0 = l["spans"][0]
                    raw_text_lines.append({
                        "y": l["bbox"][1],
                        "x": l["bbox"][0],
                        "x1": l["bbox"][2],
                        "bbox": list(l["bbox"]),
                        "size": s0["size"],
                        "font": s0["font"],
                        "color": s0["color"],
                        "text": lt,
                    })
        elif b["type"] == 1:
            images.append({
                "type": "image",
                "y": bbox[1],
                "x": bbox[0],
                "bbox": list(bbox),
                "width": b["width"],
                "height": b["height"],
                "disp_w": bbox[2] - bbox[0],
                "disp_h": bbox[3] - bbox[1],
                "ext": b.get("ext", "png"),
                "image_bytes": b["image"],
            })

    # Unir fragmentos de texto que están en la misma coordenada Y (p.ej. líneas justificadas partidas por TCPDF)
    raw_text_lines.sort(key=lambda e: (round(e["y"] / 3.0), e["x"]))
    merged_lines = []
    for rl in raw_text_lines:
        if merged_lines and abs(rl["y"] - merged_lines[-1]["y"]) <= 3.0:
            merged_lines[-1]["text"] += " " + rl["text"]
            merged_lines[-1]["x1"] = max(merged_lines[-1]["x1"], rl["x1"])
            merged_lines[-1]["bbox"][2] = merged_lines[-1]["x1"]
        else:
            merged_lines.append({
                "type": "text",
                "y": rl["y"],
                "x": rl["x"],
                "x1": rl["x1"],
                "bbox": rl["bbox"],
                "size": rl["size"],
                "font": rl["font"],
                "color": rl["color"],
                "text": rl["text"],
            })

    elements = merged_lines + images
    elements.sort(key=lambda e: (round(e["y"], 1), round(e["x"], 1)))
    return elements


def parse_exam_pdf(pdf_bytes_or_path):
    """
    Analiza el PDF de examen y devuelve un diccionario estructurado con:
    - header_lines: lista de las 3 líneas de cabecera (Ciclo, Título, Asignatura)
    - cover: datos de la portada (página 1)
    - pre_pages: lista de páginas previas a las preguntas (en blanco, instrucciones...)
    - questions: lista de preguntas [{num, enunciado, images, options: [{letter, text}]}]
    - post_pages: lista de páginas posteriores a las preguntas (hojas borrador, en blanco...)
    """
    if isinstance(pdf_bytes_or_path, (bytes, bytearray)):
        doc = pymupdf.open(stream=pdf_bytes_or_path, filetype="pdf")
    else:
        doc = pymupdf.open(pdf_bytes_or_path)

    # 1. Extraer líneas de cabecera de la primera página que tenga cabecera (normalmente pág 2)
    header_lines = []
    for pno in range(1, len(doc)):
        d = doc[pno].get_text("dict")
        h_temp = []
        for b in d["blocks"]:
            if b["type"] == 0 and b["bbox"][1] < 75:
                for l in b["lines"]:
                    lt = "".join(s["text"] for s in l["spans"]).strip()
                    if lt and not any(lt == x["text"] for x in h_temp):
                        h_temp.append({
                            "x": l["bbox"][0],
                            "y": l["bbox"][1],
                            "text": lt,
                            "size": l["spans"][0]["size"],
                        })
        if h_temp:
            h_temp.sort(key=lambda x: x["y"])
            header_lines = h_temp
            break

    # 2. Extraer datos de la portada (Página 1)
    p0_dict = doc[0].get_text("dict")
    cover_spans = []
    for b in p0_dict["blocks"]:
        if b["type"] == 0:
            for l in b["lines"]:
                lt = "".join(s["text"] for s in l["spans"]).strip()
                if lt and lt != "\xa0":
                    s0 = l["spans"][0]
                    cover_spans.append({
                        "x": l["bbox"][0],
                        "y": l["bbox"][1],
                        "size": s0["size"],
                        "font": s0["font"],
                        "color": s0["color"],
                        "text": lt,
                    })
    cover_spans.sort(key=lambda s: s["y"])

    cover_data = {
        "cfgs": "CFGS",
        "title_lines": [],
        "code": "",
        "subject": "",
        "student_header": "DATOS DEL ALUMNO",
        "fields": ["Nombre:", "Apellidos:", "DNI:"],
    }
    for sp in cover_spans:
        t = sp["text"]
        if sp["y"] < 60 and "CFGS" in t:
            cover_data["cfgs"] = t
        elif 55 <= sp["y"] < 140 and sp["size"] >= 24:
            cover_data["title_lines"].append(t)
        elif 140 <= sp["y"] < 185:
            cover_data["code"] = t
        elif 185 <= sp["y"] < 250:
            cover_data["subject"] = t
        elif "DATOS DEL ALUMNO" in t.upper():
            cover_data["student_header"] = t

    # 3. Clasificar el resto de páginas (2..N)
    pre_pages = []
    post_pages = []
    question_elements = []
    in_questions = False
    questions_finished = False

    q_start_re = re.compile(r'^(\d+)\s*[-–.]\s*(.+)$')

    for pno in range(1, len(doc)):
        page = doc[pno]
        elems = _extract_page_lines_and_images(page)

        if not elems:
            # Página intencionalmente en blanco (solo tiene cabecera y pie)
            page_info = {"type": "blank"}
            if not in_questions:
                pre_pages.append(page_info)
            else:
                questions_finished = True
                post_pages.append(page_info)
            continue

        texts = [e["text"] for e in elems if e["type"] == "text"]
        joined_text = "\n".join(texts)

        if "Instrucciones Examen" in joined_text or ("Instrucciones" in joined_text and not in_questions):
            # Parsear página de instrucciones
            instr_data = _parse_instructions_page(elems)
            pre_pages.append({"type": "instructions", "data": instr_data})
            continue

        if len(texts) == 1 and "HOJA BORRADOR" in texts[0].upper():
            questions_finished = True
            post_pages.append({"type": "draft", "title": texts[0]})
            continue

        # Comprobar si tiene preguntas o es continuación de preguntas
        has_q = any(e["type"] == "text" and q_start_re.match(e["text"]) and e["x"] < 75 for e in elems)
        if has_q or (in_questions and not questions_finished):
            in_questions = True
            question_elements.extend(elems)
        else:
            if not in_questions:
                pre_pages.append({"type": "custom", "elements": elems})
            else:
                post_pages.append({"type": "custom", "elements": elems})

    # 4. Agrupar question_elements en preguntas individuales
    questions = _group_into_questions(question_elements)

    return {
        "header_lines": header_lines,
        "cover": cover_data,
        "pre_pages": pre_pages,
        "questions": questions,
        "post_pages": post_pages,
        "orig_page_count": len(doc),
    }


def _parse_instructions_page(elems):
    """Agrupa las líneas de la página de instrucciones en: título, viñetas (bullets) y líneas centradas finales."""
    title = "Instrucciones Examen:"
    bullets = []
    closing_lines = []

    text_elems = [e for e in elems if e["type"] == "text"]
    if not text_elems:
        return {"title": title, "bullets": bullets, "closing": closing_lines}

    # Las posiciones Y de los puntos de viñeta suelen tener un salto de ~38pt entre párrafos,
    # mientras que las líneas del mismo párrafo están a ~18.2pt de distancia en Y.
    prev_y = None
    for e in text_elems:
        t = e["text"]
        if "Instrucciones Examen" in t:
            title = t
            continue
        # Detectar si está centrado en la página (A4 ancho 595.28 -> centro ~297.6)
        center_x = (e["x"] + e["x1"]) / 2.0
        is_centered = e["x"] > 120 and abs(center_x - 297.6) < 25.0

        if is_centered:
            closing_lines.append(t)
            prev_y = e["y"]
            continue

        # Es parte de una viñeta (x ~ 75.9)
        if prev_y is None or (e["y"] - prev_y) > 25.0 or not bullets:
            bullets.append(t)
        else:
            bullets[-1] += " " + t
        prev_y = e["y"]

    return {
        "title": title,
        "bullets": bullets,
        "closing": closing_lines,
    }


def _group_into_questions(elements):
    """Agrupa los elementos del cuerpo de las páginas de preguntas en objetos de pregunta estructurados."""
    questions = []
    current_q = None
    state = None  # 'enunciado' o 'option'

    q_start_re = re.compile(r'^(\d+)\s*[-–.]\s*(.+)$')
    opt_start_re = re.compile(r'^([a-dA-D])\.\s*(.*)$')

    for el in elements:
        if el["type"] == "text":
            txt = el["text"]
            m_q = q_start_re.match(txt)
            m_opt = opt_start_re.match(txt)
            if m_q and el["x"] < 75:
                if current_q:
                    questions.append(current_q)
                current_q = {
                    "num": int(m_q.group(1)),
                    "enunciado": txt,
                    "images": [],
                    "options": [],
                }
                state = "enunciado"
            elif m_opt and el["x"] >= 80 and current_q is not None:
                current_q["options"].append({
                    "letter": m_opt.group(1).lower() + ".",
                    "text": m_opt.group(2).strip(),
                })
                state = "option"
            else:
                if current_q is not None:
                    if state == "enunciado":
                        current_q["enunciado"] = _smart_join(current_q["enunciado"], txt)
                    elif state == "option" and current_q["options"]:
                        current_q["options"][-1]["text"] = _smart_join(current_q["options"][-1]["text"], txt)
        elif el["type"] == "image":
            if current_q is not None:
                current_q["images"].append(el)

    if current_q:
        questions.append(current_q)

    for q in questions:
        q["enunciado_orig"] = q["enunciado"].strip()
        q["enunciado"] = _clean_double_colon(q["enunciado"])

    return questions


# ---------------------------------------------------------------------------
# 2. GENERACIÓN DEL PDF ADAPTADO (20pt+, Arial, 1.5 interlineado, KeepTogether)
# ---------------------------------------------------------------------------

class CoverPageFlowable(Flowable):
    """Flowable marcador para activar el dibujo de la portada en el canvas de la página 1."""
    def __init__(self):
        super().__init__()
        self.width = 1
        self.height = 1

    def draw(self):
        pass


class BlankPagePlaceholder(Flowable):
    """Flowable invisible para materializar una página intencionalmente en blanco."""
    def __init__(self):
        super().__init__()
        self.width = 1
        self.height = 1

    def draw(self):
        pass


class NumberedExamCanvas:
    """
    Mixin/factory de canvas para ReportLab que dibuja en una segunda pasada:
    - La cabecera original (8pt Arial) en todas las páginas salvo la portada (página 1)
    - El pie de página original ('X / TOTAL' en 9pt Arial gris, en x=522, y_top=772.2) en todas las páginas salvo la portada.
    """
    pass


def _escape_xml(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def generate_adapted_pdf(parsed_data, font_size: int = 20) -> bytes:
    """
    Genera el PDF adaptado siguiendo todas las reglas:
    - Texto fuera de cabecera/pie >= 20pt (font_size=20 por defecto)
    - Arial en preguntas y respuestas
    - Interlineado 1.5 (leading = font_size * 1.5 = 30pt)
    - Alineado a la izquierda (sin justificar), manteniendo centrado lo que estaba centrado
    - Enunciados en negrita
    - Opciones con sangría, letra (a., b., c., d.) en negrita y texto en normal
    - Espacio amplio entre última opción y siguiente enunciado
    - Pregunta + imagen + opciones en la misma página (KeepTogether)
    - Doble dos puntos corregido a uno solo
    - Estructura original conservada (portada, páginas en blanco, instrucciones, preguntas, hojas borrador)
    - Cabecera y pie originales con tamaño pequeño y localización/numeración actualizada (X / N).
    """
    from reportlab.pdfgen import canvas as rl_canvas

    header_lines = parsed_data["header_lines"]

    class ExamPageCanvas(rl_canvas.Canvas):
        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            self._saved_page_states = []

        def showPage(self):
            self._saved_page_states.append(dict(self.__dict__))
            self._startPage()

        def save(self):
            total_pages = len(self._saved_page_states)
            for state in self._saved_page_states:
                self.__dict__.update(state)
                self._draw_header_footer(total_pages)
                super().showPage()
            super().save()

        def _draw_header_footer(self, total_pages):
            pno = self._pageNumber
            page_h = A4[1]
            if pno == 1:
                # Dibujar portada en coordenadas absolutas de página 1
                cov = parsed_data["cover"]
                self.saveState()

                def pdf_y(top_y, fsize):
                    return page_h - top_y - fsize * 0.82

                # 1. CFGS (20pt Arial)
                self.setFillColor(colors.black)
                self.setFont(FONT_FAMILY_SANS, max(20, font_size))
                self.drawString(28.35, pdf_y(34.5, max(20, font_size)), cov["cfgs"])

                # 2. Título del ciclo (30pt Times Bold como en el original)
                self.setFont(FONT_FAMILY_SERIF_BOLD, 30)
                y_title = 60.9
                for line in cov["title_lines"]:
                    self.drawString(28.35, pdf_y(y_title, 30), line)
                    y_title += 35.6

                # 3. Código (2627 S1) -> mínimo 20pt
                self.setFont(FONT_FAMILY_SANS, max(20, font_size))
                self.drawString(28.35, pdf_y(148.7, max(20, font_size)), cov["code"])

                # 4. Asignatura -> mínimo 20pt
                self.setFont(FONT_FAMILY_SANS, max(20, font_size))
                self.drawString(28.35, pdf_y(203.7, max(20, font_size)), cov["subject"])

                # Línea divisoria gris superior
                self.setStrokeColor(colors.Color(0.392, 0.388, 0.388))
                self.setLineWidth(0.6)
                self.line(28.35, page_h - 250.7, 566.93, page_h - 250.7)

                # 5. DATOS DEL ALUMNO -> mínimo 20pt
                self.setFillColor(colors.Color(0.392, 0.388, 0.388))
                self.setFont(FONT_FAMILY_SANS, max(20, font_size))
                self.drawString(28.35, pdf_y(415.0, max(20, font_size)), cov["student_header"])

                # 6. Campos Nombre:, Apellidos:, DNI: -> mínimo 20pt
                self.setFillColor(colors.black)
                self.setFont(FONT_FAMILY_SANS, max(20, font_size))
                field_y_positions = [
                    ("Nombre:", 480.0, 527.8),
                    ("Apellidos:", 545.0, 592.8),
                    ("DNI:", 610.0, 657.8),
                ]
                self.setStrokeColor(colors.Color(0.392, 0.388, 0.388))
                self.setLineWidth(0.5)
                for label, ty, line_y in field_y_positions:
                    self.drawString(28.35, pdf_y(ty, max(20, font_size)), label)
                    self.line(28.35, page_h - line_y, 320.0, page_h - line_y)

                # Línea negra gruesa inferior
                self.setStrokeColor(colors.black)
                self.setLineWidth(1.2)
                self.line(28.35, page_h - 784.7, 566.93, page_h - 784.7)

                self.restoreState()
                return

            self.saveState()
            # Cabecera pequeña original (8pt Arial, color negro)
            self.setFont(FONT_FAMILY_SANS, 8)
            self.setFillColor(colors.black)
            for hl in header_lines:
                by = page_h - (hl["y"] + 7.2)
                self.drawString(hl["x"], by, hl["text"])

            # Pie de página con localización original (x=522.0, top_y=772.2, 9pt Arial, color #4D4D4D)
            self.setFont(FONT_FAMILY_SANS, 9)
            self.setFillColor(colors.Color(0.302, 0.302, 0.302))
            footer_y = page_h - (772.2 + 8.0)
            self.drawString(522.0, footer_y, f"{pno} / {total_pages}")
            self.restoreState()

    buf = io.BytesIO()

    # Márgenes del cuerpo:
    # En el original: x_left = 56.7pt (en preguntas) o 28.35pt, top = 85pt, bottom = 80pt (para no pisar el pie en y=772)
    doc = BaseDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=56.7,
        rightMargin=36.0,
        topMargin=85.0,
        bottomMargin=78.0,
    )

    frame_cover = Frame(
        0, 0, A4[0], A4[1],
        leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
        id="cover_frame"
    )
    frame_body = Frame(
        56.7, 78.0, A4[0] - 56.7 - 36.0, A4[1] - 85.0 - 78.0,
        leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
        id="body_frame"
    )

    doc.addPageTemplates([
        PageTemplate(id="Cover", frames=[frame_cover]),
        PageTemplate(id="Body", frames=[frame_body]),
    ])

    leading = round(font_size * 1.5, 2)  # Interlineado 1.5 -> 30pt para 20pt

    style_instr_title = ParagraphStyle(
        "InstrTitle",
        fontName=FONT_FAMILY_SANS_BOLD,
        fontSize=max(22, font_size + 2),
        leading=round(max(22, font_size + 2) * 1.5, 2),
        alignment=TA_CENTER,
        spaceAfter=20,
    )
    style_instr_bullet = ParagraphStyle(
        "InstrBullet",
        fontName=FONT_FAMILY_SANS,
        fontSize=font_size,
        leading=leading,
        alignment=TA_LEFT,
        leftIndent=24,
        firstLineIndent=-16,
        spaceAfter=14,
    )
    style_instr_closing = ParagraphStyle(
        "InstrClosing",
        fontName=FONT_FAMILY_SANS,
        fontSize=font_size,
        leading=leading,
        alignment=TA_CENTER,
        spaceBefore=14,
        spaceAfter=10,
    )

    style_enunciado = ParagraphStyle(
        "Enunciado",
        fontName=FONT_FAMILY_SANS_BOLD,
        fontSize=font_size,
        leading=leading,
        alignment=TA_LEFT,
        spaceAfter=10,
        keepWithNext=True,
    )
    style_option = ParagraphStyle(
        "Option",
        fontName=FONT_FAMILY_SANS,
        fontSize=font_size,
        leading=leading,
        alignment=TA_LEFT,
        leftIndent=35.0,       # Sangría de las opciones
        firstLineIndent=-22.0, # Sangría francesa para que el texto envuelto alinee limpio
        spaceAfter=6,
    )
    style_draft = ParagraphStyle(
        "DraftTitle",
        fontName=FONT_FAMILY_SANS,
        fontSize=font_size,
        leading=leading,
        alignment=TA_LEFT,
        spaceBefore=10,
    )

    story = []

    # 1. Portada
    story.append(CoverPageFlowable())
    story.append(NextPageTemplate("Body"))
    story.append(PageBreak())

    # 2. Páginas previas (en blanco, instrucciones...)
    for pp in parsed_data["pre_pages"]:
        if pp["type"] == "blank":
            story.append(BlankPagePlaceholder())
            story.append(PageBreak())
        elif pp["type"] == "instructions":
            idata = pp["data"]
            story.append(Paragraph(f"<u>{_escape_xml(idata['title'])}</u>", style_instr_title))
            for btxt in idata["bullets"]:
                story.append(Paragraph(f"&bull; {_escape_xml(btxt)}", style_instr_bullet))
            if idata["closing"]:
                story.append(Spacer(1, 12))
                for ctxt in idata["closing"]:
                    story.append(Paragraph(_escape_xml(ctxt), style_instr_closing))
            story.append(PageBreak())

    # 3. Preguntas y opciones
    max_frame_w = A4[0] - 56.7 - 36.0  # ~502.5 pt
    max_frame_h = A4[1] - 85.0 - 78.0  # ~678.8 pt

    for idx, q in enumerate(parsed_data["questions"]):
        q_flowables = []

        # Enunciado en negrita
        q_flowables.append(Paragraph(_escape_xml(q["enunciado"]), style_enunciado))

        # Imágenes / bloques de código (centrados como en el original)
        for img in q["images"]:
            img_stream = io.BytesIO(img["image_bytes"])
            # Escalar imagen ligeramente para buena legibilidad sin exceder el ancho ni romper KeepTogether
            disp_w = min(img["disp_w"] * 1.15, max_frame_w - 10)
            scale = disp_w / img["disp_w"] if img["disp_w"] > 0 else 1.0
            disp_h = img["disp_h"] * scale
            # Evitar que una imagen gigante supere el 45% de la altura útil de la página
            if disp_h > max_frame_h * 0.45:
                scale2 = (max_frame_h * 0.45) / disp_h
                disp_h *= scale2
                disp_w *= scale2

            rl_img = RLImage(img_stream, width=disp_w, height=disp_h)
            rl_img.hAlign = "CENTER"
            q_flowables.append(Spacer(1, 6))
            q_flowables.append(rl_img)
            q_flowables.append(Spacer(1, 10))

        # Opciones con letra en negrita (a., b., c., d.) y respuesta en normal
        for opt in q["options"]:
            letter_xml = f"<b>{_escape_xml(opt['letter'])}</b>"
            text_xml = _escape_xml(opt["text"])
            q_flowables.append(Paragraph(f"{letter_xml} {text_xml}", style_option))

        # Espacio amplio entre la última opción de una pregunta y el enunciado de la siguiente (30pt)
        q_flowables.append(Spacer(1, 30))

        # KeepTogether garantiza que el enunciado, imagen y todas sus opciones queden en la misma página
        story.append(KeepTogether(q_flowables))

    # 4. Páginas posteriores (Hojas borrador, páginas en blanco finales...)
    if parsed_data["post_pages"]:
        story.append(PageBreak())
        for i, postp in enumerate(parsed_data["post_pages"]):
            if postp["type"] == "draft":
                story.append(Paragraph(_escape_xml(postp["title"]), style_draft))
            elif postp["type"] == "blank":
                story.append(BlankPagePlaceholder())
            if i < len(parsed_data["post_pages"]) - 1:
                story.append(PageBreak())

    doc.build(story, canvasmaker=ExamPageCanvas)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# 3. GENERACIÓN DE WORD (.DOCX) ADAPTADO Y WORD ORIGINAL SIN EDITAR
# ---------------------------------------------------------------------------

def _add_page_number_fields(run):
    """Añade el campo dinámico 'PAGE / NUMPAGES' en un pie de página de Word."""
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText1 = OxmlElement('w:instrText')
    instrText1.set(qn('xml:space'), 'preserve')
    instrText1.text = "PAGE"
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'separate')
    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'end')

    r = run._r
    r.append(fldChar1)
    r.append(instrText1)
    r.append(fldChar2)
    r.append(fldChar3)


def _add_numpages_field(run):
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText1 = OxmlElement('w:instrText')
    instrText1.set(qn('xml:space'), 'preserve')
    instrText1.text = "NUMPAGES"
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'separate')
    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'end')

    r = run._r
    r.append(fldChar1)
    r.append(instrText1)
    r.append(fldChar2)
    r.append(fldChar3)


def _configure_docx_header_footer(doc, header_lines):
    """Configura la cabecera (8pt Arial) y el pie de página (9pt Arial con X / Y) en Word, ocultos en la portada."""
    section = doc.sections[0]
    section.page_width = Pt(595.28)
    section.page_height = Pt(841.89)
    section.top_margin = Pt(80)
    section.bottom_margin = Pt(72)
    section.left_margin = Pt(56.7)
    section.right_margin = Pt(36.0)
    section.header_distance = Pt(28)
    section.footer_distance = Pt(36)
    section.different_first_page_header_footer = True

    # Cabecera páginas 2..N
    header = section.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    hp.paragraph_format.space_after = Pt(0)
    hp.paragraph_format.line_spacing = 1.15
    for idx, hl in enumerate(header_lines):
        if idx > 0:
            hp.add_run("\n")
        r = hp.add_run(hl["text"])
        r.font.name = "Arial"
        r.font.size = Pt(8)
        r.font.color.rgb = RGBColor(0, 0, 0)

    # Pie de página páginas 2..N
    footer = section.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = fp.add_run()
    r1.font.name = "Arial"
    r1.font.size = Pt(9)
    r1.font.color.rgb = RGBColor(0x4D, 0x4D, 0x4D)
    _add_page_number_fields(r1)

    r_sep = fp.add_run(" / ")
    r_sep.font.name = "Arial"
    r_sep.font.size = Pt(9)
    r_sep.font.color.rgb = RGBColor(0x4D, 0x4D, 0x4D)

    r2 = fp.add_run()
    r2.font.name = "Arial"
    r2.font.size = Pt(9)
    r2.font.color.rgb = RGBColor(0x4D, 0x4D, 0x4D)
    _add_numpages_field(r2)


def generate_adapted_docx(parsed_data, font_size: int = 20) -> bytes:
    """
    Genera el documento Word (.docx) adaptado con:
    - Mínimo 20pt en todo el texto fuera de cabecera y pie
    - Arial en preguntas y respuestas
    - Interlineado 1.5
    - Alineación izquierda (y centrado donde el original está centrado)
    - Enunciados en negrita, opciones sangradas con letra en negrita y respuesta normal
    - Control de saltos de página (keep_with_next / keep_together) para que ninguna pregunta se parta
    - Estructura completa (portada, páginas en blanco, instrucciones, preguntas, hojas borrador).
    """
    doc = docx.Document()
    _configure_docx_header_footer(doc, parsed_data["header_lines"])

    # 1. Portada
    cov = parsed_data["cover"]
    p_cfgs = doc.add_paragraph()
    p_cfgs.paragraph_format.space_after = Pt(6)
    r = p_cfgs.add_run(cov["cfgs"])
    r.font.name = "Arial"
    r.font.size = Pt(max(20, font_size))

    for tline in cov["title_lines"]:
        p_t = doc.add_paragraph()
        p_t.paragraph_format.space_after = Pt(4)
        rt = p_t.add_run(tline)
        rt.font.name = "Times New Roman"
        rt.font.bold = True
        rt.font.size = Pt(30)

    p_code = doc.add_paragraph()
    p_code.paragraph_format.space_before = Pt(12)
    p_code.paragraph_format.space_after = Pt(18)
    rc = p_code.add_run(cov["code"])
    rc.font.name = "Arial"
    rc.font.size = Pt(max(20, font_size))

    p_subj = doc.add_paragraph()
    p_subj.paragraph_format.space_after = Pt(36)
    rs = p_subj.add_run(cov["subject"])
    rs.font.name = "Arial"
    rs.font.size = Pt(max(20, font_size))

    p_stu = doc.add_paragraph()
    p_stu.paragraph_format.space_before = Pt(48)
    p_stu.paragraph_format.space_after = Pt(24)
    rst = p_stu.add_run(cov["student_header"])
    rst.font.name = "Arial"
    rst.font.size = Pt(max(20, font_size))
    rst.font.color.rgb = RGBColor(0x64, 0x63, 0x63)

    for field in ["Nombre:", "Apellidos:", "DNI:"]:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_after = Pt(24)
        rf = pf.add_run(f"{field} ____________________________")
        rf.font.name = "Arial"
        rf.font.size = Pt(max(20, font_size))

    doc.add_page_break()

    # 2. Páginas previas (en blanco, instrucciones...)
    for pp in parsed_data["pre_pages"]:
        if pp["type"] == "blank":
            doc.add_paragraph()
            doc.add_page_break()
        elif pp["type"] == "instructions":
            idata = pp["data"]
            pt = doc.add_paragraph()
            pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pt.paragraph_format.space_after = Pt(18)
            pt.paragraph_format.line_spacing = 1.5
            rt = pt.add_run(idata["title"])
            rt.font.name = "Arial"
            rt.font.size = Pt(max(22, font_size + 2))
            rt.font.bold = True
            rt.font.underline = True

            for btxt in idata["bullets"]:
                pb = doc.add_paragraph()
                pb.alignment = WD_ALIGN_PARAGRAPH.LEFT
                pb.paragraph_format.left_indent = Pt(24)
                pb.paragraph_format.first_line_indent = Pt(-14)
                pb.paragraph_format.line_spacing = 1.5
                pb.paragraph_format.space_after = Pt(12)
                rb = pb.add_run(f"• {btxt}")
                rb.font.name = "Arial"
                rb.font.size = Pt(font_size)

            for ctxt in idata["closing"]:
                pc = doc.add_paragraph()
                pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pc.paragraph_format.line_spacing = 1.5
                pc.paragraph_format.space_before = Pt(12)
                rc = pc.add_run(ctxt)
                rc.font.name = "Arial"
                rc.font.size = Pt(font_size)

            doc.add_page_break()

    # 3. Preguntas y opciones
    for q in parsed_data["questions"]:
        # Enunciado en negrita
        pe = doc.add_paragraph()
        pe.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pe.paragraph_format.line_spacing = 1.5
        pe.paragraph_format.space_after = Pt(8)
        pe.paragraph_format.keep_with_next = True
        pe.paragraph_format.keep_together = True
        re_run = pe.add_run(q["enunciado"])
        re_run.font.name = "Arial"
        re_run.font.size = Pt(font_size)
        re_run.font.bold = True

        # Imágenes centradas
        for img in q["images"]:
            pimg = doc.add_paragraph()
            pimg.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pimg.paragraph_format.space_before = Pt(6)
            pimg.paragraph_format.space_after = Pt(8)
            pimg.paragraph_format.keep_with_next = True
            pimg.paragraph_format.keep_together = True
            rimg = pimg.add_run()
            disp_w_pt = min(img["disp_w"] * 1.1, 460.0)
            rimg.add_picture(io.BytesIO(img["image_bytes"]), width=Pt(disp_w_pt))

        # Opciones
        num_opts = len(q["options"])
        for o_idx, opt in enumerate(q["options"]):
            is_last_opt = (o_idx == num_opts - 1)
            po = doc.add_paragraph()
            po.alignment = WD_ALIGN_PARAGRAPH.LEFT
            po.paragraph_format.left_indent = Pt(35)
            po.paragraph_format.first_line_indent = Pt(-20)
            po.paragraph_format.line_spacing = 1.5
            po.paragraph_format.keep_together = True
            # Mantener todas las opciones unidas entre sí; la última deja 30pt de separación con la siguiente pregunta
            if not is_last_opt:
                po.paragraph_format.keep_with_next = True
                po.paragraph_format.space_after = Pt(4)
            else:
                po.paragraph_format.keep_with_next = False
                po.paragraph_format.space_after = Pt(30)

            r_let = po.add_run(opt["letter"] + " ")
            r_let.font.name = "Arial"
            r_let.font.size = Pt(font_size)
            r_let.font.bold = True

            r_txt = po.add_run(opt["text"])
            r_txt.font.name = "Arial"
            r_txt.font.size = Pt(font_size)
            r_txt.font.bold = False

    # 4. Páginas posteriores (Hojas borrador...)
    for postp in parsed_data["post_pages"]:
        doc.add_page_break()
        if postp["type"] == "draft":
            pd = doc.add_paragraph()
            pd.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pd.paragraph_format.line_spacing = 1.5
            rd = pd.add_run(postp["title"])
            rd.font.name = "Arial"
            rd.font.size = Pt(font_size)
        elif postp["type"] == "blank":
            doc.add_paragraph()

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def generate_unmodified_docx(parsed_data) -> bytes:
    """
    Exporta el PDF cargado a Word (.docx) SIN EDITAR (conservando tamaños de fuente originales:
    9pt en preguntas/opciones, 12pt/14pt en instrucciones, enunciados sin cambios ni corrección de '::').
    """
    doc = docx.Document()
    _configure_docx_header_footer(doc, parsed_data["header_lines"])

    # 1. Portada original
    cov = parsed_data["cover"]
    p_cfgs = doc.add_paragraph()
    r = p_cfgs.add_run(cov["cfgs"])
    r.font.name = "Arial"
    r.font.size = Pt(20)

    for tline in cov["title_lines"]:
        p_t = doc.add_paragraph()
        rt = p_t.add_run(tline)
        rt.font.name = "Times New Roman"
        rt.font.bold = True
        rt.font.size = Pt(30)

    p_code = doc.add_paragraph()
    rc = p_code.add_run(cov["code"])
    rc.font.name = "Arial"
    rc.font.size = Pt(12)

    p_subj = doc.add_paragraph()
    rs = p_subj.add_run(cov["subject"])
    rs.font.name = "Arial"
    rs.font.size = Pt(18)

    p_stu = doc.add_paragraph()
    p_stu.paragraph_format.space_before = Pt(72)
    rst = p_stu.add_run(cov["student_header"])
    rst.font.name = "Arial"
    rst.font.size = Pt(16)
    rst.font.color.rgb = RGBColor(0x64, 0x63, 0x63)

    for field in ["Nombre:", "Apellidos:", "DNI:"]:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(18)
        rf = pf.add_run(f"{field} ________________________________________")
        rf.font.name = "Arial"
        rf.font.size = Pt(12)

    doc.add_page_break()

    # 2. Páginas previas
    for pp in parsed_data["pre_pages"]:
        if pp["type"] == "blank":
            doc.add_paragraph()
            doc.add_page_break()
        elif pp["type"] == "instructions":
            idata = pp["data"]
            pt = doc.add_paragraph()
            pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rt = pt.add_run(idata["title"])
            rt.font.name = "Arial"
            rt.font.size = Pt(14)
            rt.font.underline = True

            for btxt in idata["bullets"]:
                pb = doc.add_paragraph()
                pb.paragraph_format.left_indent = Pt(20)
                rb = pb.add_run(f"• {btxt}")
                rb.font.name = "Arial"
                rb.font.size = Pt(12)

            for ctxt in idata["closing"]:
                pc = doc.add_paragraph()
                pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
                rc = pc.add_run(ctxt)
                rc.font.name = "Arial"
                rc.font.size = Pt(12)

            doc.add_page_break()

    # 3. Preguntas con formato original (9pt Arial, sin negrita forzada, texto intacto con '::')
    for q in parsed_data["questions"]:
        pe = doc.add_paragraph()
        pe.paragraph_format.space_after = Pt(4)
        re_run = pe.add_run(q.get("enunciado_orig", q["enunciado"]))
        re_run.font.name = "Arial"
        re_run.font.size = Pt(9)

        for img in q["images"]:
            pimg = doc.add_paragraph()
            pimg.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rimg = pimg.add_run()
            rimg.add_picture(io.BytesIO(img["image_bytes"]), width=Pt(img["disp_w"]))

        for opt in q["options"]:
            po = doc.add_paragraph()
            po.paragraph_format.left_indent = Pt(25)
            po.paragraph_format.space_after = Pt(2)
            ro = po.add_run(f"{opt['letter']} {opt['text']}")
            ro.font.name = "Arial"
            ro.font.size = Pt(9)

    # 4. Hojas borrador originales (12pt Arial)
    for postp in parsed_data["post_pages"]:
        doc.add_page_break()
        if postp["type"] == "draft":
            pd = doc.add_paragraph()
            rd = pd.add_run(postp["title"])
            rd.font.name = "Arial"
            rd.font.size = Pt(12)
        elif postp["type"] == "blank":
            doc.add_paragraph()

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


if __name__ == "__main__":
    import sys
    for sample in ["Exams 2.pdf", "Exams 3.pdf", "Exams 4.pdf"]:
        in_path = os.path.join("Ejemplos", sample)
        if not os.path.exists(in_path):
            continue
        parsed = parse_exam_pdf(in_path)
        pdf_bytes = generate_adapted_pdf(parsed, font_size=20)
        docx_adapted = generate_adapted_docx(parsed, font_size=20)
        docx_orig = generate_unmodified_docx(parsed)
        print(
            f"[OK] {sample}: {len(parsed['questions'])} preguntas | "
            f"PDF adaptado: {len(pdf_bytes)//1024} KB | "
            f"Word adaptado: {len(docx_adapted)//1024} KB | "
            f"Word original: {len(docx_orig)//1024} KB"
        )
