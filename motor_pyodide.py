"""
Motor Python ejecutado dentro de Pyodide (WebAssembly) en el navegador.
Responsabilidades (fuente única de verdad):
1. Estructuración y limpieza del examen extraído del PDF (portada, páginas en blanco
   intencionales, instrucciones, preguntas con imágenes/código y opciones, hojas borrador).
2. Limpieza de dobles dos puntos al final de enunciados ('::' o ': :' -> ':') sin alterar
   ningún otro contenido de preguntas ni respuestas.
3. Generación 100% en Python puro de:
   - Word (.docx) Adaptado (Arial o Atkinson Hyperlegible en modo Accesibilidad +,
     tamaño >=20pt, interlineado 1,5, negrita configurable en enunciados y letras de opción,
     KeepWithNext/KeepLines anti-viudas/huérfanas, cabecera 8pt y pie 9pt con updateFields).
   - Word (.docx) Original sin editar.
4. Empaquetado por lotes en archivo .zip en memoria (sin librerías externas).
"""

import re
import io
import json
import base64
import zipfile
from xml.sax.saxutils import escape as xml_escape


def clean_double_colon(text: str) -> str:
    """Si algún enunciado termina por error en doble dos puntos ('::' o ': :'), lo deja con uno solo."""
    t = text.strip()
    t = re.sub(r'(?::\s*){2,}$', ':', t)
    return t


def _smart_join(prev: str, nxt: str) -> str:
    """Une dos fragmentos de una misma frase evitando espacios indebidos antes de puntuación o punto de método."""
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


def parse_instructions_page(elems):
    title = "Instrucciones Examen:"
    bullets = []
    closing_lines = []
    text_elems = [e for e in elems if e["type"] == "text"]
    if not text_elems:
        return {"title": title, "bullets": bullets, "closing": closing_lines}

    prev_y = None
    for e in text_elems:
        t = e["text"].strip()
        if not t:
            continue
        if "Instrucciones Examen" in t:
            title = t
            continue
        center_x = (e["x"] + e["x1"]) / 2.0
        is_centered = e["x"] > 120 and abs(center_x - 297.6) < 28.0
        if is_centered:
            closing_lines.append(t)
            prev_y = e["y"]
            continue
        if prev_y is None or (e["y"] - prev_y) > 25.0 or not bullets:
            bullets.append(t)
        else:
            bullets[-1] = _smart_join(bullets[-1], t)
        prev_y = e["y"]

    return {"title": title, "bullets": bullets, "closing": closing_lines}


def structurize_exam(raw_json_str: str) -> str:
    data = json.loads(raw_json_str)
    pages = data["pages"]

    # 1. Cabecera (de la primera página >= 2 que tenga líneas en y < 75)
    header_lines = []
    for p in pages[1:]:
        h_temp = []
        for l in p["header_lines"]:
            lt = l["text"].strip()
            if lt and not any(lt == x["text"] for x in h_temp):
                h_temp.append({
                    "x": l["x"],
                    "y": l["y"],
                    "text": lt,
                    "size": l.get("size", 8.0),
                })
        if h_temp:
            h_temp.sort(key=lambda x: x["y"])
            header_lines = h_temp
            break

    # 2. Portada (página 1)
    cover_data = {
        "cfgs": "CFGS",
        "title_lines": [],
        "code": "",
        "subject": "",
        "student_header": "DATOS DEL ALUMNO",
    }
    if pages:
        p0_lines = sorted(pages[0]["all_lines"], key=lambda s: s["y"])
        for sp in p0_lines:
            t = sp["text"].strip()
            if not t:
                continue
            if sp["y"] < 60 and "CFGS" in t:
                cover_data["cfgs"] = t
            elif 55 <= sp["y"] < 140 and sp["size"] >= 22:
                cover_data["title_lines"].append(t)
            elif 140 <= sp["y"] < 185:
                cover_data["code"] = t
            elif 185 <= sp["y"] < 250:
                cover_data["subject"] = t
            elif "DATOS DEL ALUMNO" in t.upper():
                cover_data["student_header"] = t

    # 3. Clasificar páginas 2..N
    pre_pages = []
    post_pages = []
    question_elements = []
    in_questions = False
    questions_finished = False
    q_start_re = re.compile(r'^(\d+)\s*[-–.]\s*(.+)$')
    opt_start_re = re.compile(r'^([a-dA-D])[\.\)]\s*(.*)$')

    for p in pages[1:]:
        elems = p["body_elements"]
        if not elems:
            if not in_questions:
                pre_pages.append({"type": "blank"})
            else:
                questions_finished = True
                post_pages.append({"type": "blank"})
            continue

        texts = [e["text"] for e in elems if e["type"] == "text"]
        joined = "\n".join(texts)

        if "Instrucciones Examen" in joined or ("Instrucciones" in joined and not in_questions):
            pre_pages.append({"type": "instructions", "data": parse_instructions_page(elems)})
            continue

        if len(texts) == 1 and "HOJA BORRADOR" in texts[0].upper():
            questions_finished = True
            post_pages.append({"type": "draft", "title": texts[0]})
            continue

        has_q = any(e["type"] == "text" and q_start_re.match(e["text"]) and e["x"] < 75 for e in elems)
        if has_q or (in_questions and not questions_finished):
            in_questions = True
            question_elements.extend(elems)
        else:
            if not in_questions:
                pre_pages.append({"type": "custom", "elements": elems})
            else:
                post_pages.append({"type": "custom", "elements": elems})

    # 4. Agrupar preguntas
    questions = []
    current_q = None
    state = None

    for el in question_elements:
        if el["type"] == "text":
            txt = el["text"].strip()
            if not txt:
                continue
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
                # Conservar el delimitador original ('.' o ')')
                delim = txt[1] if len(txt) > 1 and txt[1] in (".", ")") else "."
                current_q["options"].append({
                    "letter": m_opt.group(1).lower() + delim,
                    "text": m_opt.group(2).strip(),
                })
                state = "option"
            else:
                if current_q is not None:
                    if state == "enunciado":
                        current_q["enunciado"] = _smart_join(current_q["enunciado"], txt)
                    elif state == "option" and current_q["options"]:
                        current_q["options"][-1]["text"] = _smart_join(
                            current_q["options"][-1]["text"], txt
                        )
        elif el["type"] == "image":
            if current_q is not None:
                current_q["images"].append(el)

    if current_q:
        questions.append(current_q)

    double_colons_fixed = 0
    for q in questions:
        orig = q["enunciado"].strip()
        q["enunciado_orig"] = orig
        cleaned = clean_double_colon(orig)
        if cleaned != orig:
            double_colons_fixed += 1
        q["enunciado"] = cleaned

    return json.dumps({
        "header_lines": header_lines,
        "cover": cover_data,
        "pre_pages": pre_pages,
        "questions": questions,
        "post_pages": post_pages,
        "orig_page_count": len(pages),
        "double_colons_fixed": double_colons_fixed,
    })


def build_docx_in_python(parsed_json_str: str, options_json_str: str = "{}") -> str:
    """
    Genera un archivo Word (.docx) 100% válido directamente desde Python en Pyodide.
    options_json_str admite:
      - font_size (int, default 20)
      - is_adapted (bool, default True)
      - accessibility_plus (bool, default False) -> usa Atkinson Hyperlegible + mayor tracking/espaciado
      - bold_enunciado (bool, default True)
      - bold_option_letters (bool, default True)
    """
    parsed = json.loads(parsed_json_str)
    opts = json.loads(options_json_str) if options_json_str else {}

    is_adapted = bool(opts.get("is_adapted", True))
    accessibility_plus = bool(opts.get("accessibility_plus", False)) and is_adapted
    bold_enunciado = bool(opts.get("bold_enunciado", False)) if is_adapted else False
    bold_option_letters = bool(opts.get("bold_option_letters", False)) if is_adapted else False
    zoom_images = bool(opts.get("zoom_images", False)) if is_adapted else False

    font_size = int(opts.get("font_size", 20))
    body_pt = max(20, font_size) if is_adapted else 9
    body_sz = int(body_pt * 2)  # half-points en OpenXML
    line_spacing = 384 if accessibility_plus else (360 if is_adapted else 276)  # 360=1.5x, 384=1.6x
    body_font = "Atkinson Hyperlegible" if accessibility_plus else "Arial"
    letter_spacing_twips = 16 if accessibility_plus else 0  # +0.8pt tracking en Accesibilidad +

    media_files = []  # (filename, bytes, rId)
    body_xml_parts = []

    def make_p(runs_xml, align="left", space_before=0, space_after=120, line=line_spacing,
               left_indent=0, hanging=0, keep_next=False, keep_lines=False):
        ppr = []
        if keep_next:
            ppr.append('<w:keepNext/>')
        if keep_lines:
            ppr.append('<w:keepLines/>')
        ppr.append(f'<w:spacing w:before="{space_before}" w:after="{space_after}" w:line="{line}" w:lineRule="auto"/>')
        if left_indent or hanging:
            h_attr = f' w:hanging="{hanging}"' if hanging else ''
            ppr.append(f'<w:ind w:left="{left_indent}"{h_attr}/>')
        ppr.append(f'<w:jc w:val="{align}"/>')
        ppr_str = f'<w:pPr>{"".join(ppr)}</w:pPr>'
        return f'<w:p>{ppr_str}{"".join(runs_xml)}</w:p>'

    def make_run(text, font=body_font, sz=body_sz, bold=False, underline=False, color="000000",
                 br_before=False, spacing=letter_spacing_twips):
        rpr = [f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}"/>']
        if bold:
            rpr.append('<w:b/><w:bCs/>')
        if underline:
            rpr.append('<w:u w:val="single"/>')
        if color:
            rpr.append(f'<w:color w:val="{color}"/>')
        if spacing:
            rpr.append(f'<w:spacing w:val="{spacing}"/>')
        rpr.append(f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>')
        br_str = '<w:br/>' if br_before else ''
        escaped = xml_escape(text)
        return f'<w:r><w:rPr>{"".join(rpr)}</w:rPr>{br_str}<w:t xml:space="preserve">{escaped}</w:t></w:r>'

    def make_page_break():
        return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'

    def make_img_run(img_obj):
        use_trim = zoom_images and img_obj.get("trimmed_data_url") and img_obj.get("trim_disp_w", 0) > 0
        data_url = img_obj["trimmed_data_url"] if use_trim else img_obj["data_url"]
        disp_w_pt = img_obj["trim_disp_w"] if use_trim else img_obj["disp_w"]
        disp_h_pt = img_obj["trim_disp_h"] if use_trim else img_obj["disp_h"]

        b64 = data_url.split(",", 1)[1] if "," in data_url else data_url
        img_bytes = base64.b64decode(b64)
        idx = len(media_files) + 1
        r_id = f"rIdImg{idx}"
        fname = f"image{idx}.png"
        media_files.append((fname, img_bytes, r_id))

        max_w_pt = 490.0 if zoom_images else 460.0
        max_h_pt = 360.0 if zoom_images else 300.0
        if zoom_images:
            s_w = (max_w_pt / disp_w_pt) if disp_w_pt > 0 else 1.0
            s_h = (max_h_pt / disp_h_pt) if disp_h_pt > 0 else 1.0
            best_s = min(s_w, s_h, 1.85)
            target_w_pt = disp_w_pt * best_s
            target_h_pt = disp_h_pt * best_s
        else:
            target_w_pt = min(disp_w_pt * (1.15 if is_adapted else 1.0), max_w_pt)
            scale = (target_w_pt / disp_w_pt) if disp_w_pt > 0 else 1.0
            target_h_pt = disp_h_pt * scale
            if is_adapted and target_h_pt > max_h_pt:
                s2 = max_h_pt / target_h_pt
                target_h_pt *= s2
                target_w_pt *= s2
        cx = int(round(target_w_pt * 12700))
        cy = int(round(target_h_pt * 12700))

        return f'''<w:r>
          <w:drawing>
            <wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
              <wp:extent cx="{cx}" cy="{cy}"/>
              <wp:docPr id="{idx}" name="Picture {idx}"/>
              <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                  <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                    <pic:nvPicPr>
                      <pic:cNvPr id="{idx}" name="{fname}"/>
                      <pic:cNvPicPr/>
                    </pic:nvPicPr>
                    <pic:blipFill>
                      <a:blip r:embed="{r_id}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
                      <a:stretch><a:fillRect/></a:stretch>
                    </pic:blipFill>
                    <pic:spPr>
                      <a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
                      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                    </pic:spPr>
                  </pic:pic>
                </a:graphicData>
              </a:graphic>
            </wp:inline>
          </w:drawing>
        </w:r>'''

    # 1. PORTADA
    cov = parsed["cover"]
    c_base_pt = max(20, font_size) if is_adapted else 12
    title_font = body_font if accessibility_plus else "Times New Roman"
    body_xml_parts.append(make_p([make_run(cov.get("cfgs", "CFGS"), sz=max(20, c_base_pt) * 2)], space_after=120))
    for tl in cov.get("title_lines", []):
        body_xml_parts.append(make_p([make_run(tl, font=title_font, sz=60, bold=True)], space_after=80))
    body_xml_parts.append(make_p([make_run(cov.get("code", ""), sz=c_base_pt * 2)], space_before=240, space_after=360))
    subj_pt = max(20, font_size) if is_adapted else 18
    body_xml_parts.append(make_p([make_run(cov.get("subject", ""), sz=subj_pt * 2)], space_after=720))
    stu_pt = max(20, font_size) if is_adapted else 16
    body_xml_parts.append(make_p([make_run(cov.get("student_header", "DATOS DEL ALUMNO"), sz=stu_pt * 2, color="646363")], space_before=960, space_after=480))
    for field in ["Nombre:", "Apellidos:", "DNI:"]:
        body_xml_parts.append(make_p([make_run(f"{field} ____________________________", sz=c_base_pt * 2)], space_after=480))

    # 2. PÁGINAS PREVIAS
    for pp in parsed.get("pre_pages", []):
        body_xml_parts.append(make_page_break())
        if pp["type"] == "blank":
            body_xml_parts.append(make_p([make_run("", sz=body_sz)]))
        elif pp["type"] == "instructions":
            idata = pp["data"]
            i_font_pt = body_pt if is_adapted else 12
            i_title_pt = max(22, body_pt + 2) if is_adapted else 14
            body_xml_parts.append(make_p(
                [make_run(idata["title"], sz=i_title_pt * 2, bold=is_adapted, underline=True)],
                align="center", space_after=240
            ))
            for btxt in idata["bullets"]:
                body_xml_parts.append(make_p(
                    [make_run(f"• {btxt}", sz=i_font_pt * 2)],
                    align="left", left_indent=480, hanging=280, space_after=180
                ))
            for ctxt in idata["closing"]:
                body_xml_parts.append(make_p(
                    [make_run(ctxt, sz=i_font_pt * 2)],
                    align="center", space_before=180, space_after=100
                ))

    # 3. PREGUNTAS Y OPCIONES
    body_xml_parts.append(make_page_break())
    q_gap_after = (720 if accessibility_plus else 600) if is_adapted else 240
    for q in parsed.get("questions", []):
        enun_txt = q["enunciado"] if is_adapted else q.get("enunciado_orig", q["enunciado"])
        body_xml_parts.append(make_p(
            [make_run(enun_txt, sz=body_sz, bold=bold_enunciado)],
            align="left", space_after=160, keep_next=is_adapted, keep_lines=is_adapted
        ))
        for img in q.get("images", []):
            body_xml_parts.append(make_p(
                [make_img_run(img)],
                align="center", space_before=120, space_after=160, keep_next=is_adapted, keep_lines=is_adapted
            ))
        opts_list = q.get("options", [])
        for o_idx, opt in enumerate(opts_list):
            is_last = (o_idx == len(opts_list) - 1)
            body_xml_parts.append(make_p(
                [
                    make_run(opt["letter"] + " ", sz=body_sz, bold=bold_option_letters),
                    make_run(opt["text"], sz=body_sz, bold=False),
                ],
                align="left",
                left_indent=700,
                hanging=400,
                space_after=q_gap_after if is_last else (140 if accessibility_plus else 100),
                keep_next=(is_adapted and not is_last),
                keep_lines=is_adapted
            ))

    # 4. PÁGINAS POSTERIORES (Hojas borrador)
    for postp in parsed.get("post_pages", []):
        body_xml_parts.append(make_page_break())
        if postp["type"] == "draft":
            d_pt = body_pt if is_adapted else 12
            body_xml_parts.append(make_p([make_run(postp["title"], sz=d_pt * 2)], align="left"))
        else:
            body_xml_parts.append(make_p([make_run("", sz=body_sz)]))

    # Cabecera (8pt Arial, pequeña como en el original)
    h_runs = []
    for idx, hl in enumerate(parsed.get("header_lines", [])):
        h_runs.append(make_run(hl["text"], font="Arial", sz=16, bold=False, br_before=(idx > 0), spacing=0))
    header_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:p>
        <w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="left"/></w:pPr>
        {"".join(h_runs)}
      </w:p>
    </w:hdr>'''

    # Pie de página (9pt Arial gris con PAGE / NUMPAGES)
    footer_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:p>
        <w:pPr><w:jc w:val="right"/></w:pPr>
        <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="4D4D4D"/><w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="4D4D4D"/><w:sz w:val="18"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
        <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="4D4D4D"/><w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="4D4D4D"/><w:sz w:val="18"/></w:rPr><w:t>2</w:t></w:r>
        <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="4D4D4D"/><w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>
        <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="4D4D4D"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve"> / </w:t></w:r>
        <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="4D4D4D"/><w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="4D4D4D"/><w:sz w:val="18"/></w:rPr><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>
        <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="4D4D4D"/><w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="4D4D4D"/><w:sz w:val="18"/></w:rPr><w:t>1</w:t></w:r>
        <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="4D4D4D"/><w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>
      </w:p>
    </w:ftr>'''

    settings_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:updateFields w:val="true"/>
    </w:settings>'''

    sect_pr = '''<w:sectPr>
      <w:headerReference w:type="default" r:id="rIdHdr1"/>
      <w:footerReference w:type="default" r:id="rIdFtr1"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1600" w:right="720" w:bottom="1440" w:left="1134" w:header="560" w:footer="720" w:gutter="0"/>
      <w:titlePg/>
    </w:sectPr>'''

    document_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
      <w:body>
        {"".join(body_xml_parts)}
        {sect_pr}
      </w:body>
    </w:document>'''

    content_types_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Default Extension="png" ContentType="image/png"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
      <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
      <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
    </Types>'''

    root_rels_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
    </Relationships>'''

    img_rels = [
        f'<Relationship Id="{r_id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{fname}"/>'
        for (fname, _, r_id) in media_files
    ]
    doc_rels_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rIdHdr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
      <Relationship Id="rIdFtr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
      <Relationship Id="rIdSet1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
      {"".join(img_rels)}
    </Relationships>'''

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml)
        zf.writestr("word/document.xml", document_xml)
        zf.writestr("word/header1.xml", header_xml)
        zf.writestr("word/footer1.xml", footer_xml)
        zf.writestr("word/settings.xml", settings_xml)
        for fname, img_bytes, _ in media_files:
            zf.writestr(f"word/media/{fname}", img_bytes)

    return base64.b64encode(buf.getvalue()).decode("ascii")


def build_batch_zip_in_python(files_json_str: str) -> str:
    """
    Recibe una lista JSON de objetos {"name": "ruta/archivo.ext", "b64": "..."}
    y devuelve un archivo .zip en base64 generado en memoria por Python.
    """
    items = json.loads(files_json_str)
    buf = io.BytesIO()
    seen = set()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in items:
            name = item["name"]
            # Evitar nombres duplicados dentro del ZIP
            base_n = name
            counter = 2
            while name in seen:
                dot = base_n.rfind(".")
                if dot != -1:
                    name = f"{base_n[:dot]}_{counter}{base_n[dot:]}"
                else:
                    name = f"{base_n}_{counter}"
                counter += 1
            seen.add(name)
            zf.writestr(name, base64.b64decode(item["b64"]))
    return base64.b64encode(buf.getvalue()).decode("ascii")
