"""
Rellena el MODELO DE ACTA subido tal cual, entendiendo plantillas construidas
100% con tablas (título de sección abarcando toda la fila, sub-encabezados de
columna en la fila siguiente, y filas numeradas en blanco reservadas para
llenar). No genera contenido nuevo desde cero: usa exactamente la plantilla
subida, solo escribe en los lugares que detecta.
"""
from __future__ import annotations
import io
import re
import unicodedata
from docx import Document
from docx.shared import Cm
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
from docx.table import Table

# label normalizado -> clave del JSON. Se prioriza el match más largo/específico
# para evitar que "contrato" capture "contrato interventoria" por error.
LABEL_MAP = {
    "numero de acta": "numero_acta", "no de acta": "numero_acta", "acta no": "numero_acta",
    "numero del acta": "numero_acta",
    "lugar": "lugar",
    "fecha": "fecha",
    "hora de inicio": "hora_inicio", "hora inicio": "hora_inicio",
    "hora de finalizacion": "hora_fin", "hora finalizacion": "hora_fin",
    "hora fin": "hora_fin", "hora de terminacion": "hora_fin",
    "citada por": "citada_por", "citado por": "citada_por",
    "convenio obra ggc no": "convenio", "convenio": "convenio",
    "contrato interventoria": "interventoria",  # más específico que "contrato" solo
    "interventoria": "interventoria",
    "contrato": "contrato",
    "contribuyente": "contratante", "contratante": "contratante",
    "contratista de obra": "contratista", "contratista": "contratista",
    "entidad nacial competente": "entidad_nacional",  # typo real de la plantilla
    "entidad nacional competente": "entidad_nacional", "entidad nacional": "entidad_nacional",
}
_LABEL_KEYS_SORTED = sorted(LABEL_MAP.keys(), key=len, reverse=True)

SECTION_HEADINGS = {
    "objetivos": ["objetivos de la reunion", "objetivos"],
    "compromisos_anteriores": [
        "lectura y verificacion de compromisos anteriores",
        "verificacion de compromisos anteriores",
    ],
    "componente_tecnico": ["componente tecnico y avance de obra", "componente tecnico"],
    "gestion_social": [
        "gestion social y manejo de desistimientos y usuarios nuevos",
        "gestion social",
    ],
    "registro_fotografico": ["registro fotografico"],
}


def _norm(text: str) -> str:
    text = unicodedata.normalize("NFKD", text or "").encode("ascii", "ignore").decode()
    text = re.sub(r"[^a-z0-9 ]", " ", text.lower())
    return re.sub(r"\s+", " ", text).strip()


def _match_label(norm_text: str) -> str | None:
    """Devuelve la clave del JSON para la etiqueta más específica que calce, o None.
    Se recorre de más largo a más corto, así el match más específico gana siempre."""
    for key in _LABEL_KEYS_SORTED:
        if norm_text == key or norm_text.startswith(key + " ") or norm_text.startswith(key):
            return LABEL_MAP[key]
    return None


def _iter_tables(doc: Document):
    for t in doc.tables:
        yield t
        yield from _iter_nested_tables(t)


def _iter_nested_tables(table: Table):
    for row in table.rows:
        for cell in row.cells:
            for t in cell.tables:
                yield t
                yield from _iter_nested_tables(t)


def _iter_block_items(parent_elm, parent):
    for child in parent_elm.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, parent)
        elif child.tag == qn("w:tbl"):
            yield Table(child, parent)


def _iter_paragraphs(doc: Document):
    """Recorre párrafos en el ORDEN REAL del documento (incluyendo los que están
    dentro de celdas de tabla), no todos los sueltos primero y luego las tablas.
    Esto evita que texto de respaldo al final del documento (agregado en una
    corrida anterior) 'gane' por delante de los campos reales dentro de tablas."""
    def walk(parent_elm, parent):
        for item in _iter_block_items(parent_elm, parent):
            if isinstance(item, Paragraph):
                yield item
            else:
                for row in item.rows:
                    for cell in row.cells:
                        yield from walk(cell._tc, cell)
    yield from walk(doc.element.body, doc)


def _next_paragraph(paragraph: Paragraph):
    el = paragraph._p.getnext()
    while el is not None and el.tag != qn("w:p"):
        el = el.getnext()
    if el is None:
        return None
    return Paragraph(el, paragraph._parent)


def _insert_paragraph_after(paragraph: Paragraph, text: str = "") -> Paragraph:
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    if text:
        new_para.add_run(text)
    return new_para


def _set_paragraph_text_after_colon(paragraph: Paragraph, value: str):
    prefix = paragraph.text.split(":")[0]
    for run in list(paragraph.runs):
        run.text = ""
    if paragraph.runs:
        paragraph.runs[0].text = f"{prefix}: {value}"
    else:
        paragraph.add_run(f"{prefix}: {value}")


def _fill_info_fields(doc: Document, info: dict, filled: set):
    for para in _iter_paragraphs(doc):
        if ":" not in para.text:
            continue
        label_part = para.text.split(":", 1)[0]
        key = _match_label(_norm(label_part))
        if key and key not in filled:
            _set_paragraph_text_after_colon(para, str(info.get(key, "[PENDIENTE]")))
            filled.add(key)


def _find_section_table(doc: Document, title_variants):
    for table in _iter_tables(doc):
        if not table.rows:
            continue
        header_norm = _norm(table.rows[0].cells[0].text)
        if any(header_norm == v or header_norm.startswith(v) for v in title_variants):
            return table
    return None


def _find_header_row_index(table: Table, must_include_any):
    for ri, row in enumerate(table.rows):
        header_norm = " ".join(_norm(c.text) for c in row.cells)
        if all(any(kw in header_norm for kw in group) for group in must_include_any):
            return ri
    return None


def _col_role_map(header_cells, role_keywords):
    mapping = {}
    # Paso 1: match exacto únicamente (evita que "no" capture "Nombre" por prefijo).
    for i, cell in enumerate(header_cells):
        norm = _norm(cell.text)
        for role, kws in role_keywords.items():
            if norm in kws:
                mapping[i] = role
                break
    # Paso 2: startswith de respaldo, solo con palabras clave de más de 3 letras.
    for i, cell in enumerate(header_cells):
        if i in mapping:
            continue
        norm = _norm(cell.text)
        for role, kws in role_keywords.items():
            if any(len(kw) > 3 and norm.startswith(kw) for kw in kws):
                mapping[i] = role
                break
    return mapping


def _fill_row_table(table: Table, header_row_idx: int, col_roles: dict, items: list, value_getters: dict):
    data_rows = table.rows[header_row_idx + 1:]

    def apply(row_cells, item, row_number):
        for col_idx, role in col_roles.items():
            if col_idx >= len(row_cells):
                continue
            if role == "no":
                row_cells[col_idx].text = str(row_number)
            elif role in value_getters:
                row_cells[col_idx].text = str(value_getters[role](item))

    for idx, item in enumerate(items):
        row_number = idx + 1
        if idx < len(data_rows):
            apply(data_rows[idx].cells, item, row_number)
        else:
            new_cells = table.add_row().cells
            apply(new_cells, item, row_number)


def _fill_participantes(doc: Document, participantes: list, filled: set):
    if not participantes:
        return False
    for table in _iter_tables(doc):
        hidx = _find_header_row_index(table, [["nombre"], ["entidad", "cargo"]])
        if hidx is None:
            continue
        roles = _col_role_map(table.rows[hidx].cells, {
            "no": ["no"], "nombre": ["nombre"], "entidad": ["entidad"], "cargo": ["cargo"],
        })
        _fill_row_table(table, hidx, roles, participantes, {
            "nombre": lambda p: p.get("nombre", "[PENDIENTE]"),
            "entidad": lambda p: p.get("entidad", "[PENDIENTE]"),
            "cargo": lambda p: p.get("cargo", "[PENDIENTE]"),
        })
        filled.add("participantes")
        return True
    return False


def _fill_compromisos(doc: Document, compromisos: list, filled: set):
    if not compromisos:
        return False
    for table in _iter_tables(doc):
        hidx = _find_header_row_index(table, [["compromiso"], ["responsable"]])
        if hidx is None:
            continue
        roles = _col_role_map(table.rows[hidx].cells, {
            "no": ["no"], "compromiso": ["compromiso"], "fecha": ["fecha entrega", "fecha"],
            "entidad": ["entidad"], "responsable": ["responsable"],
        })
        _fill_row_table(table, hidx, roles, compromisos, {
            "compromiso": lambda c: c.get("compromiso", "[PENDIENTE]"),
            "fecha": lambda c: c.get("fecha_entrega", "Pendiente de confirmar"),
            "entidad": lambda c: c.get("entidad", "[PENDIENTE]"),
            "responsable": lambda c: c.get("responsable", "[PENDIENTE]"),
        })
        filled.add("compromisos")
        return True
    return False


def _fill_objetivos(doc: Document, objetivos: list, filled: set):
    table = _find_section_table(doc, SECTION_HEADINGS["objetivos"])
    if not table or not objetivos:
        return False
    data_rows = table.rows[1:]
    ncols = len(table.rows[1].cells) if len(table.rows) > 1 else len(table.rows[0].cells)
    text_col = ncols - 1
    for idx, obj in enumerate(objetivos):
        if idx < len(data_rows):
            row = data_rows[idx]
            if ncols > 1:
                row.cells[0].text = str(idx + 1)
            row.cells[text_col].text = obj
        else:
            new_cells = table.add_row().cells
            if ncols > 1 and len(new_cells) > 1:
                new_cells[0].text = str(idx + 1)
            new_cells[min(text_col, len(new_cells) - 1)].text = obj
    filled.add("objetivos")
    return True


def _find_heading_paragraph(doc: Document, variants):
    for para in _iter_paragraphs(doc):
        norm = _norm(para.text)
        if any(norm == v or (v in norm and len(norm) < len(v) + 25) for v in variants):
            return para
    return None


def _fill_text_section(doc: Document, key: str, text: str, filled: set):
    heading = _find_heading_paragraph(doc, SECTION_HEADINGS[key])
    if not heading:
        return False
    nxt = _next_paragraph(heading)
    if nxt is not None:
        if nxt.runs:
            nxt.runs[0].text = text
            for r in nxt.runs[1:]:
                r.text = ""
        else:
            nxt.add_run(text)
    else:
        _insert_paragraph_after(heading, text)
    filled.add(key)
    return True


def _insert_photo(doc: Document, image_bytes, filled: set):
    table = _find_section_table(doc, SECTION_HEADINGS["registro_fotografico"])
    if table and len(table.rows) > 1:
        target_cell = table.rows[1].cells[0]
        if image_bytes:
            p = target_cell.paragraphs[0] if target_cell.paragraphs else target_cell.add_paragraph()
            run = p.add_run()
            try:
                run.add_picture(io.BytesIO(image_bytes), width=Cm(14))
            except Exception:
                p.text = "ANEXAR REGISTRO FOTOGRÁFICO DE LA REUNIÓN"
        filled.add("registro_fotografico")
        return True
    heading = _find_heading_paragraph(doc, SECTION_HEADINGS["registro_fotografico"])
    if not heading:
        return False
    if image_bytes:
        p = _insert_paragraph_after(heading, "")
        run = p.add_run()
        try:
            run.add_picture(io.BytesIO(image_bytes), width=Cm(14))
        except Exception:
            p.text = "ANEXAR REGISTRO FOTOGRÁFICO DE LA REUNIÓN"
    filled.add("registro_fotografico")
    return True


def _safe_heading(doc: Document, text: str, level: int = 2):
    try:
        doc.add_heading(text, level=level)
    except KeyError:
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.bold = True


def _safe_list_paragraph(doc: Document, text: str, style: str = "List Number"):
    try:
        doc.add_paragraph(text, style=style)
    except KeyError:
        doc.add_paragraph(f"- {text}")


def _append_missing(doc: Document, data: dict, filled: set):
    info = data.get("info_general", {})
    needs_footer = any(v not in filled for v in set(LABEL_MAP.values())) or any(
        k not in filled for k in ["participantes", "compromisos", "objetivos",
                                    "compromisos_anteriores", "componente_tecnico",
                                    "gestion_social", "registro_fotografico"]
    )
    if not needs_footer:
        return
    doc.add_paragraph()
    _safe_heading(doc, "INFORMACIÓN ADICIONAL (no se ubicó un campo correspondiente en la plantilla)", level=2)
    for key in set(LABEL_MAP.values()):
        if key not in filled:
            doc.add_paragraph(f"{key}: {info.get(key, '[PENDIENTE]')}")
    if "participantes" not in filled and data.get("participantes"):
        doc.add_paragraph("Participantes: " + "; ".join(
            f"{p.get('nombre')} ({p.get('entidad')})" for p in data["participantes"]))
    if "objetivos" not in filled and data.get("objetivos"):
        doc.add_paragraph("Objetivos:")
        for o in data["objetivos"]:
            _safe_list_paragraph(doc, o)
    if "compromisos" not in filled and data.get("compromisos"):
        doc.add_paragraph("Compromisos:")
        for c in data["compromisos"]:
            doc.add_paragraph(f"- {c.get('compromiso')} | {c.get('fecha_entrega')} | {c.get('responsable')}")
    desarrollo = data.get("desarrollo", {})
    for key, label in [("compromisos_anteriores", "Compromisos anteriores"),
                        ("componente_tecnico", "Componente técnico"),
                        ("gestion_social", "Gestión social")]:
        if key not in filled:
            doc.add_paragraph(f"{label}: {desarrollo.get(key, '[PENDIENTE]')}")


def fill_template(template_bytes: bytes, data: dict, image_bytes=None):
    doc = Document(io.BytesIO(template_bytes))
    filled: set = set()

    _fill_info_fields(doc, data.get("info_general", {}), filled)
    _fill_participantes(doc, data.get("participantes", []), filled)
    _fill_objetivos(doc, data.get("objetivos", []), filled)
    _fill_compromisos(doc, data.get("compromisos", []), filled)

    desarrollo = data.get("desarrollo", {})
    _fill_text_section(doc, "compromisos_anteriores", desarrollo.get("compromisos_anteriores", "[PENDIENTE]"), filled)
    _fill_text_section(doc, "componente_tecnico", desarrollo.get("componente_tecnico", "[PENDIENTE]"), filled)
    _fill_text_section(doc, "gestion_social", desarrollo.get("gestion_social", "[PENDIENTE]"), filled)

    _insert_photo(doc, image_bytes, filled)
    _append_missing(doc, data, filled)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue(), filled