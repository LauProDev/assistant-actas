from __future__ import annotations
import io
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NAVY = RGBColor(0x1F, 0x3A, 0x5F)


def _shade_cell(cell, hex_color="1F3A5F"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _heading(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = NAVY
    return h


def _set_col_widths(table, widths_cm):
    table.autofit = False
    for row in table.rows:
        for cell, w in zip(row.cells, widths_cm):
            cell.width = Cm(w)


def build_acta_docx(
    data: dict,
    company_name: str = "PROINGES S.A.S.",
    attendance_image_bytes: bytes | None = None,
) -> bytes:
    doc = Document()

    # --- Encabezado institucional ---
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(company_name)
    run.bold = True
    run.font.size = Pt(16)
    run.font.color.rgb = NAVY

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_run = sub.add_run("ACTA DE REUNIÓN")
    sub_run.font.size = Pt(12)
    sub_run.bold = True

    info = data.get("info_general", {})
    numero = info.get("numero_acta", "[PENDIENTE]")
    n_par = doc.add_paragraph()
    n_par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    n_run = n_par.add_run(f"No. {numero}")
    n_run.font.size = Pt(11)
    doc.add_paragraph()

    # --- Información general ---
    _heading(doc, "1. INFORMACIÓN GENERAL DE LA REUNIÓN", level=2)
    field_labels = [
        ("Lugar", "lugar"), ("Fecha", "fecha"), ("Hora de inicio", "hora_inicio"),
        ("Hora de finalización", "hora_fin"), ("Citada por", "citada_por"),
        ("Convenio", "convenio"), ("Contrato", "contrato"), ("Contratante", "contratante"),
        ("Contratista", "contratista"), ("Interventoría", "interventoria"),
        ("Entidad nacional competente", "entidad_nacional"),
    ]
    t = doc.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    _set_col_widths(t, [5, 11]) if False else None
    for label, key in field_labels:
        row = t.add_row()
        row.cells[0].text = label
        row.cells[0].paragraphs[0].runs[0].bold = True
        _shade_cell(row.cells[0], "E8ECF3")
        row.cells[1].text = str(info.get(key, "[PENDIENTE]"))
    doc.add_paragraph()

    # --- Participantes ---
    _heading(doc, "2. PARTICIPANTES", level=2)
    participantes = data.get("participantes", [])
    pt = doc.add_table(rows=1, cols=3)
    pt.style = "Table Grid"
    hdr = pt.rows[0].cells
    for i, h in enumerate(["Nombre", "Entidad", "Cargo"]):
        hdr[i].text = h
        hdr[i].paragraphs[0].runs[0].bold = True
        hdr[i].paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        _shade_cell(hdr[i])
    if participantes:
        for p in participantes:
            row = pt.add_row().cells
            row[0].text = str(p.get("nombre", "[PENDIENTE]"))
            row[1].text = str(p.get("entidad", "[PENDIENTE]"))
            row[2].text = str(p.get("cargo", "[PENDIENTE]"))
    else:
        row = pt.add_row().cells
        row[0].text = "[PENDIENTE]"
    doc.add_paragraph()

    # --- Objetivos ---
    _heading(doc, "3. OBJETIVOS DE LA REUNIÓN", level=2)
    objetivos = data.get("objetivos", [])
    if objetivos:
        for obj in objetivos:
            doc.add_paragraph(obj, style="List Number")
    else:
        doc.add_paragraph("[PENDIENTE]")
    doc.add_paragraph()

    # --- Compromisos ---
    _heading(doc, "4. COMPROMISOS", level=2)
    compromisos = data.get("compromisos", [])
    ct = doc.add_table(rows=1, cols=6)
    ct.style = "Table Grid"
    headers = ["No.", "Compromiso", "Fecha de entrega", "Entidad", "Responsable", "Firma"]
    for i, h in enumerate(headers):
        ct.rows[0].cells[i].text = h
        ct.rows[0].cells[i].paragraphs[0].runs[0].bold = True
        ct.rows[0].cells[i].paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        _shade_cell(ct.rows[0].cells[i])
    if compromisos:
        for c in compromisos:
            row = ct.add_row().cells
            row[0].text = str(c.get("nro", ""))
            row[1].text = str(c.get("compromiso", "[PENDIENTE]"))
            row[2].text = str(c.get("fecha_entrega", "Pendiente de confirmar"))
            row[3].text = str(c.get("entidad", "[PENDIENTE]"))
            row[4].text = str(c.get("responsable", "[PENDIENTE]"))
            row[5].text = ""
    else:
        row = ct.add_row().cells
        row[0].text = "-"
        row[1].text = "No se identificaron compromisos nuevos en esta reunión."
    doc.add_paragraph()

    # --- Desarrollo de la reunión ---
    _heading(doc, "5. DESARROLLO DE LA REUNIÓN", level=2)
    desarrollo = data.get("desarrollo", {})

    _heading(doc, "5.1 Lectura y verificación de compromisos anteriores", level=3)
    doc.add_paragraph(desarrollo.get("compromisos_anteriores", "[PENDIENTE]"))

    _heading(doc, "5.2 Componente técnico y avance de obra", level=3)
    doc.add_paragraph(desarrollo.get("componente_tecnico", "[PENDIENTE]"))

    _heading(doc, "5.3 Gestión social y manejo de desistimientos y usuarios nuevos", level=3)
    doc.add_paragraph(desarrollo.get("gestion_social", "[PENDIENTE]"))
    doc.add_paragraph()

    # --- Registro fotográfico ---
    _heading(doc, "6. REGISTRO FOTOGRÁFICO", level=2)
    if attendance_image_bytes:
        try:
            doc.add_picture(io.BytesIO(attendance_image_bytes), width=Cm(14))
            cap = doc.add_paragraph("Registro fotográfico de asistentes a la reunión.")
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cap.runs[0].italic = True
        except Exception:
            doc.add_paragraph("ANEXAR REGISTRO FOTOGRÁFICO DE LA REUNIÓN")
    else:
        doc.add_paragraph("ANEXAR REGISTRO FOTOGRÁFICO DE LA REUNIÓN")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()