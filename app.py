"""
Asistente de Actas de Reunión — PROINGES
Sube: (1) modelo de acta, (2) transcripción, (3) foto de asistentes.
Genera un .docx editable con la información extraída de la reunión.

Ejecutar local:   streamlit run app.py
Desplegar:        Streamlit Community Cloud / Render (ver README.md)
"""
import json
import os
import streamlit as st
from anthropic import Anthropic

from acta_prompt import SYSTEM_PROMPT, build_user_message
from extractors import extract_text_generic
from docx_builder import build_acta_docx
from template_filler import fill_template

st.set_page_config(page_title="Asistente de Actas — PROINGES", page_icon="📝", layout="centered")

MODEL = os.environ.get("ACTA_MODEL", "claude-sonnet-4-6")


def get_client() -> Anthropic:
    api_key = st.secrets.get("ANTHROPIC_API_KEY", os.environ.get("ANTHROPIC_API_KEY"))
    if not api_key:
        st.error(
            "No se encontró ANTHROPIC_API_KEY. Configúrala en `.streamlit/secrets.toml` "
            "(local) o en Settings → Secrets (Streamlit Cloud)."
        )
        st.stop()
    return Anthropic(api_key=api_key)


def call_llm(client: Anthropic, template_text: str, transcript_text: str, extra_summary: str) -> dict:
    user_msg = build_user_message(template_text, transcript_text, extra_summary)
    resp = client.messages.create(
        model=MODEL,
        max_tokens=16000,
        system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": user_msg}],
    )
    raw = "".join(block.text for block in resp.content if block.type == "text").strip()
    # Por si el modelo agrega fences pese a la instrucción
    raw = raw.removeprefix("```json").removeprefix("```").removesuffix("```").strip()

    if resp.stop_reason == "max_tokens":
        st.error(
            "La reunión generó una respuesta demasiado larga y se cortó antes de terminar "
            "(límite de tokens alcanzado). Sube el valor de max_tokens en app.py, o si el "
            "problema persiste, considera resumir la transcripción antes de subirla."
        )
        st.stop()

    try:
        return json.loads(raw)
    except json.JSONDecodeError as e:
        st.error("El modelo no devolvió un JSON válido. Revisa la respuesta cruda abajo.")
        st.code(raw)
        raise e


def main():
    st.title("Asistente de Actas de Reunión")
    st.caption("PROINGES S.A.S. — genera el acta a partir del modelo, la transcripción y la foto de asistentes.")

    company_name = st.text_input("Nombre institucional para el encabezado", value="PROINGES S.A.S.")

    col1, col2 = st.columns(2)
    with col1:
        template_file = st.file_uploader("1. Modelo de acta (.docx / .pdf)", type=["docx", "pdf"])
    with col2:
        transcript_file = st.file_uploader(
            "2. Transcripción de la reunión (.txt / .docx / .vtt / .srt)",
            type=["txt", "docx", "vtt", "srt"],
        )
    image_file = st.file_uploader("3. Foto de los asistentes (.jpg / .png)", type=["jpg", "jpeg", "png"])
    summary_file = st.file_uploader(
        "Opcional: informe/resumen automático de apoyo (.txt / .docx)", type=["txt", "docx"]
    )

    if image_file:
        st.image(image_file, caption="Vista previa — foto de asistentes", width=300)

    generate = st.button("Generar acta", type="primary", disabled=not (template_file and transcript_file))

    if generate:
        with st.spinner("Analizando la transcripción y construyendo el acta..."):
            template_text = extract_text_generic(template_file.name, template_file.getvalue())
            transcript_text = extract_text_generic(transcript_file.name, transcript_file.getvalue())
            extra_summary = (
                extract_text_generic(summary_file.name, summary_file.getvalue()) if summary_file else ""
            )

            client = get_client()
            data = call_llm(client, template_text, transcript_text, extra_summary)
            image_bytes = image_file.getvalue() if image_file else None

            filled = set()
            if template_file.name.lower().endswith(".docx"):
                # Rellena el modelo original tal cual fue subido (preserva su formato).
                docx_bytes, filled = fill_template(template_file.getvalue(), data, image_bytes)
            else:
                # PDF de referencia: no se puede editar in-place, se genera un acta nueva
                # siguiendo la estructura estándar.
                docx_bytes = build_acta_docx(data, company_name=company_name, attendance_image_bytes=image_bytes)

        st.success("Acta generada.")

        expected = set(list(data.get("info_general", {}).keys())) | {
            "participantes", "compromisos", "objetivos",
            "compromisos_anteriores", "componente_tecnico", "gestion_social", "registro_fotografico",
        }
        missing = expected - filled
        if template_file.name.lower().endswith(".docx") and missing:
            st.warning(
                "No se encontraron estos campos en la plantilla (se agregaron al final del "
                f"documento como respaldo): {', '.join(sorted(missing))}"
            )

        with st.expander("Ver datos extraídos (JSON)"):
            st.json(data)

        st.download_button(
            "Descargar Acta.docx",
            data=docx_bytes,
            file_name=f"Acta_{data.get('info_general', {}).get('numero_acta', 'sin_numero')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
        st.info(
            "Tip: sube el .docx a Google Drive y ábrelo — Drive lo convierte automáticamente "
            "a Google Docs para edición colaborativa."
        )


if __name__ == "__main__":
    main()