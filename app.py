
import io
import re
import html

import streamlit as st
from docx import Document
from docx.shared import Inches
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
)

st.set_page_config(
    page_title="ClearDraft Document Generator",
    page_icon="📄",
    layout="centered",
)

def create_word(title, subtitle, prepared_by, content):
    document = Document()

    section = document.sections[0]
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)

    document.add_heading(title, level=0)

    if subtitle.strip():
        paragraph = document.add_paragraph(subtitle)
        paragraph.style = "Subtitle"

    if prepared_by.strip():
        document.add_paragraph(
            f"Prepared by: {prepared_by}"
        )

    document.add_paragraph("")

    for block in content.split("\n\n"):
        if block.strip():
            document.add_paragraph(block.strip())

    output = io.BytesIO()
    document.save(output)
    return output.getvalue()


def create_pdf(title, subtitle, prepared_by, content):
    output = io.BytesIO()

    pdf = SimpleDocTemplate(
        output,
        pagesize=A4,
        rightMargin=22 * mm,
        leftMargin=22 * mm,
        topMargin=22 * mm,
        bottomMargin=22 * mm,
    )

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "DocumentTitle",
        parent=styles["Title"],
        alignment=TA_CENTER,
        textColor=colors.HexColor("#17365D"),
        spaceAfter=14,
    )

    story = [Paragraph(html.escape(title), title_style)]

    if subtitle.strip():
        story.append(
            Paragraph(
                html.escape(subtitle),
                styles["Heading2"],
            )
        )
        story.append(Spacer(1, 8))

    if prepared_by.strip():
        story.append(
            Paragraph(
                "<b>Prepared by:</b> "
                + html.escape(prepared_by),
                styles["Normal"],
            )
        )
        story.append(Spacer(1, 12))

    for block in content.split("\n\n"):
        if block.strip():
            safe_text = html.escape(block.strip())
            safe_text = safe_text.replace("\n", "<br/>")
            story.append(
                Paragraph(safe_text, styles["BodyText"])
            )
            story.append(Spacer(1, 10))

    pdf.build(story)
    return output.getvalue()


st.title("ClearDraft")
st.subheader("Document Generator")

st.write(
    "Create professional documents and download them "
    "as Microsoft Word or PDF files."
)

with st.form("document_form"):
    title = st.text_input(
        "Document title",
        value="My Document",
    )

    subtitle = st.text_input(
        "Subtitle (optional)",
    )

    prepared_by = st.text_input(
        "Prepared by (optional)",
    )

    content = st.text_area(
        "Document content",
        height=300,
        placeholder=(
            "Write or paste your document content here. "
            "Leave a blank line between paragraphs."
        ),
    )

    submitted = st.form_submit_button(
        "Generate documents",
        type="primary",
    )

if submitted:
    if not title.strip():
        st.error("Please enter a document title.")
    elif not content.strip():
        st.error("Please enter some document content.")
    else:
        try:
            st.session_state["word_file"] = create_word(
                title, subtitle, prepared_by, content
            )
            st.session_state["pdf_file"] = create_pdf(
                title, subtitle, prepared_by, content
            )
            st.session_state["document_title"] = title.strip()
            st.success("Your documents are ready to download!")

        except Exception as error:
            st.error(
                "The documents could not be generated. "
                "Please try again."
            )
            st.exception(error)

if "word_file" in st.session_state:
    safe_name = re.sub(
        r"[^A-Za-z0-9_-]+",
        "_",
        st.session_state["document_title"],
    ).strip("_") or "document"

    st.download_button(
        "Download Word document (.docx)",
        data=st.session_state["word_file"],
        file_name=f"{safe_name}.docx",
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "wordprocessingml.document"
        ),
        use_container_width=True,
    )

    st.download_button(
        "Download PDF document",
        data=st.session_state["pdf_file"],
        file_name=f"{safe_name}.pdf",
        mime="application/pdf",
        use_container_width=True,
    )

st.divider()
st.caption("ClearDraft — simple, practical document creation.")
