
import io
import re
import html

import streamlit as st
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    ListFlowable,
    ListItem,
)

NAVY = RGBColor(23, 54, 93)
PDF_NAVY = colors.HexColor("#17365D")


st.set_page_config(
    page_title="ClearDraft Document Generator",
    page_icon="📄",
    layout="centered",
)


def parse_content(content):
    blocks = []
    paragraph_lines = []
    bullet_items = []

    def flush_paragraph():
        nonlocal paragraph_lines
        if paragraph_lines:
            blocks.append(("paragraph", "\n".join(paragraph_lines)))
            paragraph_lines = []

    def flush_bullets():
        nonlocal bullet_items
        if bullet_items:
            blocks.append(("bullets", bullet_items[:]))
            bullet_items = []

    for line in content.splitlines():
        text = line.strip()

        if not text:
            flush_paragraph()
            flush_bullets()

        elif text.startswith("# "):
            flush_paragraph()
            flush_bullets()
            blocks.append(("heading", text[2:].strip()))

        elif text.startswith("## "):
            flush_paragraph()
            flush_bullets()
            blocks.append(("subheading", text[3:].strip()))

        elif text.startswith("- "):
            flush_paragraph()
            bullet_items.append(text[2:].strip())

        else:
            flush_bullets()
            paragraph_lines.append(text)

    flush_paragraph()
    flush_bullets()

    return blocks


def create_word(title, subtitle, prepared_by, content):
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)

    heading = document.add_paragraph()
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    heading.paragraph_format.space_after = Pt(18)

    run = heading.add_run(title)
    run.bold = True
    run.font.name = "Arial"
    run.font.size = Pt(26)
    run.font.color.rgb = NAVY
    run.font.underline = False

    if subtitle.strip():
        sub = document.add_paragraph()
        sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        sub.paragraph_format.space_after = Pt(14)

        sub_run = sub.add_run(subtitle.strip())
        sub_run.font.name = "Arial"
        sub_run.font.size = Pt(13)
        sub_run.font.color.rgb = NAVY
        sub_run.font.underline = False

    if prepared_by.strip():
        p = document.add_paragraph()
        p.paragraph_format.space_after = Pt(12)
        label = p.add_run("Prepared by: ")
        label.bold = True
        p.add_run(prepared_by.strip())

    for kind, value in parse_content(content):
        if kind == "heading":
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(value)
            r.bold = True
            r.font.name = "Arial"
            r.font.size = Pt(16)
            r.font.color.rgb = NAVY
            r.font.underline = False

        elif kind == "subheading":
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(value)
            r.bold = True
            r.font.name = "Arial"
            r.font.size = Pt(12)
            r.font.color.rgb = NAVY
            r.font.underline = False

        elif kind == "bullets":
            for item in value:
                p = document.add_paragraph(style="List Bullet")
                p.paragraph_format.space_after = Pt(3)
                p.add_run(item)

        else:
            p = document.add_paragraph(value)
            p.paragraph_format.space_after = Pt(8)
            p.paragraph_format.line_spacing = 1.15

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
        "ClearDraftTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=26,
        leading=32,
        alignment=TA_CENTER,
        textColor=PDF_NAVY,
        spaceAfter=18,
    )

    subtitle_style = ParagraphStyle(
        "ClearDraftSubtitle",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=13,
        leading=18,
        alignment=TA_CENTER,
        textColor=PDF_NAVY,
        spaceAfter=14,
    )

    heading_style = ParagraphStyle(
        "ClearDraftHeading",
        parent=styles["Heading1"],
        fontName="Helvetica-Bold",
        fontSize=16,
        leading=20,
        textColor=PDF_NAVY,
        spaceBefore=12,
        spaceAfter=5,
    )

    subheading_style = ParagraphStyle(
        "ClearDraftSubheading",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=12,
        leading=16,
        textColor=PDF_NAVY,
        spaceBefore=8,
        spaceAfter=4,
    )

    body_style = ParagraphStyle(
        "ClearDraftBody",
        parent=styles["BodyText"],
        fontName="Helvetica",
        fontSize=10,
        leading=14,
        spaceAfter=8,
    )

    story = [Paragraph(html.escape(title), title_style)]

    if subtitle.strip():
        story.append(
            Paragraph(html.escape(subtitle.strip()), subtitle_style)
        )

    if prepared_by.strip():
        story.append(
            Paragraph(
                "<b>Prepared by:</b> "
                + html.escape(prepared_by.strip()),
                body_style,
            )
        )
        story.append(Spacer(1, 8))

    for kind, value in parse_content(content):
        if kind == "heading":
            story.append(
                Paragraph(html.escape(value), heading_style)
            )

        elif kind == "subheading":
            story.append(
                Paragraph(html.escape(value), subheading_style)
            )

        elif kind == "bullets":
            items = [
                ListItem(
                    Paragraph(html.escape(item), body_style),
                    leftIndent=12,
                )
                for item in value
            ]
            story.append(
                ListFlowable(
                    items,
                    bulletType="bullet",
                    leftIndent=20,
                    bulletFontName="Helvetica",
                    bulletFontSize=8,
                    spaceAfter=8,
                )
            )

        else:
            safe_text = html.escape(value).replace("\n", "<br/>")
            story.append(Paragraph(safe_text, body_style))

    pdf.build(story)
    return output.getvalue()


st.title("ClearDraft")
st.subheader("Professional Document Generator")

st.write(
    "Create structured documents and download them "
    "as Microsoft Word or PDF files."
)

with st.expander("How to format your document"):
    st.markdown(
        """
        - Start a main section heading with `# `
        - Start a smaller heading with `## `
        - Start each bullet point with `- `
        - Leave a blank line between paragraphs or sections.
        - Ordinary text becomes a readable paragraph.
        """
    )

with st.form("document_form"):
    title = st.text_input(
        "Document title",
        value="My Document",
    )
    subtitle = st.text_input("Subtitle (optional)")
    prepared_by = st.text_input("Prepared by (optional)")

    content = st.text_area(
        "Document content",
        height=320,
        placeholder=(
            "# Introduction\n"
            "Write your opening paragraph here.\n\n"
            "## Key points\n"
            "- First point\n"
            "- Second point\n\n"
            "# Conclusion\n"
            "Write your closing paragraph here."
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

        except Exception:
            st.error(
                "The documents could not be generated. "
                "Please try again."
            )
            st.exception(Exception("Document generation failed."))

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
st.caption(
    "ClearDraft — simple, practical document creation."
)
