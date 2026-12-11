st.set_page_config(page_title="ClearDraft", page_icon="📝")
st.title("ClearDraft")
st.subheader("Professional Document Generator")
st.write("Create a Word document and PDF from your information.")

title = st.text_input("Document title", "My Document")
subtitle = st.text_input("Subtitle (optional)")
prepared_by = st.text_input("Prepared by (optional)")
content = st.text_area("Document content", height=250,
placeholder="Write your document here...")

def make_word(title, subtitle, prepared_by, content):
doc = Document()
doc.add_heading(title or "My Document", 0)
if subtitle:
doc.add_paragraph(subtitle)
if prepared_by:
doc.add_paragraph("Prepared by: " + prepared_by)
for paragraph in content.splitlines():
if paragraph.strip():
doc.add_paragraph(paragraph)
output = io.BytesIO()
doc.save(output)
return output.getvalue()

def make_pdf(title, subtitle, prepared_by, content):
output = io.BytesIO()
pdf = SimpleDocTemplate(
output, pagesize=A4,
rightMargin=20*mm, leftMargin=20*mm,
topMargin=20*mm, bottomMargin=20*mm
)
styles = getSampleStyleSheet()
story = [Paragraph(escape(title or "My Document"), styles["Title"])]
if subtitle:
story.append(Paragraph(escape(subtitle), styles["Normal"]))
story.append(Spacer(1, 10))
if prepared_by:
story.append(Paragraph(
escape("Prepared by: " + prepared_by), styles["Normal"]))
story.append(Spacer(1, 10))
for paragraph in content.splitlines():
if paragraph.strip():
story.append(Paragraph(
escape(paragraph), styles["BodyText"]))
story.append(Spacer(1, 6))
pdf.build(story)
return output.getvalue()

if st.button("Generate my documents"):
if not title.strip() or not content.strip():
st.error("Please enter a title and some document content.")
else:
try:
word_file = make_word(title, subtitle, prepared_by, content)
pdf_file = make_pdf(title, subtitle, prepared_by, content)

# Basic structural checks
reopened = Document(io.BytesIO(word_file))
word_ok = bool(reopened.paragraphs)
pdf_ok = pdf_file.startswith(b"%PDF")

st.subheader("File checks")
st.write("Word file check:", "PASS" if word_ok else "CHECK")
st.write("PDF file check:", "PASS" if pdf_ok else "CHECK")
st.caption("These checks do not guarantee perfect page layout.")

st.download_button(
"Download Word document",
data=word_file,
file_name="cleardraft_document.docx",
mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
)
st.download_button(
"Download PDF",
data=pdf_file,
file_name="cleardraft_document.pdf",
mime="application/pdf"
)
except Exception as error:
st.error("Document generation failed.")
st.exception(error)

st.caption("Prototype version — review documents before using them.")