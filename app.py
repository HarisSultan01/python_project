from flask import Flask, render_template, request, send_file
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, ns
import io
import os

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "outputs"

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# -----------------------------
# Function: Format DOCX
# -----------------------------
def format_docx(input_file):
    doc = Document(input_file)

    for para in doc.paragraphs:
        style = para.style.name
        for run in para.runs:
            if style == "Heading 1":
                run.font.size = Pt(16)
                run.bold = True
            elif style == "Heading 2":
                run.font.size = Pt(14)
                run.bold = True
            elif style == "Heading 3":
                run.font.size = Pt(12)
                run.bold = True
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        para.paragraph_format.line_spacing = 1.5

    # Footer with Roman page numbers
    section = doc.sections[0]
    footer = section.footer
    if footer.paragraphs:
        p = footer.paragraphs[0]
    else:
        p = footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    run = p.add_run()
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(ns.qn('w:fldCharType'), 'begin')

    instrText = OxmlElement('w:instrText')
    instrText.text = "PAGE \\* ROMAN"

    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(ns.qn('w:fldCharType'), 'end')

    run._r.extend([fldChar1, instrText, fldChar2])

    return doc

# -----------------------------
# Route: Upload & download DOCX
# -----------------------------
@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        file = request.files["docx"]

        # Safe formatted filename
        filename = file.filename.replace(" ", "_")
        formatted_filename = f"formatted_{filename}"

        # Format DOCX
        doc = format_docx(file)

        # Save to in-memory file
        file_stream = io.BytesIO()
        doc.save(file_stream)
        file_stream.seek(0)

        # Trigger browser download
        return send_file(
            file_stream,
            as_attachment=True,
            download_name=formatted_filename,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

    return render_template("index.html")

# -----------------------------
if __name__ == "__main__":
    app.run(debug=True)
