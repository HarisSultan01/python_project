import re
from flask import Flask, render_template, request, send_file, flash, redirect
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, ns
import io
import os

app = Flask(__name__)
app.secret_key = "supersecretkey"

UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "outputs"

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# -----------------------------
# Function: Intelligent DOCX formatting
# -----------------------------
def format_docx(input_file):
    try:
        doc = Document(input_file)
    except Exception:
        raise ValueError("The uploaded file is not a valid DOCX file.")

    chapter_pattern = re.compile(r'^\s*Chapter\s+\d+[:.]', re.IGNORECASE)

    for para in doc.paragraphs:
        text = para.text.strip()
        style = para.style.name

        # Remove hard line breaks
        clean_text = text.replace("\n", " ").replace("\r", "")
        if clean_text != text:
            for _ in range(len(para.runs)):
                para.runs[0]._element.getparent().remove(para.runs[0]._element)
            para.add_run(clean_text)

        # -----------------------------
        # Intelligent Heading 1 for Chapter X:
        # -----------------------------
        if chapter_pattern.match(clean_text):
            for run in para.runs:
                run.font.size = Pt(16)
                run.bold = True
                run.font.name = "Times New Roman"
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        # Standard Headings
        elif style == "Heading 1":
            for run in para.runs:
                run.font.size = Pt(16)
                run.bold = True
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        elif style == "Heading 2":
            for run in para.runs:
                run.font.size = Pt(14)
                run.bold = True
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        elif style == "Heading 3":
            for run in para.runs:
                run.font.size = Pt(12)
                run.bold = True
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        else:
            # Normalize other text: size 12, not bold
            for run in para.runs:
                run.font.size = Pt(12)
                run.bold = False
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Footer: Roman page numbers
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
        file = request.files.get("docx")

        # Validate file
        if not file or not file.filename.lower().endswith(".docx"):
            flash("Error: Please upload a valid DOCX file.")
            return redirect(request.url)

        filename = file.filename.replace(" ", "_")
        formatted_filename = f"formatted_{filename}"

        try:
            doc = format_docx(file)
        except ValueError as e:
            flash(str(e))
            return redirect(request.url)

        # Save to in-memory file
        file_stream = io.BytesIO()
        doc.save(file_stream)
        file_stream.seek(0)

        return send_file(
            file_stream,
            as_attachment=True,
            download_name=formatted_filename,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

    return render_template("index.html")


# -----------------------------
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
