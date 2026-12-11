"""Convert between the editor's document model and Word .docx files."""

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

from model import DEFAULT_FORMAT, Paragraph, Run, normalize_format

TO_DOCX_ALIGN = {
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
}

FROM_DOCX_ALIGN = {
    WD_ALIGN_PARAGRAPH.CENTER: "center",
    WD_ALIGN_PARAGRAPH.RIGHT: "right",
}


def model_to_docx(model, path):
    doc = Document()
    for para in model:
        p = doc.add_paragraph()
        if para.align in TO_DOCX_ALIGN:
            p.alignment = TO_DOCX_ALIGN[para.align]
        for run in para.runs:
            if not run.text:
                continue
            r = p.add_run(run.text)
            fmt = normalize_format(run.fmt)
            r.bold = fmt["bold"]
            r.italic = fmt["italic"]
            r.underline = fmt["underline"]
            r.font.strike = fmt["strike"]
            r.font.name = fmt["family"]
            r.font.size = Pt(fmt["size"])
            r.font.color.rgb = RGBColor.from_string(fmt["color"].lstrip("#").upper())
    doc.save(path)


def docx_to_model(path):
    doc = Document(path)
    model = []
    for p in doc.paragraphs:
        align = FROM_DOCX_ALIGN.get(p.alignment, "left")
        runs = []
        for r in p.runs:
            fmt = dict(DEFAULT_FORMAT)
            if r.font.name:
                fmt["family"] = r.font.name
            if r.font.size is not None:
                fmt["size"] = int(r.font.size.pt)
            fmt["bold"] = bool(r.bold)
            fmt["italic"] = bool(r.italic)
            fmt["underline"] = bool(r.underline)
            fmt["strike"] = bool(r.font.strike)
            try:
                rgb = r.font.color.rgb
            except Exception:
                rgb = None
            if rgb is not None:
                fmt["color"] = f"#{rgb}"
            runs.append(Run(r.text, fmt))
        model.append(Paragraph(align, runs))
    return model
