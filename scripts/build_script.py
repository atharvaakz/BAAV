"""Presenter script: slide titles, on-slide read-aloud text and speaker notes, in order, with timing guide."""
import pathlib
from pptx import Presentation
from docx import Document
from docx.shared import Pt, RGBColor

ROOT = pathlib.Path(__file__).resolve().parents[1]
prs = Presentation(ROOT / "reports/ProjectBaav_Group27_Presentation.pptx")
doc = Document()
st = doc.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(11)
doc.add_heading("Presenter script — Group 27", 0)
doc.add_paragraph("Main deck: slides 1–21. Slides 22 onward are an appendix, shown only if a question needs more detail. "
                  "Suggested split: one presenter takes slides 1–10 (question, sources, value drivers, strategy, accounts, ratios), the other slides 11–21 (beta, WACC, growth, DCF, cross-checks, conclusion, hypotheses).")
for i, s in enumerate(prs.slides, 1):
    texts = [sh.text_frame.text.strip() for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    title = next((t for t in texts if len(t) > 15 and not t[:1].isdigit() and "Workbook" not in t and t.upper() != t), texts[0] if texts else "")
    if i == 22:
        doc.add_page_break(); doc.add_heading("Appendix slides (for questions only)", 1)
    doc.add_heading(f"Slide {i}: {title}", 2)
    note = s.notes_slide.notes_text_frame.text.strip() if s.has_notes_slide else ""
    if note:
        p = doc.add_paragraph(); r = p.add_run("Say: "); r.bold = True; p.add_run(note)
    panel = [t for t in texts if t.startswith(("WHAT WE DID", "WHAT WE FOUND", "SO WHAT"))]
out = ROOT / "reports/Presenter_Script.docx"
doc.save(out); print("saved", out)
