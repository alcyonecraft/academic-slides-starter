"""Starter 4-slide pure-white 16:9 academic deck builder (MIT Licensed)."""

from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

INK = RGBColor(0x22, 0x22, 0x22)
MUTED = RGBColor(0x59, 0x59, 0x59)
RULE = RGBColor(0xC8, 0xC8, 0xCE)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def build_starter() -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    slides = [
        ("Cover", "Multi-Cohort Validation of Biomarker Signature X", ["Presenter Name  |  Department of Computational Medicine  |  2026"]),
        ("01 Background", "Clinical & Methodological Gap", [
            "Standard clinical staging explains limited variance (AUROC 0.68-0.72).",
            "Full-dataset scaling prior to CV leaks test-fold distributions.",
            "Objective: validate a locked signature across independent sites.",
        ]),
        ("02 Results", "Primary External Validation Findings", [
            "AUROC improved from 0.768 to 0.914 on Cohort B (DeLong P < 0.001).",
            "External calibration slope = 0.96 (95% CI 0.88-1.04).",
        ]),
        ("03 Conclusions", "Summary & Prospective Scope", [
            "Locked signature generalizes across two retrospective external cohorts.",
            "Prospective multi-center validation is required prior to deployment.",
        ]),
    ]
    total = len(slides)
    for idx, (sec, title, bullets) in enumerate(slides, start=1):
        s = prs.slides.add_slide(blank)
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = WHITE
        if idx == 1:
            tb = s.shapes.add_textbox(Inches(0.9), Inches(2.2), Inches(11.5), Inches(2.4))
            tf = tb.text_frame
            tf.word_wrap = True
            r = tf.paragraphs[0].add_run()
            r.text = title
            r.font.name = "Arial"
            r.font.bold = True
            r.font.size = Pt(30)
            r.font.color.rgb = INK
            p2 = tf.add_paragraph()
            p2.space_before = Pt(18)
            r2 = p2.add_run()
            r2.text = bullets[0]
            r2.font.name = "Times New Roman"
            r2.font.size = Pt(15)
            r2.font.color.rgb = MUTED
            continue
        hdr = s.shapes.add_textbox(Inches(0.65), Inches(0.24), Inches(12.0), Inches(0.32)).text_frame.paragraphs[0].add_run()
        hdr.text = f"{sec}   |   {slides[0][1]}"
        hdr.font.name = "Arial"
        hdr.font.size = Pt(10.5)
        hdr.font.color.rgb = MUTED

        tbox = s.shapes.add_textbox(Inches(0.65), Inches(0.68), Inches(12.0), Inches(0.55)).text_frame.paragraphs[0].add_run()
        tbox.text = title
        tbox.font.name = "Arial"
        tbox.font.bold = True
        tbox.font.size = Pt(22)
        tbox.font.color.rgb = INK

        body = s.shapes.add_textbox(Inches(0.85), Inches(1.6), Inches(11.4), Inches(4.5)).text_frame
        body.word_wrap = True
        for b_i, text in enumerate(bullets):
            p = body.paragraphs[0] if b_i == 0 else body.add_paragraph()
            p.space_after = Pt(12)
            rb = p.add_run()
            rb.text = f"•  {text}"
            rb.font.name = "Arial"
            rb.font.size = Pt(16)
            rb.font.color.rgb = INK

        fp = s.shapes.add_textbox(Inches(0.65), Inches(7.0), Inches(12.0), Inches(0.3)).text_frame.paragraphs[0]
        fp.alignment = PP_ALIGN.RIGHT
        rf = fp.add_run()
        rf.text = f"{idx} / {total}"
        rf.font.name = "Times New Roman"
        rf.font.size = Pt(10.5)
        rf.font.color.rgb = MUTED

    out = Path(__file__).resolve().parent / "examples" / "starter_deck.pptx"
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)
    print("Wrote:", out)


if __name__ == "__main__":
    build_starter()
