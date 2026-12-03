"""Convert a Markdown peer-review report to a clean academic Word (.docx) file.

Protects statistical significance stars (*, **, ***) immediately following digits
from being consumed as Markdown emphasis, converts inline LaTeX to Unicode, and
verifies zero leftover raw markup.

Usage:
    python md_to_docx.py <input.md> <output.docx>
"""
import re
import sys
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


def clean_latex(s: str) -> str:
    repl = [
        (r"\\lambda_t", "λₜ"),
        (r"\\lambda", "λ"),
        (r"\\delta", "δ"),
        (r"\\rho", "ρ"),
        (r"\\varphi", "φ"),
        (r"\\phi/\\Phi", "φ/Φ"),
        (r"\\phi", "φ"),
        (r"\\xi", "ξ"),
        (r"\\beta", "β"),
        (r"\\theta_1", "θ₁"),
        (r"\\theta_2", "θ₂"),
        (r"\\omega_{\\min}", "ω_min"),
        (r"\\Delta", "Δ"),
        (r"\\approx", "≈"),
        (r"\\times", "×"),
        (r"\\cdot", "·"),
        (r"\\to", "→"),
        (r"\\ge", "≥"),
        (r"\\le", "≤"),
        (r"\\ln", "ln"),
        (r"\\%", "%"),
        (r"\\text\{Pseudo \} R\^2", "Pseudo R²"),
        (r"\\text\{([^}]+)\}", r"\1"),
        (r"R\^2", "R²"),
        (r"t\^2", "t²"),
        (r"1/d\^2", "1/d²"),
        (r"d_\{ij\}\^2", "d_ij²"),
        (r"d_\{ij\}", "d_ij"),
        (r"\|z\|", "|z|"),
        (r"\^\{\*\*\*\}", "***"),
        (r"\^\{\*\*\}", "**"),
    ]

    def sub_math(m):
        inner = m.group(1)
        for pat, rep in repl:
            inner = re.sub(pat, rep, inner)
        return inner.replace("{", "").replace("}", "")

    s = re.sub(r"\$([^$]+)\$", sub_math, s)
    return s.replace("`", "")


def add_formatted_runs(p, text, base_size=10.5, base_color=RGBColor(0x1F, 0x23, 0x28)):
    star3, star2, star1 = "\uE003", "\uE002", "\uE001"
    safe = re.sub(r"(?<=\d)\*\*\*", star3, text)
    safe = re.sub(r"(?<=\d)\*\*", star2, safe)
    safe = re.sub(r"(?<=\d)\*", star1, safe)

    def restore(s):
        return s.replace(star3, "***").replace(star2, "**").replace(star1, "*")

    for tok in re.split(r"(\*\*[^*]+\*\*|\*[^*\s][^*]*\*)", safe):
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(restore(tok[2:-2]))
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(restore(tok[1:-1]))
            r.italic = True
        else:
            r = p.add_run(restore(tok))
        r.font.name = "Times New Roman"
        r._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def convert(md_path: str, docx_path: str):
    with open(md_path, "r", encoding="utf-8") as f:
        lines = f.read().splitlines()

    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Cm(2.4)
        sec.bottom_margin = Cm(2.4)
        sec.left_margin = Cm(2.6)
        sec.right_margin = Cm(2.6)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(10.5)

    for raw in lines:
        line = raw.strip()
        if not line or line == "---":
            continue
        if line.startswith("# "):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(12)
            r = p.add_run(clean_latex(line[2:].strip()))
            r.bold = True
            r.font.name = "Times New Roman"
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
            r.font.size = Pt(16)
            r.font.color.rgb = RGBColor(0x14, 0x14, 0x14)
        elif line.startswith("## "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(14)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(clean_latex(line[3:].strip()))
            r.bold = True
            r.font.name = "Times New Roman"
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
            r.font.size = Pt(13)
            r.font.color.rgb = RGBColor(0x14, 0x14, 0x14)
        elif line.startswith("### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(clean_latex(line[4:].strip()))
            r.bold = True
            r.font.name = "Times New Roman"
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
            r.font.size = Pt(11.5)
            r.font.color.rgb = RGBColor(0x14, 0x14, 0x14)
        elif line.startswith(">"):
            txt = clean_latex(line.lstrip(">").strip())
            if not txt:
                continue
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.6)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.35
            add_formatted_runs(p, txt, base_size=10, base_color=RGBColor(0x33, 0x41, 0x55))
        elif re.match(r"^\d+\.\s+", line):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.4
            add_formatted_runs(p, clean_latex(line), base_size=10.5)
        else:
            txt = clean_latex(line)
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(5)
            p.paragraph_format.line_spacing = 1.4
            if not txt.startswith("原文位置："):
                p.paragraph_format.first_line_indent = Cm(0.74)
            else:
                p.paragraph_format.space_after = Pt(3)
            add_formatted_runs(p, txt, base_size=10.5)

    doc.save(docx_path)
    bad = [p.text for p in doc.paragraphs if "$" in p.text or "\\" in p.text or "`" in p.text]
    print(f"OK: {docx_path} ({len(doc.paragraphs)} paragraphs) | Leftover raw markup: {len(bad)}")
    for b in bad[:5]:
        print("  BAD:", b[:160])
    if bad:
        sys.exit(2)


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python md_to_docx.py <input.md> <output.docx>")
        sys.exit(1)
    convert(sys.argv[1], sys.argv[2])
