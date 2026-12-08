"""ATS-friendly Word output that follows a clean one-page CV and cover-letter template.

ATS rules kept here: one column, no tables, text boxes, images or header/footer content;
standard section headings; real text bullets; contact details in the document body;
dates aligned with a right tab stop (still read as plain text by parsers).

CV markdown accepted by cv_markdown_to_docx:
    # Name
    ### Professional title line (optional, mirrors the JD title)
    contact line(s)
    ## SECTION
    plain paragraph
    - bullet, optionally starting with **Label:**
    **Entry title | Place** | 05/2023 – 06/2024      (last " | " part is right-aligned)
"""

import os
import re
from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT  # noqa: F401  (kept for callers)
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BLUE = RGBColor(0x1F, 0x3A, 0x68)   # name and headings, as in the template
CV_FONT = "Calibri"
LETTER_HEAD_FONT = "Book Antiqua"
LETTER_FONT = "Arial"

# Contact lines printed under the date in the cover letter. Set AUTOBOT_CONTACT_LINES in .env,
# separated by " ; ", e.g. "Phone: +358 40 000 0000 ; Email: you@example.com ; LinkedIn: ..."
LETTER_CONTACT = [c.strip() for c in os.getenv(
    "AUTOBOT_CONTACT_LINES",
    "Phone: +000 00 000 0000 ; Email: your.name@example.com ; LinkedIn: https://www.linkedin.com/in/your-profile/",
).split(";") if c.strip()]
DEFAULT_NAME = os.getenv("AUTOBOT_CANDIDATE_NAME", "").strip() or "Your Name"

_DATE = re.compile(r"(\d{4}|present|expected|now)", re.I)


def _doc(font: str, size: float, margins_cm: float) -> Document:
    d = Document()
    st = d.styles["Normal"]
    st.font.name = font
    st.font.size = Pt(size)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), font)
    st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.space_before = Pt(0)
    for s in d.sections:
        s.page_height, s.page_width = Cm(29.7), Cm(21.0)
        s.left_margin = s.right_margin = Cm(margins_cm)
        s.top_margin = s.bottom_margin = Cm(margins_cm)
    return d


def _runs(p, text: str, bold_all: bool = False, size: float | None = None, color=None) -> None:
    for i, part in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        if not part:
            continue
        r = p.add_run(part)
        r.bold = bold_all or i % 2 == 1
        if size:
            r.font.size = Pt(size)
        if color is not None:
            r.font.color.rgb = color


def _bottom_border(p) -> None:
    ppr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    for k, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "1"), ("w:color", "1F3A68")):
        b.set(qn(k), v)
    bdr.append(b)
    ppr.append(bdr)


def _right_tab(p, section) -> None:
    width = section.page_width - section.left_margin - section.right_margin
    p.paragraph_format.tab_stops.add_tab_stop(width, WD_TAB_ALIGNMENT.RIGHT)


def cv_markdown_to_docx(md: str, path: Path) -> None:
    d = _doc(CV_FONT, 10, 1.27)
    sec = d.sections[0]
    in_header = False
    for raw in md.splitlines():
        line = raw.strip()
        if not line:
            continue
        if line.startswith("# "):
            p = d.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _runs(p, line[2:], bold_all=True, size=20, color=BLUE)
            p.paragraph_format.space_after = Pt(2)
            in_header = True
        elif line.startswith("### ") and in_header:
            # professional title line under the name, mirroring the JD title
            p = d.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _runs(p, line[4:], bold_all=True, size=11, color=BLUE)
            p.paragraph_format.space_after = Pt(2)
        elif line.startswith("## "):
            in_header = False
            p = d.add_paragraph()
            _runs(p, line[3:].upper(), bold_all=True, size=11, color=BLUE)
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(3)
            _bottom_border(p)
        elif in_header:
            p = d.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _runs(p, line, size=9)
        elif line.startswith(("- ", "* ", "• ")):
            p = d.add_paragraph(style="List Bullet")
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(0)
            _runs(p, line[2:])
        elif line.startswith("**"):
            parts = [x.strip() for x in line.replace("**", "").split(" | ")]
            right = parts.pop() if len(parts) > 1 and _DATE.search(parts[-1]) else ""
            p = d.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.keep_with_next = True
            _right_tab(p, sec)
            r = p.add_run(" | ".join(parts))
            r.bold = True
            if right:
                p.add_run("\t" + right)
        else:
            p = d.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            _runs(p, line)
    d.core_properties.author = DEFAULT_NAME
    path.parent.mkdir(parents=True, exist_ok=True)
    d.save(path)


def letter_to_docx(text: str, path: Path, role: str, name: str = DEFAULT_NAME, when: date | None = None,
                   contact: list[str] | None = None) -> None:
    d = _doc(LETTER_FONT, 11, 2.2)
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(name.upper())
    r.bold, r.font.name, r.font.size = True, LETTER_HEAD_FONT, Pt(24)
    r.font._element.rPr.rFonts.set(qn("w:ascii"), LETTER_HEAD_FONT)
    r.font._element.rPr.rFonts.set(qn("w:hAnsi"), LETTER_HEAD_FONT)
    _spacing(r, 60)
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(role)
    r.font.size = Pt(12)
    _spacing(r, 30)
    p.paragraph_format.space_after = Pt(20)

    when = when or date.today()
    d.add_paragraph(f"{when:%B} {when.day}, {when.year}").paragraph_format.space_after = Pt(11)
    for i, c in enumerate(contact or LETTER_CONTACT):
        q = d.add_paragraph(c)
        if i == len(contact or LETTER_CONTACT) - 1:
            q.paragraph_format.space_after = Pt(11)

    for block in [b.strip() for b in re.split(r"\n\s*\n", text.strip()) if b.strip()]:
        q = d.add_paragraph(block.replace("\n", " ") if not block.lower().startswith(("best", "kind")) else "")
        if block.lower().startswith(("best regards", "kind regards", "sincerely")):
            q.text = ""
            q.add_run(block.split("\n")[0].strip())
            q.paragraph_format.space_after = Pt(11)
            sig = "\n".join(block.split("\n")[1:]).strip() or name
            d.add_paragraph(sig)
            continue
        q.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        q.paragraph_format.space_after = Pt(9)
        q.paragraph_format.line_spacing = 1.15
    d.core_properties.author = name
    path.parent.mkdir(parents=True, exist_ok=True)
    d.save(path)


def _spacing(run, twentieths: int) -> None:
    rpr = run._element.get_or_add_rPr()
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:val"), str(twentieths))
    rpr.append(sp)


# ---------- one-page check ----------

_SOFFICE_CANDIDATES = (
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
)


def find_soffice() -> str | None:
    """LibreOffice's command-line binary, or None if it is not installed."""
    import shutil

    configured = os.getenv("AUTOBOT_SOFFICE", "").strip()
    if configured:
        return configured if Path(configured).exists() else shutil.which(configured)
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    return next((c for c in _SOFFICE_CANDIDATES if Path(c).exists()), None)


def page_count(docx_path: Path, timeout: int = 120) -> int | None:
    """Pages the .docx fills when printed, measured by converting it to PDF with LibreOffice.
    Returns None when LibreOffice is missing or the conversion fails."""
    import subprocess
    import tempfile

    from pypdf import PdfReader

    soffice = find_soffice()
    if not soffice:
        return None
    docx_path = Path(docx_path)
    with tempfile.TemporaryDirectory() as tmp:
        profile = Path(tmp, "profile").as_uri()  # own profile, so an open LibreOffice doesn't block it
        try:
            subprocess.run(
                [soffice, f"-env:UserInstallation={profile}", "--headless", "--convert-to", "pdf",
                 "--outdir", tmp, str(docx_path)],
                capture_output=True, timeout=timeout, check=False,
            )
        except (OSError, subprocess.TimeoutExpired):
            return None
        pdf = Path(tmp, docx_path.stem + ".pdf")
        if not pdf.exists():
            return None
        return len(PdfReader(pdf).pages)
