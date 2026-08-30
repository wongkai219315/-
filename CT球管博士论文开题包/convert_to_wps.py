#!/usr/bin/env python3
"""Convert markdown files to WPS-compatible docx/pptx formats."""

import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, Cm
from docx.oxml.ns import qn
from pptx import Presentation
from pptx.util import Inches, Pt as PptPt

BASE = Path(__file__).resolve().parent
WPS_DIR = BASE / "WPS格式"
MD_TO_DOCX = [
    ("01_论文题目与摘要框架.md", "01_论文题目与摘要框架.docx"),
    ("02_智束科技合作说明.md", "02_智束科技合作说明.docx"),
    ("03_第1章绪论初稿.md", "03_第1章绪论初稿.docx"),
    ("04_中期检查PPT大纲.md", "04_中期检查PPT大纲.docx"),
    ("README.md", "使用说明.docx"),
]


def set_doc_defaults(doc: Document) -> None:
    style = doc.styles["Normal"]
    style.font.name = "宋体"
    style.font.size = Pt(12)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    for level in range(1, 4):
        hs = doc.styles[f"Heading {level}"]
        hs.font.name = "黑体"
        hs._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")


def add_rich_text(paragraph, text: str) -> None:
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if part.startswith("**") and part.endswith("**"):
            run = paragraph.add_run(part[2:-2])
            run.bold = True
        else:
            paragraph.add_run(part)


def parse_table_row(line: str) -> list[str]:
    line = line.strip().strip("|")
    return [c.strip() for c in line.split("|")]


def is_table_sep(line: str) -> bool:
    return bool(re.match(r"^\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)+\|?\s*$", line.strip()))


def md_to_docx(md_path: Path, docx_path: Path) -> None:
    doc = Document()
    set_doc_defaults(doc)
    section = doc.sections[0]
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)

    lines = md_path.read_text(encoding="utf-8").splitlines()
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            i += 1
            continue
        if stripped in ("---", "***"):
            i += 1
            continue
        if stripped.startswith("# "):
            doc.add_heading(stripped[2:].strip(), level=1)
            i += 1
            continue
        if stripped.startswith("## "):
            doc.add_heading(stripped[3:].strip(), level=2)
            i += 1
            continue
        if stripped.startswith("### "):
            doc.add_heading(stripped[4:].strip(), level=3)
            i += 1
            continue
        if stripped.startswith("> "):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.74)
            add_rich_text(p, stripped[2:])
            i += 1
            continue
        if stripped.startswith("|") and i + 1 < len(lines) and is_table_sep(lines[i + 1]):
            headers = parse_table_row(stripped)
            i += 2
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(parse_table_row(lines[i]))
                i += 1
            table = doc.add_table(rows=1 + len(rows), cols=len(headers))
            table.style = "Table Grid"
            for j, h in enumerate(headers):
                table.rows[0].cells[j].text = h
            for r_idx, row in enumerate(rows):
                for c_idx, cell in enumerate(row[: len(headers)]):
                    table.rows[r_idx + 1].cells[c_idx].text = cell
            doc.add_paragraph()
            continue
        if stripped.startswith("- ") or stripped.startswith("* "):
            p = doc.add_paragraph(style="List Bullet")
            add_rich_text(p, stripped[2:])
            i += 1
            continue
        m = re.match(r"^(\d+)\.\s+(.*)", stripped)
        if m:
            p = doc.add_paragraph(style="List Number")
            add_rich_text(p, m.group(2))
            i += 1
            continue
        if stripped.startswith("```"):
            i += 1
            code_lines = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            if i < len(lines):
                i += 1
            p = doc.add_paragraph("\n".join(code_lines))
            p.paragraph_format.left_indent = Cm(0.74)
            for run in p.runs:
                run.font.name = "Courier New"
                run.font.size = Pt(10)
            continue

        p = doc.add_paragraph()
        add_rich_text(p, stripped)
        i += 1

    doc.save(docx_path)


def md_to_pptx(md_path: Path, pptx_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    content = md_path.read_text(encoding="utf-8")
    blocks = re.split(r"\n---\n", content)

    for block in blocks:
        block = block.strip()
        if not block:
            continue

        lines = block.splitlines()
        title = ""
        body_lines = []
        for line in lines:
            m = re.match(r"^##\s*第\s*\d+\s*页\s*\|\s*(.+)$", line.strip())
            if m:
                title = m.group(1).strip()
            elif line.startswith("# ") and not title:
                title = line[2:].strip()
            elif line.startswith(">") or line.startswith("## 附"):
                continue
            elif line.strip().startswith("## 附"):
                break
            else:
                body_lines.append(line)

        if not title and not body_lines:
            continue

        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = title or "内容"
        tf = slide.placeholders[1].text_frame
        tf.clear()

        first = True
        for line in body_lines:
            s = line.strip()
            if not s or s.startswith("**配图建议"):
                continue
            if s.startswith("|") or is_table_sep(s):
                continue
            if s.startswith("#"):
                continue

            text = re.sub(r"\*\*(.+?)\*\*", r"\1", s)
            text = re.sub(r"^[-*]\s+", "• ", text)
            text = re.sub(r"^\d+\.\s+", "", text)

            if first:
                tf.text = text
                first = False
            else:
                p = tf.add_paragraph()
                p.text = text
                p.level = 0
                p.font.size = PptPt(18)

    prs.save(pptx_path)


def main() -> None:
    WPS_DIR.mkdir(exist_ok=True)

    for md_name, docx_name in MD_TO_DOCX:
        md_path = BASE / md_name
        if md_path.exists():
            out = WPS_DIR / docx_name
            md_to_docx(md_path, out)
            print(f"Created: {out.name}")

    ppt_src = BASE / "04_中期检查PPT大纲.md"
    if ppt_src.exists():
        ppt_out = WPS_DIR / "04_中期检查PPT.pptx"
        md_to_pptx(ppt_src, ppt_out)
        print(f"Created: {ppt_out.name}")

    # Copy xlsx to WPS folder (WPS Spreadsheets opens xlsx natively)
    import shutil
    xlsx_src = BASE / "CT_Tube_Failure_Database_v1.xlsx"
    if xlsx_src.exists():
        shutil.copy2(xlsx_src, WPS_DIR / "CT_Tube_Failure_Database_v1.xlsx")
        print("Copied: CT_Tube_Failure_Database_v1.xlsx")

    print(f"\nAll WPS files in: {WPS_DIR}")


if __name__ == "__main__":
    main()
