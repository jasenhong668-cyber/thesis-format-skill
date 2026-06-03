from __future__ import annotations

import argparse
import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


H1_RE = re.compile(r"^\s*(\d+)[\s\u3000]+(.+?)\s*$")
H2_RE = re.compile(r"^\s*(\d+\.\d+)[\s\u3000]+(.+?)\s*$")
H3_RE = re.compile(r"^\s*(\d+\.\d+\.\d+)[\s\u3000]+(.+?)\s*$")
H4_RE = re.compile(r"^\s*(\d+\.\d+\.\d+\.\d+)[\s\u3000]+(.+?)\s*$")
FIGURE_CAPTION_RE = re.compile(r"^\s*图\s*\d+(?:\.\d+)*[\s\u3000]+")
TABLE_CAPTION_RE = re.compile(r"^\s*表\s*\d+(?:\.\d+)*[\s\u3000]+")
FORMULA_NO_RE = re.compile(r"^\s*[（(]\d+(?:\.\d+)+[）)]\s*$")
TOC_LINE_RE = re.compile(r".+\t+[IVXLCDMⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ\d]+$")


def set_run_font(run, east_asia: str, ascii_font: str, size_pt: float, bold: bool | None = None) -> None:
    run.font.name = ascii_font
    run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold

    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), east_asia)
    rfonts.set(qn("w:ascii"), ascii_font)
    rfonts.set(qn("w:hAnsi"), ascii_font)


def set_all_runs(paragraph, east_asia: str, ascii_font: str, size_pt: float, bold: bool | None = None) -> None:
    if not paragraph.runs and paragraph.text:
        paragraph.add_run(paragraph.text)
    for run in paragraph.runs:
        set_run_font(run, east_asia, ascii_font, size_pt, bold)


def set_line_spacing(paragraph, multiple: float = 1.5, before_pt: float = 0, after_pt: float = 0) -> None:
    fmt = paragraph.paragraph_format
    fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    fmt.line_spacing = multiple
    fmt.space_before = Pt(before_pt)
    fmt.space_after = Pt(after_pt)


def set_fixed_line_spacing(paragraph, line_pt: float, before_pt: float = 0, after_pt: float = 0) -> None:
    fmt = paragraph.paragraph_format
    fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    fmt.line_spacing = Pt(line_pt)
    fmt.space_before = Pt(before_pt)
    fmt.space_after = Pt(after_pt)


def set_first_line_indent(paragraph, chars: int = 2, char_pt: float = 12) -> None:
    paragraph.paragraph_format.first_line_indent = Pt(chars * char_pt)


def clear_indent(paragraph) -> None:
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.left_indent = Pt(0)
    paragraph.paragraph_format.right_indent = Pt(0)


def normalize_number_space(paragraph, match: re.Match[str]) -> None:
    desired = f"{match.group(1)}\u3000{match.group(2)}"
    if paragraph.text.strip() == desired:
        return
    for run in list(paragraph.runs):
        run._element.getparent().remove(run._element)
    paragraph.add_run(desired)


def set_page_break_before(paragraph, enabled: bool) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    existing = ppr.find(qn("w:pageBreakBefore"))
    if enabled and existing is None:
        ppr.append(OxmlElement("w:pageBreakBefore"))
    elif not enabled and existing is not None:
        ppr.remove(existing)


def iter_paragraphs(doc: Document):
    for paragraph in doc.paragraphs:
        yield paragraph
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    yield paragraph


def is_style(paragraph, *names: str) -> bool:
    style_name = paragraph.style.name if paragraph.style is not None else ""
    return style_name in names


def classify(paragraph, state: dict[str, bool]) -> str:
    text = paragraph.text.strip()
    if not text:
        return "blank"

    if text in {"中文摘要", "摘 要", "摘要"}:
        state["section"] = "zh_abstract"
        return "zh_abstract_title"
    if text.upper() in {"ABSTRACT", "英文摘要"}:
        state["section"] = "en_abstract"
        return "en_abstract_title"
    if text.startswith("关键词"):
        state["section"] = "body"
        return "zh_keywords"
    if re.match(r"^(Key Words|Keywords)\b", text, re.I):
        state["section"] = "body"
        return "en_keywords"
    if text == "目录":
        state["section"] = "toc"
        return "toc_title"
    if text in {"参考文献", "致谢", "附录", "图和附表清单", "符号说明"}:
        state["section"] = text
        return "chapter_title"

    if state.get("section") == "toc" and TOC_LINE_RE.match(paragraph.text):
        return "toc_line"

    h4 = H4_RE.match(text)
    h3 = H3_RE.match(text)
    h2 = H2_RE.match(text)
    h1 = H1_RE.match(text)
    if is_style(paragraph, "Heading 1", "标题 1") or h1:
        state["section"] = "body"
        return "h1"
    if is_style(paragraph, "Heading 2", "标题 2") or h2:
        state["section"] = "body"
        return "h2"
    if is_style(paragraph, "Heading 3", "标题 3") or h3:
        state["section"] = "body"
        return "h3"
    if is_style(paragraph, "Heading 4", "标题 4") or h4:
        state["section"] = "body"
        return "h4"

    if FIGURE_CAPTION_RE.match(text):
        return "figure_caption"
    if TABLE_CAPTION_RE.match(text):
        return "table_caption"
    if FORMULA_NO_RE.match(text):
        return "formula_no"
    if state.get("section") == "en_abstract":
        return "en_abstract_body"
    if state.get("section") in {"参考文献", "图和附表清单", "符号说明"}:
        return "small_body"
    return "body"


def format_paragraph(paragraph, kind: str, first_h1_seen: dict[str, bool]) -> None:
    text = paragraph.text.strip()

    if kind == "zh_abstract_title":
        set_all_runs(paragraph, "黑体", "Times New Roman", 16, False)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        clear_indent(paragraph)
        set_line_spacing(paragraph, 1.5, 18, 18)
    elif kind == "en_abstract_title":
        set_all_runs(paragraph, "Times New Roman", "Times New Roman", 20, False)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        clear_indent(paragraph)
        set_line_spacing(paragraph, 1.5, 18, 18)
    elif kind == "toc_title":
        set_all_runs(paragraph, "黑体", "Times New Roman", 16, True)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        clear_indent(paragraph)
        set_line_spacing(paragraph, 1.5, 18, 18)
    elif kind == "toc_line":
        if H2_RE.match(text):
            set_all_runs(paragraph, "宋体", "Times New Roman", 14, False)
        else:
            set_all_runs(paragraph, "黑体", "Times New Roman", 14, True)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        clear_indent(paragraph)
        set_line_spacing(paragraph, 1.5, 0, 0)
    elif kind in {"h1", "chapter_title"}:
        match = H1_RE.match(text)
        if match:
            normalize_number_space(paragraph, match)
        set_all_runs(paragraph, "黑体", "Times New Roman", 16, True)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        clear_indent(paragraph)
        set_line_spacing(paragraph, 1.5, 18, 18)
        if kind == "h1":
            set_page_break_before(paragraph, first_h1_seen["seen"])
            first_h1_seen["seen"] = True
    elif kind == "h2":
        match = H2_RE.match(text)
        if match:
            normalize_number_space(paragraph, match)
        set_all_runs(paragraph, "黑体", "Times New Roman", 14, True)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        clear_indent(paragraph)
        set_line_spacing(paragraph, 1.5, 12, 12)
    elif kind == "h3":
        match = H3_RE.match(text)
        if match:
            normalize_number_space(paragraph, match)
        set_all_runs(paragraph, "黑体", "Times New Roman", 12, True)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        clear_indent(paragraph)
        set_line_spacing(paragraph, 1.5, 12, 12)
    elif kind == "h4":
        match = H4_RE.match(text)
        if match:
            normalize_number_space(paragraph, match)
        set_all_runs(paragraph, "宋体", "Times New Roman", 12, False)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        clear_indent(paragraph)
        set_line_spacing(paragraph, 1.5, 12, 12)
    elif kind in {"figure_caption", "table_caption"}:
        set_all_runs(paragraph, "宋体", "Times New Roman", 10.5, False)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        clear_indent(paragraph)
        set_line_spacing(paragraph, 1.5, 0, 0)
    elif kind == "formula_no":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        clear_indent(paragraph)
    elif kind == "en_abstract_body":
        set_all_runs(paragraph, "Times New Roman", "Times New Roman", 16, None)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        clear_indent(paragraph)
        set_fixed_line_spacing(paragraph, 20, 0, 0)
    elif kind == "small_body":
        set_all_runs(paragraph, "宋体", "Times New Roman", 10.5, None)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        clear_indent(paragraph)
        set_line_spacing(paragraph, 1.5, 0, 0)
    elif kind == "body":
        set_all_runs(paragraph, "宋体", "Times New Roman", 12, None)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_first_line_indent(paragraph, 2, 12)
        set_line_spacing(paragraph, 1.5, 0, 0)


def audit_docx(doc: Document) -> list[str]:
    counts: dict[str, int] = {}
    state = {"section": ""}
    for paragraph in iter_paragraphs(doc):
        kind = classify(paragraph, state)
        if kind != "blank":
            counts[kind] = counts.get(kind, 0) + 1
    return [f"{key}: {counts[key]}" for key in sorted(counts)]


def format_docx(input_path: Path, output_path: Path) -> list[str]:
    doc = Document(input_path)
    state = {"section": ""}
    first_h1_seen = {"seen": False}
    for paragraph in iter_paragraphs(doc):
        kind = classify(paragraph, state)
        if kind != "blank":
            format_paragraph(paragraph, kind, first_h1_seen)
    doc.save(output_path)
    return audit_docx(Document(output_path))


def default_output_path(input_path: Path) -> Path:
    return input_path.with_name(f"{input_path.stem}_thesis-format.docx")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Apply the local thesis-format rules to a DOCX without overwriting the original file."
    )
    parser.add_argument("input", type=Path, help="Input .docx file")
    parser.add_argument("-o", "--out", type=Path, help="Output .docx file")
    parser.add_argument("--audit", action="store_true", help="Only classify paragraphs; do not write a new DOCX")
    parser.add_argument("--overwrite", action="store_true", help="Allow replacing an existing output file")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    input_path = args.input.resolve()
    if not input_path.exists():
        raise SystemExit(f"Input file not found: {input_path}")
    if input_path.suffix.lower() != ".docx":
        raise SystemExit("Input must be a .docx file")

    if args.audit:
        for line in audit_docx(Document(input_path)):
            print(line)
        return 0

    output_path = (args.out or default_output_path(input_path)).resolve()
    if output_path == input_path:
        raise SystemExit("Refusing to overwrite the input file. Choose a different --out path.")
    if output_path.exists() and not args.overwrite:
        raise SystemExit(f"Output already exists: {output_path}\nUse --overwrite to replace it.")

    summary = format_docx(input_path, output_path)
    print(f"Wrote: {output_path}")
    print("Paragraph classification summary:")
    for line in summary:
        print(f"- {line}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
