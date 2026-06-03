from __future__ import annotations

import json
import re
import sys
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from docx import Document


NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def qn(name: str) -> str:
    return W + name


def val(el: ET.Element | None, attr: str = "val") -> str | None:
    if el is None:
        return None
    return el.attrib.get(qn(attr))


def twips_to_pt(x: str | None) -> float | None:
    if x is None:
        return None
    try:
        return int(x) / 20
    except ValueError:
        return None


def half_points_to_pt(x: str | None) -> float | None:
    if x is None:
        return None
    try:
        return int(x) / 2
    except ValueError:
        return None


def line_to_desc(line: str | None, rule: str | None) -> str | None:
    if line is None:
        return None
    try:
        n = int(line)
    except ValueError:
        return line
    if rule in (None, "auto"):
        return f"{n / 240:g}x"
    return f"{n / 20:g}pt {rule}"


def parse_rpr(rpr: ET.Element | None) -> dict[str, Any]:
    out: dict[str, Any] = {}
    if rpr is None:
        return out
    fonts = rpr.find("w:rFonts", NS)
    if fonts is not None:
        out["font_ascii"] = fonts.attrib.get(qn("ascii")) or fonts.attrib.get(qn("asciiTheme"))
        out["font_eastAsia"] = fonts.attrib.get(qn("eastAsia")) or fonts.attrib.get(qn("eastAsiaTheme"))
        out["font_hAnsi"] = fonts.attrib.get(qn("hAnsi")) or fonts.attrib.get(qn("hAnsiTheme"))
    sz = rpr.find("w:sz", NS)
    if sz is not None:
        out["size_pt"] = half_points_to_pt(val(sz))
    b = rpr.find("w:b", NS)
    if b is not None:
        out["bold"] = val(b) not in ("0", "false", "off")
    return out


def parse_ppr(ppr: ET.Element | None) -> dict[str, Any]:
    out: dict[str, Any] = {}
    if ppr is None:
        return out
    jc = ppr.find("w:jc", NS)
    if jc is not None:
        out["align"] = val(jc)
    spacing = ppr.find("w:spacing", NS)
    if spacing is not None:
        out["before_pt"] = twips_to_pt(spacing.attrib.get(qn("before")))
        out["after_pt"] = twips_to_pt(spacing.attrib.get(qn("after")))
        out["line"] = line_to_desc(spacing.attrib.get(qn("line")), spacing.attrib.get(qn("lineRule")))
    ind = ppr.find("w:ind", NS)
    if ind is not None:
        out["firstLine_pt"] = twips_to_pt(ind.attrib.get(qn("firstLine")))
        out["left_pt"] = twips_to_pt(ind.attrib.get(qn("left")))
        out["hanging_pt"] = twips_to_pt(ind.attrib.get(qn("hanging")))
    keep_next = ppr.find("w:keepNext", NS)
    if keep_next is not None:
        out["keepNext"] = True
    page_break = ppr.find("w:pageBreakBefore", NS)
    if page_break is not None:
        out["pageBreakBefore"] = True
    return {k: v for k, v in out.items() if v is not None}


def merge(a: dict[str, Any], b: dict[str, Any]) -> dict[str, Any]:
    out = dict(a)
    for k, v in b.items():
        if v is not None:
            out[k] = v
    return out


def read_styles(docx_path: Path) -> dict[str, dict[str, Any]]:
    with zipfile.ZipFile(docx_path) as zf:
        root = ET.fromstring(zf.read("word/styles.xml"))
    raw: dict[str, dict[str, Any]] = {}
    default_paragraph_style_id: str | None = None
    for style in root.findall("w:style", NS):
        sid = style.attrib.get(qn("styleId"))
        if not sid:
            continue
        if style.attrib.get(qn("type")) == "paragraph" and style.attrib.get(qn("default")) in ("1", "true"):
            default_paragraph_style_id = sid
        raw[sid] = {
            "style_id": sid,
            "name": val(style.find("w:name", NS)),
            "based_on": val(style.find("w:basedOn", NS)),
            "p": parse_ppr(style.find("w:pPr", NS)),
            "r": parse_rpr(style.find("w:rPr", NS)),
        }

    resolved: dict[str, dict[str, Any]] = {}

    def resolve(sid: str, seen: set[str] | None = None) -> dict[str, Any]:
        if sid in resolved:
            return resolved[sid]
        if sid not in raw:
            return {"p": {}, "r": {}, "name": sid}
        seen = seen or set()
        if sid in seen:
            return raw[sid]
        seen.add(sid)
        base = resolve(raw[sid]["based_on"], seen) if raw[sid]["based_on"] else {"p": {}, "r": {}}
        resolved[sid] = {
            "style_id": sid,
            "name": raw[sid]["name"],
            "p": merge(base.get("p", {}), raw[sid]["p"]),
            "r": merge(base.get("r", {}), raw[sid]["r"]),
        }
        return resolved[sid]

    for sid in raw:
        resolve(sid)
    if default_paragraph_style_id and default_paragraph_style_id in resolved:
        resolved["__default_paragraph__"] = resolved[default_paragraph_style_id]
    return resolved


def paragraph_style_id(p) -> str | None:
    ppr = p._p.pPr
    if ppr is None or ppr.pStyle is None:
        return None
    return ppr.pStyle.val


def run_rpr(run) -> dict[str, Any]:
    return parse_rpr(ET.fromstring(run._r.xml).find("w:rPr", NS))


def para_ppr(p) -> dict[str, Any]:
    return parse_ppr(ET.fromstring(p._p.xml).find("w:pPr", NS))


def dominant(values: list[Any]) -> Any:
    vals = [v for v in values if v not in (None, "")]
    if not vals:
        return None
    return Counter(vals).most_common(1)[0][0]


def char_kind(s: str) -> str:
    if re.search(r"[\u4e00-\u9fff]", s):
        return "zh"
    if re.search(r"[A-Za-z]", s):
        return "en"
    return "other"


def effective_run_props(p, style_r: dict[str, Any]) -> dict[str, Any]:
    zh_fonts: list[Any] = []
    en_fonts: list[Any] = []
    sizes: list[Any] = []
    bolds: list[Any] = []
    for run in p.runs:
        txt = run.text
        if not txt:
            continue
        rp = merge(style_r, run_rpr(run))
        if char_kind(txt) == "zh":
            zh_fonts.append(rp.get("font_eastAsia"))
        elif char_kind(txt) == "en":
            en_fonts.append(rp.get("font_ascii") or rp.get("font_hAnsi"))
        sizes.append(rp.get("size_pt"))
        bolds.append(rp.get("bold"))
    return {
        "font_eastAsia": dominant(zh_fonts) or style_r.get("font_eastAsia"),
        "font_ascii": dominant(en_fonts) or style_r.get("font_ascii") or style_r.get("font_hAnsi"),
        "size_pt": dominant(sizes) or style_r.get("size_pt"),
        "bold": dominant(bolds) if dominant(bolds) is not None else style_r.get("bold"),
    }


def classify(text: str, prev_role: str | None = None, in_toc: bool = False, before_abstract: bool = False) -> str:
    t = text.strip()
    if not t:
        return "blank"
    if before_abstract:
        return "cover_or_preface"
    if t in {"摘要", "摘 要", "中文摘要"}:
        return "zh_abstract_title"
    if t.upper() in {"ABSTRACT", "英文摘要"}:
        return "en_abstract_title"
    if t == "目录":
        return "toc_title"
    if in_toc and re.match(r"^\d+\s+\S+.*\t\S+$", t):
        return "toc_h1"
    if in_toc and re.match(r"^\d+\.\d+\s+\S+.*\t\S+$", t):
        return "toc_h2"
    if in_toc and "\t" in t:
        return "toc_h1"
    if in_toc and re.match(r"^(前言|摘要|ABSTRACT|参考文献|致谢|附录).*\t\S+$", t):
        return "toc_other"
    if t.startswith("关键词"):
        return "zh_keywords"
    if re.match(r"^(Key Words|Keywords)\b", t, re.I):
        return "en_keywords"
    if t in {"参考文献", "致谢"} or t.startswith("附录"):
        return "other_title"
    if t == "结论与展望":
        return "h1"
    if re.match(r"^图\s*\d+(?:\.\d+)+\s+", t):
        return "figure_caption"
    if re.match(r"^表\s*\d+(?:\.\d+)+\s+", t):
        return "table_caption"
    if re.match(r"^（\d+(?:\.\d+)+）$", t):
        return "formula_number"
    if re.match(r"^\d+\s+\S+", t):
        return "h1"
    if re.match(r"^\d+\.\d+\s+\S+", t):
        return "h2"
    if re.match(r"^\d+\.\d+\.\d+\s+\S+", t):
        return "h3"
    if re.match(r"^\d+\.\d+\.\d+\.\d+\s+\S+", t):
        return "h4"
    if prev_role == "zh_abstract_title":
        return "zh_abstract_body"
    if prev_role in {"en_abstract_title", "en_abstract_body"}:
        return "en_abstract_body"
    return "body"


def ok_eq(actual: Any, expected: Any) -> bool:
    return actual == expected


def approx(actual: float | None, expected: float, tol: float = 0.25) -> bool:
    return actual is not None and abs(actual - expected) <= tol


def approx_zero_or_missing(actual: float | None) -> bool:
    return actual is None or approx(actual, 0)


def has_chinese(text: str) -> bool:
    return bool(re.search(r"[\u4e00-\u9fff]", text))


def title_part(text: str) -> str:
    return text.split("\t", 1)[0]


def check_para(item: dict[str, Any]) -> list[str]:
    role = item["role"]
    p = item["p"]
    r = item["r"]
    issues: list[str] = []

    def need(cond: bool, message: str) -> None:
        if not cond:
            issues.append(message)

    if role == "zh_abstract_title":
        need(r.get("font_eastAsia") == "黑体", f"中文摘要标题字体应为黑体，当前为 {r.get('font_eastAsia')}")
        need(approx(r.get("size_pt"), 16), f"中文摘要标题应为三号 16pt，当前为 {r.get('size_pt')}pt")
        need(p.get("align") == "center", f"中文摘要标题应居中，当前为 {p.get('align')}")
        need(p.get("line") == "1.5x", f"中文摘要标题行距应 1.5 倍，当前为 {p.get('line')}")
        need(approx(p.get("before_pt"), 18), f"中文摘要标题段前应 1.5 行约 18pt，当前为 {p.get('before_pt')}pt")
        need(approx(p.get("after_pt"), 18), f"中文摘要标题段后应 1.5 行约 18pt，当前为 {p.get('after_pt')}pt")
    elif role == "en_abstract_title":
        need(r.get("font_ascii") == "Times New Roman", f"英文摘要标题字体应为 Times New Roman，当前为 {r.get('font_ascii')}")
        need(approx(r.get("size_pt"), 20), f"英文摘要标题应为 20pt，当前为 {r.get('size_pt')}pt")
        need(p.get("align") == "center", f"英文摘要标题应居中，当前为 {p.get('align')}")
        need(p.get("line") == "1.5x", f"英文摘要标题行距应 1.5 倍，当前为 {p.get('line')}")
    elif role == "toc_title":
        need(r.get("font_eastAsia") == "黑体", f"目录标题字体应为黑体，当前为 {r.get('font_eastAsia')}")
        need(r.get("bold") is True, f"目录标题应加粗，当前 bold={r.get('bold')}")
        need(approx(r.get("size_pt"), 16), f"目录标题应为三号 16pt，当前为 {r.get('size_pt')}pt")
        need(p.get("align") == "center", f"目录标题应居中，当前为 {p.get('align')}")
        need(p.get("line") == "1.5x", f"目录标题行距应 1.5 倍，当前为 {p.get('line')}")
        need(approx(p.get("before_pt"), 18), f"目录标题段前应 1.5 行约 18pt，当前为 {p.get('before_pt')}pt")
        need(approx(p.get("after_pt"), 18), f"目录标题段后应 1.5 行约 18pt，当前为 {p.get('after_pt')}pt")
    elif role == "toc_h1":
        if has_chinese(title_part(item["text"])):
            need(r.get("font_eastAsia") == "黑体", f"目录一级节标题中文应为黑体，当前为 {r.get('font_eastAsia')}")
        else:
            need(r.get("font_ascii") == "Times New Roman", f"目录一级节标题英文/数字应为 Times New Roman，当前为 {r.get('font_ascii')}")
        need(approx(r.get("size_pt"), 14), f"目录一级节标题应为四号 14pt，当前为 {r.get('size_pt')}pt")
        need(p.get("line") == "1.5x", f"目录一级节标题行距应 1.5 倍，当前为 {p.get('line')}")
        need(approx_zero_or_missing(p.get("before_pt")), f"目录一级节标题段前应 0，当前为 {p.get('before_pt')}pt")
        need(approx_zero_or_missing(p.get("after_pt")), f"目录一级节标题段后应 0，当前为 {p.get('after_pt')}pt")
    elif role == "toc_h2":
        need(r.get("font_eastAsia") == "宋体", f"目录二级节标题应为宋体，当前为 {r.get('font_eastAsia')}")
        need(approx(r.get("size_pt"), 14), f"目录二级节标题应为四号 14pt，当前为 {r.get('size_pt')}pt")
        need(p.get("line") == "1.5x", f"目录二级节标题行距应 1.5 倍，当前为 {p.get('line')}")
        need(approx_zero_or_missing(p.get("before_pt")), f"目录二级节标题段前应 0，当前为 {p.get('before_pt')}pt")
        need(approx_zero_or_missing(p.get("after_pt")), f"目录二级节标题段后应 0，当前为 {p.get('after_pt')}pt")
    elif role == "toc_other":
        need(r.get("font_eastAsia") == "黑体", f"目录参考文献/致谢/附录项应为黑体，当前为 {r.get('font_eastAsia')}")
        need(approx(r.get("size_pt"), 14), f"目录参考文献/致谢/附录项应为四号 14pt，当前为 {r.get('size_pt')}pt")
        need(p.get("line") == "1.5x", f"目录参考文献/致谢/附录项行距应 1.5 倍，当前为 {p.get('line')}")
    elif role == "h1":
        need(r.get("font_eastAsia") == "黑体", f"一级标题字体应为黑体，当前为 {r.get('font_eastAsia')}")
        need(approx(r.get("size_pt"), 16), f"一级标题应为三号 16pt，当前为 {r.get('size_pt')}pt")
        need(p.get("align") == "center", f"一级标题应居中，当前为 {p.get('align')}")
        need(p.get("line") == "1.5x", f"一级标题行距应 1.5 倍，当前为 {p.get('line')}")
        if not re.match(r"^1\s+", item["text"]):
            need(
                p.get("pageBreakBefore") is True or item.get("prev_has_page_break") is True,
                "一级标题应每章另起一页，当前未检测到 pageBreakBefore 或前置手动分页符",
            )
    elif role == "h2":
        need(r.get("font_eastAsia") == "黑体", f"二级标题字体应为黑体，当前为 {r.get('font_eastAsia')}")
        need(approx(r.get("size_pt"), 14), f"二级标题应为四号 14pt，当前为 {r.get('size_pt')}pt")
        need(p.get("align") in (None, "left", "both"), f"二级标题应顶左，当前为 {p.get('align')}")
        need(p.get("line") == "1.5x", f"二级标题行距应 1.5 倍，当前为 {p.get('line')}")
        need(approx(p.get("before_pt"), 12), f"二级标题段前应 1 行约 12pt，当前为 {p.get('before_pt')}pt")
        need(approx(p.get("after_pt"), 12), f"二级标题段后应 1 行约 12pt，当前为 {p.get('after_pt')}pt")
    elif role == "h3":
        need(r.get("font_eastAsia") == "黑体", f"三级标题字体应为黑体，当前为 {r.get('font_eastAsia')}")
        need(approx(r.get("size_pt"), 12), f"三级标题应为小四 12pt，当前为 {r.get('size_pt')}pt")
        need(p.get("line") == "1.5x", f"三级标题行距应 1.5 倍，当前为 {p.get('line')}")
    elif role == "h4":
        need(r.get("font_eastAsia") == "宋体", f"四级标题字体应为宋体，当前为 {r.get('font_eastAsia')}")
        need(approx(r.get("size_pt"), 12), f"四级标题应为小四 12pt，当前为 {r.get('size_pt')}pt")
        need(p.get("line") == "1.5x", f"四级标题行距应 1.5 倍，当前为 {p.get('line')}")
    elif role in {"body", "zh_abstract_body", "zh_keywords"}:
        need(r.get("font_eastAsia") == "宋体", f"正文/中文摘要字体应为宋体，当前为 {r.get('font_eastAsia')}")
        need(approx(r.get("size_pt"), 12), f"正文/中文摘要应为小四 12pt，当前为 {r.get('size_pt')}pt")
        need(p.get("line") == "1.5x", f"正文/中文摘要行距应 1.5 倍，当前为 {p.get('line')}")
        need(approx_zero_or_missing(p.get("before_pt")), f"正文/中文摘要段前应 0，当前为 {p.get('before_pt')}pt")
        need(approx_zero_or_missing(p.get("after_pt")), f"正文/中文摘要段后应 0，当前为 {p.get('after_pt')}pt")
        if role == "body":
            need(p.get("align") in ("both", "distribute", "left", None), f"正文应两端对齐，当前为 {p.get('align')}")
            need(approx(p.get("firstLine_pt"), 24), f"正文首行应缩进约 2 个汉字符，当前为 {p.get('firstLine_pt')}pt")
    elif role in {"en_abstract_body", "en_keywords"}:
        need(r.get("font_ascii") == "Times New Roman", f"英文摘要字体应为 Times New Roman，当前为 {r.get('font_ascii')}")
        need(approx(r.get("size_pt"), 16), f"英文摘要正文应为 16pt，当前为 {r.get('size_pt')}pt")
        need(p.get("line") == "20pt exact" or p.get("line") == "20pt", f"英文摘要正文行距应 20pt，当前为 {p.get('line')}")
        need(approx_zero_or_missing(p.get("before_pt")), f"英文摘要段前应 0，当前为 {p.get('before_pt')}pt")
        need(approx_zero_or_missing(p.get("after_pt")), f"英文摘要段后应 0，当前为 {p.get('after_pt')}pt")
    elif role in {"figure_caption", "table_caption"}:
        label = "图题注" if role == "figure_caption" else "表题注"
        need(r.get("font_eastAsia") == "宋体", f"{label}字体应为宋体，当前为 {r.get('font_eastAsia')}")
        need(approx(r.get("size_pt"), 10.5), f"{label}应为五号 10.5pt，当前为 {r.get('size_pt')}pt")
        need(p.get("align") == "center", f"{label}应居中，当前为 {p.get('align')}")
        need(p.get("line") == "1.5x", f"{label}行距应 1.5 倍，当前为 {p.get('line')}")
        need(approx_zero_or_missing(p.get("before_pt")), f"{label}段前应 0，当前为 {p.get('before_pt')}pt")
        need(approx_zero_or_missing(p.get("after_pt")), f"{label}段后应 0，当前为 {p.get('after_pt')}pt")
    elif role == "other_title":
        need(r.get("font_eastAsia") == "黑体", f"参考文献/致谢/附录标题字体应同章标题为黑体，当前为 {r.get('font_eastAsia')}")
        need(approx(r.get("size_pt"), 16), f"参考文献/致谢/附录标题应为三号 16pt，当前为 {r.get('size_pt')}pt")
        need(p.get("align") == "center", f"参考文献/致谢/附录标题应居中，当前为 {p.get('align')}")
    elif role == "reference_body":
        need(r.get("font_eastAsia") == "宋体", f"参考文献正文中文字体应为宋体，当前为 {r.get('font_eastAsia')}")
        need(r.get("font_ascii") == "Times New Roman", f"参考文献正文英文字体应为 Times New Roman，当前为 {r.get('font_ascii')}")
        need(approx(r.get("size_pt"), 10.5), f"参考文献正文应为五号 10.5pt，当前为 {r.get('size_pt')}pt")
        need(p.get("line") == "1.5x", f"参考文献正文行距应 1.5 倍，当前为 {p.get('line')}")
        need(approx_zero_or_missing(p.get("before_pt")), f"参考文献正文段前应 0，当前为 {p.get('before_pt')}pt")
        need(approx_zero_or_missing(p.get("after_pt")), f"参考文献正文段后应 0，当前为 {p.get('after_pt')}pt")
    return issues


def main() -> None:
    docx_path = Path(sys.argv[1])
    summary_only = "--summary" in sys.argv[2:]
    doc = Document(docx_path)
    styles = read_styles(docx_path)

    texts = [p.text.replace("\u3000", " ").strip() for p in doc.paragraphs]
    first_abstract = next((i for i, t in enumerate(texts, 1) if t in {"摘要", "摘 要", "中文摘要"}), None)
    toc_index = next((i for i, t in enumerate(texts, 1) if t == "目录"), None)
    first_body_after_toc = next(
        (
            i
            for i, t in enumerate(texts, 1)
            if toc_index and i > toc_index and re.match(r"^1\s+\S+$", t) and "\t" not in t
        ),
        None,
    )
    ref_title = next((i for i, t in enumerate(texts, 1) if t == "参考文献"), None)

    items: list[dict[str, Any]] = []
    prev_role: str | None = None
    for idx, p in enumerate(doc.paragraphs, 1):
        text = texts[idx - 1]
        sid = paragraph_style_id(p)
        style = styles.get(
            sid or "",
            styles.get("__default_paragraph__", {"p": {}, "r": {}, "name": p.style.name if p.style else None}),
        )
        ep = merge(style.get("p", {}), para_ppr(p))
        er = effective_run_props(p, style.get("r", {}))
        in_toc = bool(toc_index and idx > toc_index and first_body_after_toc and idx < first_body_after_toc)
        before_abstract = bool(first_abstract and idx < first_abstract)
        role = classify(text, prev_role, in_toc=in_toc, before_abstract=before_abstract)
        if ref_title and idx > ref_title and role not in {"blank"}:
            role = "reference_body"
        if role != "blank":
            prev_role = role
        item = {
            "index": idx,
            "text": text[:120],
            "role": role,
            "style_id": sid,
            "style_name": style.get("name"),
            "p": ep,
            "r": er,
            "prev_has_page_break": False,
        }
        if idx > 1:
            prev_xml = ET.fromstring(doc.paragraphs[idx - 2]._p.xml)
            item["prev_has_page_break"] = any(
                br.attrib.get(qn("type")) == "page" for br in prev_xml.findall(".//w:br", NS)
            )
        if role != "blank":
            item["issues"] = check_para(item)
        items.append(item)

    role_counts = Counter(i["role"] for i in items)
    issues = []
    for item in items:
        for problem in item.get("issues", []):
            issues.append({
                "paragraph": item["index"],
                "role": item["role"],
                "text": item["text"],
                "problem": problem,
                "style": item.get("style_name") or item.get("style_id"),
                "p": item["p"],
                "r": item["r"],
            })

    samples = defaultdict(list)
    for item in items:
        if item["role"] != "blank" and len(samples[item["role"]]) < 8:
            samples[item["role"]].append(item)

    out = {
        "file": str(docx_path),
        "paragraph_count": len(doc.paragraphs),
        "role_counts": dict(role_counts),
        "issue_count": len(issues),
        "issues": issues,
        "samples": dict(samples),
    }
    if summary_only:
        grouped: dict[str, dict[str, Any]] = {}
        for issue in issues:
            role = issue["role"]
            if role not in grouped:
                grouped[role] = {"count": 0, "examples": []}
            grouped[role]["count"] += 1
            if len(grouped[role]["examples"]) < 6:
                grouped[role]["examples"].append(issue)
        print(json.dumps({
            "file": out["file"],
            "paragraph_count": out["paragraph_count"],
            "role_counts": out["role_counts"],
            "issue_count": out["issue_count"],
            "grouped_issues": grouped,
        }, ensure_ascii=False, indent=2))
        return
    print(json.dumps(out, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
