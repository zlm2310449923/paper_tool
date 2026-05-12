from __future__ import annotations

import copy
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from docx_parser import ParsedDocument

BLOCK_ORDER = [
    "title",
    "heading1",
    "heading2",
    "heading3",
    "paragraph",
    "abstract",
    "keywords",
    "table_caption",
    "image_caption",
    "reference",
]
BLOCK_LABELS = {
    "title": "论文标题",
    "heading1": "一级标题",
    "heading2": "二级标题",
    "heading3": "三级标题",
    "paragraph": "正文",
    "abstract": "摘要",
    "keywords": "关键词",
    "table_caption": "表格标题",
    "image_caption": "图片图注",
    "reference": "参考文献",
}
FORMAT_OPTIONS = {
    "font": ["黑体", "宋体", "楷体", "微软雅黑"],
    "english_font": ["Times New Roman", "Arial", "Calibri", "Cambria"],
    "size": ["小五", "五号", "小四", "四号", "小三", "三号", "小二", "二号"],
    "align": ["居中", "左对齐", "右对齐", "两端对齐"],
    "line_height": [1.0, 1.5, 2.0],
    "indent": [0, 2],
    "space_after": ["0行", "0.5行", "1行"],
}
DEFAULT_FORMAT_CONFIG = {
    "title": {"font": "黑体", "size": "二号", "bold": True, "align": "居中", "space_after": "1行"},
    "heading1": {"font": "黑体", "size": "小二", "bold": True, "align": "居中", "space_after": "0.5行"},
    "heading2": {"font": "黑体", "size": "四号", "bold": True, "align": "左对齐", "space_after": "0.5行"},
    "heading3": {"font": "黑体", "size": "小四", "bold": True, "align": "左对齐", "space_after": "0行"},
    "paragraph": {
        "font": "宋体",
        "english_font": "Times New Roman",
        "size": "小四",
        "bold": False,
        "align": "两端对齐",
        "line_height": 1.5,
        "indent": 2,
    },
    "abstract": {
        "font": "宋体",
        "english_font": "Times New Roman",
        "size": "小四",
        "bold": False,
        "align": "两端对齐",
        "line_height": 1.5,
        "indent": 2,
    },
    "keywords": {
        "font": "宋体",
        "english_font": "Times New Roman",
        "size": "小四",
        "bold": False,
        "align": "左对齐",
        "line_height": 1.5,
        "indent": 0,
    },
    "table_caption": {"font": "宋体", "size": "小五", "bold": False, "align": "居中"},
    "image_caption": {"font": "宋体", "size": "小五", "bold": False, "align": "居中"},
    "reference": {
        "font": "宋体",
        "english_font": "Times New Roman",
        "size": "小五",
        "bold": False,
        "align": "两端对齐",
        "line_height": 1.5,
        "indent": 0,
        "hanging_indent": True,
    },
}

FONT_SIZE_MAP = {
    "小五": 9,
    "五号": 10.5,
    "小四": 12,
    "四号": 14,
    "小三": 15,
    "三号": 16,
    "小二": 18,
    "二号": 22,
}
ALIGNMENT_MAP = {
    "左对齐": WD_ALIGN_PARAGRAPH.LEFT,
    "居中": WD_ALIGN_PARAGRAPH.CENTER,
    "右对齐": WD_ALIGN_PARAGRAPH.RIGHT,
    "两端对齐": WD_ALIGN_PARAGRAPH.JUSTIFY,
}
SPACE_AFTER_MAP = {"0行": 0, "0.5行": 6, "1行": 12}


def merge_format_config(user_config: dict[str, Any] | None) -> dict[str, dict[str, Any]]:
    merged = copy.deepcopy(DEFAULT_FORMAT_CONFIG)
    if not isinstance(user_config, dict):
        return merged

    for block_type, overrides in user_config.items():
        if block_type not in merged or not isinstance(overrides, dict):
            continue
        for key, value in overrides.items():
            if key in merged[block_type]:
                merged[block_type][key] = _normalize_config_value(key, value)

    return merged


def format_document(
    input_path: str | Path,
    output_path: str | Path,
    parsed_document: ParsedDocument,
    semantic_document: dict[str, Any],
    format_config: dict[str, dict[str, Any]],
) -> None:
    document = Document(str(input_path))
    paragraphs = list(document.paragraphs)
    semantic_map = {block["block_id"]: block for block in semantic_document["blocks"]}
    paragraphs_to_delete = []

    for parsed_block in parsed_document.blocks:
        if parsed_block.paragraph_index is None:
            continue

        paragraph = paragraphs[parsed_block.paragraph_index]
        semantic_block = semantic_map.get(parsed_block.block_id)
        if semantic_block is None:
            continue

        if parsed_block.physical_type == "blank" or semantic_block["block_type"] == "empty":
            if parsed_block.physical_type == "blank":
                paragraphs_to_delete.append(paragraph)
            continue

        rule = format_config.get(semantic_block["block_type"], format_config["paragraph"])
        _apply_paragraph_style(paragraph, rule)

    for paragraph in reversed(paragraphs_to_delete):
        _delete_paragraph(paragraph)

    document.save(str(output_path))


def _apply_paragraph_style(paragraph, rule: dict[str, Any]) -> None:
    paragraph.alignment = ALIGNMENT_MAP.get(rule.get("align"), WD_ALIGN_PARAGRAPH.LEFT)
    paragraph_format = paragraph.paragraph_format

    if "line_height" in rule:
        paragraph_format.line_spacing = float(rule["line_height"])

    size_pt = _font_size_to_pt(rule.get("size"))

    if rule.get("hanging_indent"):
        paragraph_format.left_indent = Pt(size_pt * 2)
        paragraph_format.first_line_indent = Pt(-size_pt * 2)
    elif "indent" in rule:
        paragraph_format.left_indent = Pt(0)
        paragraph_format.first_line_indent = Pt(size_pt * int(rule.get("indent", 0)))

    if "space_after" in rule:
        paragraph_format.space_after = Pt(SPACE_AFTER_MAP.get(rule["space_after"], 0))

    for run in paragraph.runs:
        _apply_run_style(run, rule)


def _apply_run_style(run, rule: dict[str, Any]) -> None:
    size_pt = _font_size_to_pt(rule.get("size"))
    if size_pt:
        run.font.size = Pt(size_pt)

    if "bold" in rule:
        run.font.bold = bool(rule["bold"])

    chinese_font = rule.get("font", "宋体")
    english_font = rule.get("english_font", chinese_font)
    run.font.name = english_font

    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)

    r_fonts.set(qn("w:ascii"), english_font)
    r_fonts.set(qn("w:hAnsi"), english_font)
    r_fonts.set(qn("w:eastAsia"), chinese_font)


def _font_size_to_pt(size_label: str | None) -> float:
    if size_label is None:
        return 12
    return FONT_SIZE_MAP.get(size_label, 12)


def _normalize_config_value(key: str, value: Any) -> Any:
    if key in {"bold", "hanging_indent"}:
        if isinstance(value, bool):
            return value
        return str(value).lower() in {"1", "true", "yes", "on"}

    if key == "line_height":
        return float(value)

    if key == "indent":
        return int(value)

    return value


def _delete_paragraph(paragraph) -> None:
    element = paragraph._element
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)
