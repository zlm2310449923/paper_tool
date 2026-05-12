from __future__ import annotations  #支持前向引用

import re   #正则表达式库，用于文本清洗和规范化，支持替换特殊空格字符，合并连续空格等操作
from dataclasses import dataclass   #数据类装饰器，简化定义数据结构，自动生成初始化方法等，支持ParsedBlock和ParsedDocument等数据类定义
from pathlib import Path    #处理文件路径，自动传入当前根目录，构建上传和输出目录，支持跨平台路径操作
from typing import Iterator, Optional   #类型提示，定义迭代器和可选类型，支持函数参数和返回值的类型注解，提高代码可读性和静态分析能力

from docx import Document   #python-docx库核心组件，用于加载和操作.docx文件，支持读取文档内容，提取段落和表格等信息
from docx.document import Document as _Document  #python-docx库中的Document类，区分命名空间，支持类型注解和文档解析函数定义
from docx.oxml.ns import qn #命名空间工具函数，支持构建XML查询路径，提取段落中的图片和公式等元素，判断段落是否包含这些元素
from docx.oxml.table import CT_Tbl  #python-docx库中的表格XML元素类，支持识别文档中的表格元素，区分段落和表格，构建ParsedBlock对象时使用
from docx.oxml.text.paragraph import CT_P   #python-docx库中的段落XML元素类，支持识别文档中的段落元素，区分段落和表格，构建ParsedBlock对象时使用
from docx.table import Table    #python-docx库中的Table类，支持操作文档中的表格元素，提取表格内容和位置等信息，构建ParsedBlock对象时使用
from docx.text.paragraph import Paragraph   #python-docx库中的Paragraph类，支持操作文档中的段落元素，提取段落文本和位置等信息，构建ParsedBlock对象时使用


@dataclass
class ParsedBlock:
    block_id: int
    physical_type: str
    content: str
    paragraph_index: Optional[int] = None
    table_index: Optional[int] = None
    has_image: bool = False
    has_equation: bool = False


@dataclass
class ParsedDocument:
    source_path: Path
    blocks: list[ParsedBlock]

# 定义一个生成器函数，迭代文档中的段落和表格元素，区分段落和表格，返回一个迭代器，支持在解析文档时逐块处理，节省内存并提高效率
def _iter_block_items(document: _Document) -> Iterator[Paragraph | Table]:  
    parent = document.element.body
    for child in parent.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, document)    #如果当前元素是段落类型，则构建一个Paragraph对象并返回，支持在解析文档时识别段落元素，为后续构建ParsedBlock对象提供信息
        elif isinstance(child, CT_Tbl):
            yield Table(child, document)

# 定义一个文本规范化函数，替换特殊空格字符，合并连续空格，去除首尾空格，返回规范化后的文本字符串，支持清洗从段落中提取的文本内容，使其更适合后续的分析和格式化处理
def _normalize_text(text: str) -> str:
    text = text.replace("\xa0", " ").replace("\u3000", " ")
    return re.sub(r"[ \t]+", " ", text).strip()


# 定义一个函数，检查段落是否包含图片元素，通过查询段落的XML结构，判断是否存在<w:drawing>元素，如果存在则返回True，否则返回False，支持在解析文档时识别包含图片的段落，为后续格式化提供信息
def _paragraph_has_image(paragraph: Paragraph) -> bool:
    return bool(paragraph._element.findall(".//" + qn("w:drawing")))

# 定义一个函数，检查段落是否包含公式元素，通过查询段落的XML结构，判断是否存在<m:oMath>元素，如果存在则返回True，否则返回False，支持在解析文档时识别包含公式的段落，为后续格式化提供信息
def _paragraph_has_equation(paragraph: Paragraph) -> bool:
    return bool(paragraph._element.findall(".//" + qn("m:oMath")))

# 定义一个函数，解析上传的.docx文件，提取文本块等信息，构建ParsedDocument对象，支持从文档中提取段落和表格信息，识别包含图片和公式的段落，为后续的AI分析和格式化提供结构化的文档表示
def parse_document(docx_path: str | Path) -> ParsedDocument:
    document_path = Path(docx_path)
    document = Document(document_path)
    blocks: list[ParsedBlock] = []
    paragraph_index = 0
    table_index = 0

    for item in _iter_block_items(document):
        block_id = len(blocks)

        if isinstance(item, Paragraph):
            has_image = _paragraph_has_image(item)
            has_equation = _paragraph_has_equation(item)
            content = _normalize_text(item.text)

            if has_image and not content:
                physical_type = "image"
                content = "[IMAGE]"
            elif not content and not has_equation:
                physical_type = "blank"
            elif has_equation and not content:
                physical_type = "equation"
                content = "[EQUATION]"
            else:
                physical_type = "paragraph"

            blocks.append(
                ParsedBlock(
                    block_id=block_id,
                    physical_type=physical_type,
                    content=content,
                    paragraph_index=paragraph_index,
                    has_image=has_image,
                    has_equation=has_equation,
                )
            )
            paragraph_index += 1
            continue

        blocks.append(
            ParsedBlock(
                block_id=block_id,
                physical_type="table",
                content="[TABLE]",
                table_index=table_index,
            )
        )
        table_index += 1

    return ParsedDocument(source_path=document_path, blocks=blocks)
