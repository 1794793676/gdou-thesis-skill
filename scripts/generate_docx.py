"""Render a structured thesis manuscript using the bundled GDOU Word template."""

import argparse
from collections import Counter
from datetime import date
from io import BytesIO
import json
from pathlib import Path
import re
import sys

from docx import Document
from docx.enum.section import WD_HEADER_FOOTER, WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align, WD_TAB_ALIGNMENT
from docx.image.exceptions import InvalidImageStreamError, UnexpectedEndOfFileError, UnrecognizedImageError
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.table import _Cell
from docx.text.paragraph import Paragraph

from check_format import (
    BODY_STYLE, CODE_STYLE, EQUATION_STYLE, EXPECT,
    RE_CITATION, RE_HEADING_CN_NUM, RE_REF_ENTRY, safe_print,
)

TEMPLATE = Path(__file__).resolve().parents[1] / "assets" / "template.docx"
WESTERN = "Times New Roman"
TEXT_WIDTH = 16


def xml(tag, **attributes):
    element = OxmlElement(f"w:{tag}")
    for name, value in attributes.items():
        element.set(qn(f"w:{name}"), str(value))
    return element


def obj(value, where):
    if not isinstance(value, dict):
        raise ValueError(f"{where} 应为对象")
    return value


def array(value, where, minimum=1):
    if not isinstance(value, list) or len(value) < minimum:
        raise ValueError(f"{where} 应为数组，至少包含 {minimum} 项")
    return value


def string(value, where):
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{where} 应为非空字符串")
    return value


def line(value, where):
    value = string(value, where).strip()
    if any(char in value for char in "\r\n\t"):
        raise ValueError(f"{where} 应为单行文字")
    return value


def field(data, key, where, default=None):
    return line(data.get(key, default), f"{where}.{key}")


def title(value, where):
    value = line(value, where).rstrip("。；：，、.!?！？,;:").rstrip()
    if (not value or RE_CITATION.search(value) or RE_HEADING_CN_NUM.match(value)
            or re.match(r"^(?:\d+(?:\.\d+)*|[A-Z]\.\d+(?:\.\d+)*)\s", value)):
        raise ValueError(f"{where} 应填写不带章节序号或引文的标题")
    return value


def font(target, east="宋体", size=12, bold=False, west=WESTERN):
    target.font.name = west
    target.font.size = Pt(size)
    target.font.bold = bold
    target.font.all_caps = False
    target.font.small_caps = False
    target.font.color.rgb = RGBColor(0, 0, 0)
    properties = target._element.get_or_add_rPr()
    fonts = properties.rFonts
    for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme", "csTheme"):
        fonts.attrib.pop(qn(f"w:{attr}"), None)
    for attr, value in (("ascii", west), ("hAnsi", west), ("cs", west), ("eastAsia", east)):
        fonts.set(qn(f"w:{attr}"), value)
    sz_cs = properties.find(qn("w:szCs"))
    if sz_cs is None:
        sz_cs = xml("szCs")
        properties.find(qn("w:sz")).addnext(sz_cs)
    sz_cs.set(qn("w:val"), str(int(size * 2)))


def run(paragraph, text, **style):
    result = paragraph.add_run(text)
    font(result, **style)
    return result


def replace(paragraph, text, **style):
    paragraph.clear()
    return run(paragraph, text, **style)


def cover_line_spacing(paragraph):
    paragraph.paragraph_format.line_spacing = 1.15
    paragraph._p.pPr.insert_element_before(xml("snapToGrid", val="0"), "w:spacing", "w:jc")


def paragraph_format(p, align=Align.JUSTIFY, indent=0, single=False, before=0, after=0):
    fmt = p.paragraph_format
    fmt.alignment = align
    fmt.line_spacing = 1.0 if single else Pt(20)
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.left_indent = Pt(0)
    fmt.right_indent = Pt(0)
    fmt.first_line_indent = Pt(indent * 12)
    props = p._p.get_or_add_pPr()
    if indent:
        props.ind.set(qn("w:firstLineChars"), str(indent * 100))
    props.spacing.set(qn("w:beforeLines"), str(before))
    props.spacing.set(qn("w:afterLines"), str(after))
    props.insert_element_before(xml("snapToGrid", val="0"), "w:spacing")
    fmt.widow_control = True


def heading(doc, text, level=1, *, special=False, directory=False, english=False, abstract=False):
    p = doc.add_paragraph(style=None if directory else f"Heading {level}")
    paragraph_format(p, Align.CENTER if special or directory else Align.LEFT,
                     before=0 if special or directory else 50,
                     after=100 if abstract else (0 if special or directory else 50))
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.keep_together = True
    size = 16 if directory else 15 if special else 12 if level == 3 else 14
    run(p, text, east=WESTERN if english else "黑体", size=size,
        bold=not special or text in ("设计总说明", "INTRODUCTION"))
    return p


def body_paragraph(doc, text, *, english=False, citations=False):
    p = doc.add_paragraph(style=BODY_STYLE)
    paragraph_format(p, indent=2)
    east = WESTERN if english else "宋体"
    cursor = 0
    if citations:
        for match in RE_CITATION.finditer(text):
            if match.start() > cursor:
                run(p, text[cursor:match.start()], east=east)
            run(p, match.group(), east=east).font.superscript = True
            cursor = match.end()
    if cursor < len(text):
        run(p, text[cursor:], east=east)
    return p


def field_code(paragraph, instruction):
    begin = xml("fldChar", fldCharType="begin", dirty="true")
    paragraph.add_run()._r.append(begin)
    instruction_text = xml("instrText")
    instruction_text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instruction_text.text = f" {instruction} "
    paragraph.add_run()._r.append(instruction_text)
    paragraph.add_run()._r.append(xml("fldChar", fldCharType="separate"))
    paragraph.add_run()._r.append(xml("fldChar", fldCharType="end"))


def image(p, base, name, where, width, height=None):
    source = base / name
    try:
        drawing = p.add_run().add_picture(str(source))
    except (OSError, InvalidImageStreamError, UnexpectedEndOfFileError, UnrecognizedImageError) as error:
        raise ValueError(f"{where} 无法读取图片 {name}（请使用有效的 PNG 或 JPEG 文件）") from error
    if not drawing.width or not drawing.height:
        raise ValueError(f"{where} 图片尺寸无效：{name}")
    scale = min(1, Cm(width) / drawing.width)
    if height is not None:
        scale = min(scale, Cm(height) / drawing.height)
    drawing.width = round(drawing.width * scale)
    drawing.height = round(drawing.height * scale)
    return drawing


def cover_and_declaration(doc, cover, declaration, base):
    year = cover.get("year", int(EXPECT["year"]))
    month = cover.get("month")
    if type(year) is not int or not 1000 <= year <= 9999:
        raise ValueError("cover.year 应为四位整数")
    if type(month) is not int or not 1 <= month <= 12:
        raise ValueError("cover.month 应为 1–12 的整数")

    # The bundled template puts a page break between the cover and declaration.
    # Replace that break with a section break and reuse both pages' original layout.
    body = doc.element.body
    cover_end = next(p for p in doc.paragraphs if p._p.xpath(".//w:br[@w:type='page']"))
    decl_end = next(p for p in doc.paragraphs if p._p.xpath("w:pPr/w:sectPr"))
    declaration_elements = list(body)[body.index(cover_end._p) + 1:body.index(decl_end._p)]
    initial = doc.sections[0]._sectPr
    header_ref = initial.get_headerReference(WD_HEADER_FOOTER.FIRST_PAGE)
    cover_section = body.sectPr
    for child in list(cover_section):
        cover_section.remove(child)
    for child in list(initial):
        cover_section.append(child)
    for child in list(body)[body.index(cover_end._p):-1]:
        body.remove(child)
    for rel_id, rel in list(doc.part.rels.items()):
        if rel.reltype in (RT.HEADER, RT.FOOTER) and rel_id != header_ref.rId:
            del doc.part.rels[rel_id]
    for child in cover_section.xpath("w:footerReference|w:pgNumType"):
        cover_section.remove(child)
    section = doc.sections[0]
    first_header = section.first_page_header._element
    year_node = next(node for node in first_header.xpath(".//w:t") if "XXXX届" in node.text)
    year_node.text = year_node.text.replace("XXXX届", f"{year}届")

    title_cn = field(cover, "title_cn", "cover")
    if len(re.sub(r"\s+", "", title_cn)) > 30:
        raise ValueError("cover.title_cn 主标题最多 30 个字，可另填 cover.subtitle_cn")
    title_en = field(cover, "title_en", "cover")
    chinese, english, info = doc.tables
    primary, subtitle = chinese.cell(0, 0).paragraphs
    replace(primary, title_cn, east="黑体", size=22, bold=True)
    if "subtitle_cn" in cover:
        replace(subtitle, "——" + field(cover, "subtitle_cn", "cover").lstrip("—"), east="黑体", size=18, bold=True)
    else:
        subtitle.clear()
    english_title = english.cell(0, 0).paragraphs[0]
    replace(english_title, title_en, size=16)
    # The template's 33 pt line spacing is for a single line. Retain the cell's
    # height and fonts while allowing a real translation to wrap inside it.
    cover_line_spacing(english_title)

    fields = (("student", "student_id"), ("college", "class_name"), ("major",),
              ("degree",), ("advisor", "advisor_title"), ("co_advisor", "co_advisor_title"))
    for row, keys in zip(info.rows, fields):
        row.height = Pt(33)
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for cell in dict.fromkeys(row.cells):
            for p in cell.paragraphs:
                cover_line_spacing(p)
        for cell_index, key in zip((1, 3), keys):
            cell = _Cell(row._tr.tc_lst[cell_index], info)
            value = "" if key.startswith("co_") and key not in cover else field(cover, key, "cover")
            replace(cell.paragraphs[0], value, east="仿宋", size=15)
    date_paragraph = next(p for p in doc.paragraphs if re.fullmatch(r"\s*年\s*月", p.text))
    replace(date_paragraph, f"{year} 年 {month} 月", size=15)
    # Keep the original blank separators, but leave headroom for wrapped
    # titles and personal information instead of reserving full grid lines.
    for element in body[body.index(english._tbl) + 1:-1]:
        if element.tag != qn("w:p"):
            continue
        blank = Paragraph(element, doc)
        if not blank.text.strip():
            paragraph_format(blank, Align.CENTER)
            blank.paragraph_format.line_spacing = Pt(6)
    doc.core_properties.title = title_cn
    doc.core_properties.author = cover["student"].strip()
    doc.core_properties.last_modified_by = ""

    new_section(doc)
    for element in declaration_elements:
        body.sectPr.addprevious(element)
    declaration_paragraphs = [Paragraph(e, doc) for e in declaration_elements if e.tag == qn("w:p")]
    declaration_title = next(p for p in declaration_paragraphs if p.text.strip() == "原创性声明")
    replace(declaration_title, "原创性声明", east="黑体", size=15, bold=True)
    declaration_title.alignment = Align.CENTER
    declaration_text = next(p for p in declaration_paragraphs if p.text.startswith("本人郑重声明"))
    replace(declaration_text, declaration_text.text)
    declaration_text.paragraph_format.line_spacing = 1.5
    if "signature" in declaration:
        signature = next(p for p in declaration_paragraphs if "本人签名" in p.text)
        image(signature, base, field(declaration, "signature", "declaration"), "declaration.signature", 4, 1)
    if "date" in declaration:
        date_text = field(declaration, "date", "declaration")
        try:
            signed = date.fromisoformat(date_text)
        except ValueError as error:
            raise ValueError("declaration.date 应为有效日期，格式为 YYYY-MM-DD") from error
        date_p = next(p for p in declaration_paragraphs if re.fullmatch(r"\s*年\s*月\s*日", p.text))
        replace(date_p, f"{signed.year} 年 {signed.month} 月 {signed.day} 日")
        date_p.alignment = Align.RIGHT
    return year


def new_section(doc, label=None, even_label=None, page_format=None, start=None):
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section_break = Paragraph(section._sectPr.getprevious(), doc)
    paragraph_format(section_break)
    section_break.paragraph_format.line_spacing = Pt(1)
    # Match the marked template on section-opening pages even when their page number is even.
    named_first_page = bool(label and label != even_label)
    section.different_first_page_header_footer = named_first_page
    properties = section._sectPr
    for child in properties.xpath("w:pgNumType|w:docGrid"):
        properties.remove(child)
    if page_format:
        page_num = xml("pgNumType", fmt=page_format)
        if start is not None:
            page_num.set(qn("w:start"), str(start))
        properties.insert_element_before(page_num, "w:cols", "w:docGrid")
    headers = [(section.header, label), (section.even_page_header, even_label)]
    footers = [section.footer, section.even_page_footer]
    if named_first_page:
        headers.append((section.first_page_header, label))
        footers.append(section.first_page_footer)
    for header, text in headers:
        header.is_linked_to_previous = False
        if text:
            p = header.paragraphs[0]
            paragraph_format(p, Align.CENTER, single=True)
            run(p, text, size=10.5)
            p._p.pPr.insert_element_before(
                xml("pBdr"), "w:shd", "w:tabs", "w:snapToGrid", "w:spacing", "w:ind", "w:jc"
            ).append(xml("bottom", val="single", sz="4", space="1", color="000000"))
    for footer in footers:
        footer.is_linked_to_previous = False
        if page_format:
            p = footer.paragraphs[0]
            paragraph_format(p, Align.CENTER, single=True)
            page_run = p.add_run()
            font(page_run, size=10.5)
            field = xml("fldSimple", instr="PAGE", dirty="true")
            p._p.append(field)
            field.append(page_run._r)
    return section


def write_abstract(doc, data, english=False):
    key = "abstract_en" if english else "abstract_cn"
    data = obj(data, key)
    heading(doc, "INTRODUCTION" if english else "设计总说明", special=True, english=english, abstract=True)
    for i, text in enumerate(array(data.get("paragraphs"), f"{key}.paragraphs")):
        body_paragraph(doc, string(text, f"{key}.paragraphs[{i}]"), english=english)
    keywords = array(data.get("keywords"), f"{key}.keywords", 3)
    if len(keywords) > 5:
        raise ValueError(f"{key}.keywords 需要 3–5 个关键词")
    keywords = [line(text, f"{key}.keywords[{i}]") for i, text in enumerate(keywords)]
    if any(";" in text or "；" in text or text[-1] in "。,.，!！?？、:：" for text in keywords):
        raise ValueError(f"{key}.keywords 的分隔符和末尾标点由脚本处理")
    p = doc.add_paragraph()
    paragraph_format(p, Align.LEFT, before=100)
    run(p, "Key words: " if english else "关键词：", east=WESTERN if english else "黑体", bold=True)
    run(p, ("; " if english else "；").join(keywords), east=WESTERN if english else "宋体")


def caption(doc, text, *, table=False):
    p = doc.add_paragraph()
    paragraph_format(p, Align.CENTER, single=True, before=50 if table else 0, after=0 if table else 50)
    p.paragraph_format.keep_with_next = table
    run(p, text, size=10.5)


def write_table(doc, block, where, number):
    headers = array(block.get("headers"), f"{where}.headers")
    rows = array(block.get("rows"), f"{where}.rows")
    cells = [headers]
    for i, row in enumerate(rows):
        if not isinstance(row, list) or len(row) != len(headers):
            raise ValueError(f"{where}.rows[{i}] 需要 {len(headers)} 个单元格")
        cells.append(row)
    caption(doc, f"{number} {field(block, 'caption', where)}", table=True)
    table = doc.add_table(rows=len(cells), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    # The part's automatic width includes the gutter inconsistently across renderers.
    for column in table.columns:
        column.width = Cm(TEXT_WIDTH / len(headers))
    tbl_pr = table._tbl.tblPr
    tbl_width = tbl_pr.find(qn("w:tblW"))
    tbl_width.set(qn("w:type"), "dxa")
    tbl_width.set(qn("w:w"), str(Cm(TEXT_WIDTH).twips))
    borders = tbl_pr.insert_element_before(xml("tblBorders"), "w:tblLayout", "w:tblLook")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(xml(side, val="single", sz="8", color="000000") if side in ("top", "bottom") else xml(side, val="nil"))
    for i, (row, values) in enumerate(zip(table.rows, cells)):
        props = row._tr.get_or_add_trPr()
        props.append(xml("cantSplit"))
        if i == 0:
            props.append(xml("tblHeader"))
        for j, (cell, value) in enumerate(zip(row.cells, values)):
            if not isinstance(value, str):
                raise ValueError(f"{where} 的第 {i + 1} 行第 {j + 1} 列应为字符串")
            cell.width = table.columns[j].width
            p = cell.paragraphs[0]
            paragraph_format(p, Align.CENTER, single=True)
            run(p, value, size=10.5, bold=(i == 0))
            if i == 0:
                cell_borders = xml("tcBorders")
                cell_borders.append(xml("bottom", val="single", sz="4", color="000000"))
                cell._tc.get_or_add_tcPr().append(cell_borders)


def write_blocks(doc, blocks, where, base, prefix, appendix=False):
    counts = Counter()
    second = third = 0
    for i, block in enumerate(array(blocks, where)):
        key = f"{where}[{i}]"
        block = obj(block, key)
        kind = block.get("type")
        if kind == "heading":
            level = block.get("level")
            if type(level) is not int or level not in (2, 3) or (level == 3 and not second):
                raise ValueError(f"{key}.level 应为 2 或 3，三级标题须位于二级标题之后")
            if level == 2:
                second += 1
                third = 0
                number = f"{prefix}.{second}"
            else:
                third += 1
                number = f"{prefix}.{second}.{third}"
            heading(doc, f"{number} {title(block.get('text'), key + '.text')}", level)
        elif kind == "paragraph":
            body_paragraph(doc, string(block.get("text"), f"{key}.text"), citations=True)
        elif kind == "code":
            for text in string(block.get("text"), f"{key}.text").splitlines():
                p = doc.add_paragraph(style=CODE_STYLE)
                paragraph_format(p, Align.LEFT)
                run(p, text)
        elif kind == "figure":
            counts[kind] += 1
            p = doc.add_paragraph()
            paragraph_format(p, Align.CENTER, single=True)
            p.paragraph_format.keep_with_next = True
            drawing = image(p, base, field(block, "path", key), f"{key}.path", TEXT_WIDTH, 22)
            label = field(block, "caption", key)
            drawing._inline.docPr.set("descr", label)
            caption(doc, f"图{'' if appendix else ' '}{prefix}.{counts[kind]} {label}")
        elif kind == "table":
            counts[kind] += 1
            write_table(doc, block, key, f"表{'' if appendix else ' '}{prefix}.{counts[kind]}")
        elif kind == "equation":
            counts[kind] += 1
            p = doc.add_paragraph(style=EQUATION_STYLE)
            paragraph_format(p, Align.LEFT)
            tabs = p.paragraph_format.tab_stops
            tabs.add_tab_stop(Cm(TEXT_WIDTH / 2), WD_TAB_ALIGNMENT.CENTER)
            tabs.add_tab_stop(Cm(TEXT_WIDTH), WD_TAB_ALIGNMENT.RIGHT)
            run(p, f"\t{field(block, 'text', key)}\t（{prefix}.{counts[kind]}）")
        else:
            raise ValueError(f"{key}.type 不受支持：{kind!r}")


def generate(data, base):
    data = obj(data, "论文数据")
    cover = obj(data.get("cover"), "cover")
    declaration = obj(data.get("declaration", {}), "declaration")
    doc = Document(TEMPLATE)
    year = cover_and_declaration(doc, cover, declaration, base)
    common_header = f"广东海洋大学{year}届本科生毕业设计"
    doc.settings.odd_and_even_pages_header_footer = True
    update = xml("updateFields", val="true")
    doc.settings.element.insert_element_before(
        update, "w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat", "w:rsids"
    )

    for level in (1, 2, 3):
        font(doc.styles[f"toc {level}"], bold=(level == 1))
    for name in (BODY_STYLE, CODE_STYLE, EQUATION_STYLE):
        doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH).base_style = doc.styles["Normal"]
    new_section(doc, "设计总说明", common_header, "upperRoman", 1)
    write_abstract(doc, data.get("abstract_cn"))
    new_section(doc, "INTRODUCTION", common_header, "upperRoman")
    write_abstract(doc, data.get("abstract_en"), english=True)
    new_section(doc, "目  录", common_header)
    heading(doc, "目  录", directory=True)
    field_code(doc.add_paragraph(), r'TOC \o "1-3" \h \z')

    new_section(doc, common_header, common_header, "decimal", 1)
    p = doc.add_paragraph()
    paragraph_format(p, Align.CENTER, before=100, after=100)
    run(p, cover["title_cn"].strip(), east="黑体", size=16, bold=True)
    p.paragraph_format.keep_with_next = True
    for text in ("，".join(cover[k].strip() for k in ("major", "student_id", "student")),
                 f"指导教师：{cover['advisor'].strip()}"):
        p = doc.add_paragraph()
        paragraph_format(p, Align.CENTER)
        p.paragraph_format.keep_with_next = True
        run(p, text)
    for i, chapter in enumerate(array(data.get("chapters"), "chapters"), start=1):
        key = f"chapters[{i - 1}]"
        chapter = obj(chapter, key)
        heading(doc, f"{i} {title(chapter.get('title'), key + '.title')}")
        write_blocks(doc, chapter.get("blocks"), key + ".blocks", base, str(i))

    new_section(doc, "参考文献", common_header, "decimal")
    heading(doc, "参考文献", special=True)
    for i, value in enumerate(array(data.get("references"), "references", 0), start=1):
        text = line(value, f"references[{i - 1}]")
        if RE_REF_ENTRY.match(text):
            raise ValueError(f"references[{i - 1}] 的序号由脚本添加，请移除开头的 [n]")
        p = doc.add_paragraph()
        paragraph_format(p, Align.LEFT)
        fmt = p.paragraph_format
        fmt.left_indent = Pt(26.25)
        fmt.first_line_indent = Pt(-26.25)
        p._p.pPr.ind.set(qn("w:leftChars"), "250")
        p._p.pPr.ind.set(qn("w:hangingChars"), "250")
        run(p, f"[{i}] {text}", size=10.5)

    new_section(doc, "致  谢", common_header, "decimal")
    heading(doc, "致  谢", special=True)
    for i, value in enumerate(array(data.get("acknowledgments"), "acknowledgments")):
        body_paragraph(doc, string(value, f"acknowledgments[{i}]"))
    appendices = array(data.get("appendices", []), "appendices", 0)
    if len(appendices) > 26:
        raise ValueError("appendices 最多支持 26 个附录（A–Z）")
    if appendices:
        new_section(doc, "附  录", common_header, "decimal")
        heading(doc, "附  录", special=True)
        for i, appendix in enumerate(appendices):
            key = f"appendices[{i}]"
            appendix = obj(appendix, key)
            letter = chr(ord("A") + i)
            heading(doc, f"附录 {letter} {title(appendix.get('title'), key + '.title')}", 2)
            write_blocks(doc, appendix.get("blocks"), key + ".blocks", base, letter, appendix=True)
    return doc


def main(argv=None):
    parser = argparse.ArgumentParser(description="根据结构化论文内容生成广东海洋大学毕业设计 .docx")
    parser.add_argument("input", type=Path, help="UTF-8 论文内容 JSON")
    parser.add_argument("output", type=Path, help="新建的 .docx 路径")
    args = parser.parse_args(argv)
    if args.output.suffix.lower() != ".docx":
        parser.error("输出文件扩展名必须是 .docx")
    try:
        if args.output.exists():
            raise FileExistsError(f"输出文件已存在：{args.output}")
        data = json.loads(args.input.read_text(encoding="utf-8-sig"))
        doc = generate(data, args.input.resolve().parent)
        buffer = BytesIO()
        doc.save(buffer)
        args.output.parent.mkdir(parents=True, exist_ok=True)
        destination = args.output.open("xb")
        try:
            with destination:
                destination.write(buffer.getbuffer())
        except OSError:
            args.output.unlink()
            raise
    except (ValueError, OSError) as error:
        print(f"生成失败：{error}", file=sys.stderr)
        return 2
    safe_print(f"已生成 {args.output}")
    safe_print("请用 Word 更新整个目录并检查分页。")
    if not {"signature", "date"} <= data.get("declaration", {}).keys():
        safe_print("原创性声明的签名或日期待本人补齐。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
