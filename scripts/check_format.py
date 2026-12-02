# -*- coding: utf-8 -*-
"""
广东海洋大学本科生毕业设计（设计类）格式与要素检查器
=======================================================
依据：
  - assets/ 官方《附件3.广东海洋大学本科生毕业论文（设计）格式模板-带标注版（设计类）》
  - references/format-spec.md（格式规范）
  - references/report-elements.md（软件工程毕业设计内容要素，仅作建议）

用法：
  python check_format.py 论文.docx
  python check_format.py 论文.docx --annotate                 # 生成 *_批注版.docx
  python check_format.py 论文.docx --report 校验报告.md --json checks.json
  python check_format.py 论文.docx --numbering hyphen          # 图表编号用连字符（图3-1）
  python check_format.py 论文.docx --strict                    # 建议级问题升级为 WARNING

只依赖 python-docx。不修改输入文件；批注写入新文件。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter, OrderedDict, defaultdict
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml.ns import qn

# --------------------------------------------------------------------------------------
# 常量 / 期望值
# --------------------------------------------------------------------------------------

CM = 360000  # EMU per cm
PT = 12700   # EMU per pt

ERROR, WARNING, SUGGEST, INFO = "ERROR", "WARNING", "建议", "提示"

LEVEL_ORDER = {ERROR: 0, WARNING: 1, SUGGEST: 2, INFO: 3}

EXPECT = {
    "page": {"w": 21.0, "h": 29.7, "top": 2.5, "bottom": 2.5, "left": 2.5, "right": 2.0, "gutter": 0.5},
    "year": "2027",  # 本届届次：封面与页眉都要写成“2027届”
    "words_main": 10000,  # 校教务〔2026〕36号：工学·计算机类正文主体 ≥1 万字
    "words_abstract": (300, 500),
    "h1": {"east": "黑体", "size": 14.0, "line_pt": 20.0},
    "h2": {"east": "黑体", "size": 14.0, "line_pt": 20.0},
    "h3": {"east": "黑体", "size": 12.0, "line_pt": 20.0},
    "body": {"east": "宋体", "ascii": "Times New Roman", "size": 12.0, "line_pt": 20.0},
}

RE_CAPTION = re.compile(r"^\s*(图|表|式|算法)\s*([A-Z]?\.?\d+)(?:([\.\-．])(\d+))?(\s*)(.*)$")


def parse_caption(text):
    """解析“图 3.1/图3-1/图A.1/图A1 + 标题”。返回 dict 或 None。

    num 统一成点号写法：3.1 / A.1 / A1（附录不带点时保留原样，供 FG-22 判）。
    """
    m = RE_CAPTION.match(text or "")
    if not m:
        return None
    noun, chap, sep, digit = m.group(1), m.group(2), m.group(3), m.group(4)
    num = chap if not digit else f"{chap}.{digit}"
    return {
        "noun": noun,
        "chap": chap,
        "sep": sep or "",
        "digit": digit,
        "num": num,
        "space": m.group(5) or "",
        "title": (m.group(6) or "").strip(),
        "two_part": digit is not None,
        "all": m,
    }

RE_REF_ENTRY = re.compile(r"^\s*[\[［](\d+)[\]］]")
RE_TOC_LINE = re.compile(r"^.{2,}(\t|\.{3,}|…{2,})\s*[IVXLC\d]+\s*$")
BODY_STYLE = "GDOU Body"
CODE_STYLE = "GDOU Code"
EQUATION_STYLE = "GDOU Equation"
RE_CITATION = re.compile(r"[\[［](\d+(?:\s*[-,，、]\s*\d+)*)[\]］]")
RE_REF_TYPE = re.compile(r"\[(J|M|C|N|D|S|P|R|A|Z|G|EB/OL|J/OL|M/OL|C/OL|D/OL|DB/OL|CP/DK)\]")
RE_CJK = re.compile(r"[\u4e00-\u9fff]")

RE_PLACEHOLDER = [
    (r"（第[一二三四]层标题", "模板占位文字“（第X层标题）”"),
    (r"（宋体|（黑体|（Times New Roman", "模板占位文字“（字体说明）”"),
    (r"X{3,}|x{4,}", "未替换的 XXXX 占位符（如“XXXX届”“xxxx专业”）"),
    (r"此处|请在此|在此处|点击此处", "占位提示文字"),
    (r"（专业，学号|（教师姓名|（毕业设计题目|（如有副标题", "模板占位文字（封面/标题说明）"),
    (r"\.{4,}|…{2,}", "省略号/点线占位，请替换为实际内容"),
    (r"（本目录模板仅展示|（正文开始为|（建议同学在书写标题", "模板说明文字未删除"),
]

RE_CODE_HINT = re.compile(
    r"(^\s*(//|#|/\*|\*)|[{}]\s*$|^\s*(public|private|protected|def|class|import|from|package|"
    r"function|const|let|var|@Override|SELECT|INSERT|UPDATE|CREATE|if|for|while|return|RETURN)\b)",
    re.IGNORECASE
)
RE_CODE_PUNCT = re.compile(r"//|/\*|[{};=<>]|::|->|\(\s*\)|\[\s*\]")

# 校教务〔2026〕36号：分述序号后用标点、年份简写、“同上/同左”
RE_CIRCLED = re.compile(r"[⑴⑵⑶⑷⑸⑹⑺⑻⑼⑽①②③④⑤⑥⑦⑧⑨⑩]\s*[，。；：、,.;:]")
RE_SHORT_YEAR = re.compile(r"(?<![\d（(])(\d{2})\s*年(?!代|级|度?)")
RE_SAME_AS_ABOVE = re.compile(r"同上|同左|〃")
RE_HEADING_TITLE_PUNCT = re.compile(r"[。；：，,;:]$")
RE_HEADING_CN_NUM = re.compile(r"^\s*(?:[一二三四五六七八九十]+、|[（(][一二三四五六七八九十]+[）)])")

# 软件工程必备图表（图题关键词 → 要素名）
REQUIRED_FIGURES = OrderedDict([
    ("系统结构图|功能结构图|模块结构图", "系统/功能结构图"),
    ("用例图", "用例图"),
    ("业务流程图|流程图|活动图", "业务流程图/活动图"),
    ("架构图|总体架构|系统架构", "系统架构图"),
    ("包图", "包图"),
    ("类图|实体类图", "类图/实体类图"),
    ("ER图|E-R图|实体关系图|关联关系图", "E-R图（数据库逻辑设计）"),
    ("时序图|顺序图", "时序图（详细设计）"),
    ("界面|截图|页面", "系统界面截图"),
])

CHAPTER_TEMPLATE = OrderedDict([
    (("引言", "绪论", "概述"), {
        "no": 1, "title": "引言/绪论",
        "elements": [
            ("研究背景及意义", r"背景|意义"),
            ("国内外相关研究", r"研究现状|相关研究|国内外|现状"),
            ("本文工作与组织结构", r"本文.{0,6}(简介|结构|组织|工作)|章节安排|全文.{0,4}结构"),
        ],
    }),
    (("技术", "相关技术", "技术选型", "开发框架"), {
        "no": 2, "title": "相关技术/技术选型",
        "elements": [
            ("所用技术 / 开发框架", r"技术|框架|中间件"),
            ("选型理由", r"选型|优势|理由|适用|特点|为什么"),
        ],
    }),
    (("需求分析", "系统需求", "需求"), {
        "no": 3, "title": "需求分析",
        "elements": [
            ("用例图", r"用例图"),
            ("用例规约（用例说明/事件流）", r"用例规约|用例说明|用例描述|基本事件流|事件流|前置条件|后置条件"),
            ("活动图", r"活动图"),
            ("功能性需求", r"功能需求|功能性需求|功能分析"),
            ("非功能性需求", r"非功能"),
        ],
    }),
    (("概要设计", "总体设计", "架构设计", "系统设计"), {
        "no": 4, "title": "概要设计/架构设计",
        "elements": [
            ("架构图", r"架构图|总体架构|系统架构|体系结构"),
            ("包图", r"包图"),
            ("实体类图", r"实体类图|类图"),
        ],
    }),
    (("数据库设计", "数据库"), {
        "no": 5, "title": "数据库设计",
        "elements": [
            ("E-R 图（或表关联关系图）", r"E-?R\s*图|ER图|实体关系图|关联关系|表关联"),
            ("数据库表设计（表结构）", r"表结构|数据表|字段|主键|外键|数据类型"),
        ],
    }),
    (("详细设计",), {
        "no": 6, "title": "详细设计",
        "elements": [
            ("文件/类列表（存放路径）", r"文件列表|类列表|文件清单|目录结构|存放路径|包结构|类.{0,4}列表"),
            ("核心类的详细描述（属性、职责）", r"属性|职责|类描述|类说明|类的详细"),
            ("方法说明（参数、返回值）", r"参数|返回值|入参|出参|方法说明"),
            ("核心时序图", r"时序图|顺序图"),
            ("伪代码/算法", r"伪代码|算法\s*\d|算法伪代码"),
        ],
    }),
    (("系统实现", "实现", "系统展示"), {
        "no": 7, "title": "系统实现",
        "elements": [
            ("系统截图", r"截图|界面|页面"),
            ("模块实现说明", r"实现|模块|功能"),
        ],
    }),
    (("系统测试", "测试", "运行与测试"), {
        "no": 8, "title": "系统测试",
        "elements": [
            ("测试用例表", r"测试用例"),
            ("测试结果", r"测试结果|实际结果|通过|失败"),
        ],
    }),
    (("总结", "结论", "结束语", "体会"), {
        "no": 9, "title": "总结与展望",
        "elements": [
            ("完成的工作", r"总结|完成|实现"),
            ("不足与改进方向", r"不足|改进|展望|局限"),
        ],
    }),
])


# --------------------------------------------------------------------------------------
# 数据结构
# --------------------------------------------------------------------------------------


class Finding:
    __slots__ = ("code", "level", "where", "problem", "basis", "advice", "anchor_idx", "cell")

    def __init__(self, code, level, where, problem, basis="", advice="", anchor_idx=None, cell=None):
        self.code = code
        self.level = level
        self.where = where
        self.problem = problem
        self.basis = basis
        self.advice = advice
        self.anchor_idx = anchor_idx
        self.cell = cell

    def as_dict(self):
        return {"code": self.code, "level": self.level, "where": self.where,
                "problem": self.problem, "basis": self.basis, "advice": self.advice}

    def comment_text(self):
        parts = [f"【{self.code}｜{self.level}】{self.problem}"]
        if self.basis:
            parts.append(f"依据：{self.basis}")
        if self.advice:
            parts.append(f"建议：{self.advice}")
        return "\n".join(parts)


def cm(emu):
    try:
        return round(emu / CM, 2)
    except TypeError:
        return None


def safe_print(*args):
    text = " ".join(str(a) for a in args)
    try:
        print(text)
    except UnicodeEncodeError:
        sys.stdout.write(text.encode("utf-8", "replace").decode("utf-8", "replace") + "\n")


# --------------------------------------------------------------------------------------
# “有效格式”解析：run → 字符样式 → 段落样式链 → docDefaults
# --------------------------------------------------------------------------------------


def _flag(rpr, tag):
    """读取 <w:b/> / <w:caps/> 这类开关属性：元素存在且 val 不是 0/false/off 即为真。"""
    el = rpr.find(qn("w:" + tag))
    if el is None:
        return None
    return el.get(qn("w:val")) not in ("0", "false", "off")


def _rpr_fonts(rpr):
    out = {}
    if rpr is None:
        return out
    rf = rpr.find(qn("w:rFonts"))
    if rf is not None:
        ascii_ = rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi"))
        east = rf.get(qn("w:eastAsia"))
        if ascii_:
            out["ascii"] = ascii_
        if east:
            out["east"] = east
    sz = rpr.find(qn("w:sz"))
    if sz is not None and sz.get(qn("w:val")):
        try:
            out["size"] = int(sz.get(qn("w:val"))) / 2.0
        except ValueError:
            pass
    b = _flag(rpr, "b")
    if b is not None:
        out["bold"] = b
    caps = _flag(rpr, "caps")
    if caps is not None:
        out["caps"] = caps
    small = _flag(rpr, "smallCaps")
    if small is not None:
        out["small_caps"] = small
    color = rpr.find(qn("w:color"))
    if color is not None:
        val = (color.get(qn("w:val")) or "").upper()
        theme = color.get(qn("w:themeColor"))
        if theme or (val and val not in ("AUTO", "000000", "000")):
            out["color"] = val or theme or "theme"
    shd = rpr.find(qn("w:shd"))
    if shd is not None:
        fill = (shd.get(qn("w:fill")) or "").upper()
        if fill and fill not in ("AUTO", "FFFFFF", "FFFFFFFE"):
            out["shading"] = fill
    return out


class DocContext:
    def __init__(self, doc):
        self.doc = doc
        self.styles_el = doc.styles.element
        self.defaults = {}
        try:
            dd = self.styles_el.find(qn("w:docDefaults"))
            self.defaults = _rpr_fonts(dd.find(qn("w:rPrDefault")).find(qn("w:rPr")))
        except Exception:
            pass
        self.blocks = self._iter_blocks()
        self.section_of = self._map_sections()

    def _iter_blocks(self):
        from docx.table import Table
        from docx.text.paragraph import Paragraph
        blocks = []
        for child in self.doc.element.body.iterchildren():
            if child.tag == qn("w:p"):
                blocks.append(Paragraph(child, self.doc))
            elif child.tag == qn("w:tbl"):
                blocks.append(Table(child, self.doc))
        return blocks

    def _map_sections(self):
        """块 index → 所属节号（块 = 段落或表格，与 _iter_blocks 顺序一致）。"""
        mapping, idx, sec = {}, 0, 0
        for child in self.doc.element.body.iterchildren():
            if child.tag in (qn("w:p"), qn("w:tbl")):
                mapping[idx] = sec
                idx += 1
                if self._ends_section(child):
                    sec += 1
        return mapping

    @staticmethod
    def _ends_section(el):
        if el.find(qn("w:sectPr")) is not None:
            return True
        return bool(el.findall(".//" + qn("w:sectPr")))

    def run_font(self, run, para):
        chain = [run._element]
        try:
            if run.style is not None:
                chain.append(run.style.element)
        except Exception:
            pass
        style = para.style
        while style is not None:
            chain.append(style.element)
            style = style.base_style
        merged = {}
        for el in chain:
            rpr = el if el.tag == qn("w:rPr") else el.find(qn("w:rPr"))
            for k, v in _rpr_fonts(rpr).items():
                merged.setdefault(k, v)
        for k, v in self.defaults.items():
            merged.setdefault(k, v)
        return merged

    def para_effective_line(self, para):
        pf = para.paragraph_format
        if pf.line_spacing is not None:
            return pf.line_spacing, pf.line_spacing_rule
        style = para.style
        while style is not None:
            if style.paragraph_format.line_spacing is not None:
                return style.paragraph_format.line_spacing, style.paragraph_format.line_spacing_rule
            style = style.base_style
        return None, None

    def para_spacing_lines(self, para, use_style=True):
        """段前/段后：“行”值（1/100 行）与磅值。返回 (beforeLines, afterLines, beforePt, afterPt)。

        Word 里“0.5 行”常写在样式上（比如“标题 1”样式设 beforeLines=50），段落自身没有
        w:spacing，所以段落取不到时要沿样式链向上找。
        """
        pPr = para._element.find(qn("w:pPr"))
        sp = pPr.find(qn("w:spacing")) if pPr is not None else None
        if sp is None and use_style:
            style = para.style
            while style is not None:
                sp = style.element.find(qn("w:pPr")).find(qn("w:spacing")) \
                    if style.element.find(qn("w:pPr")) is not None else None
                if sp is not None:
                    break
                style = style.base_style
        if sp is None:
            return None, None, None, None

        def num(key):
            v = sp.get(qn("w:" + key))
            try:
                return float(v) if v is not None else None
            except ValueError:
                return None

        bl, al = num("beforeLines"), num("afterLines")
        b, a = num("before"), num("after")
        return (bl, al, b / 20.0 if b is not None else None,
                a / 20.0 if a is not None else None)

    def describe_spacing(self, para):
        bl, al, b, a = self.para_spacing_lines(para)
        def one(lines, pt):
            if lines:
                return f"{lines / 100:g} 行"
            if pt is not None:
                return f"{pt:g} 磅"
            return "未设置"
        return one(bl, b), one(al, a)

    def para_effective_align(self, para):
        if para.alignment is not None:
            return para.alignment
        style = para.style
        while style is not None:
            if style.paragraph_format.alignment is not None:
                return style.paragraph_format.alignment
            style = style.base_style
        return None

    def para_first_indent(self, para):
        pPr = para._element.find(qn("w:pPr"))
        if pPr is not None:
            ind = pPr.find(qn("w:ind"))
            if ind is not None:
                chars = ind.get(qn("w:firstLineChars"))
                if chars:
                    return ("chars", int(chars) / 100.0)
                fl = ind.get(qn("w:firstLine"))
                if fl:
                    return ("pt", int(fl) / 20.0)
        pf = para.paragraph_format
        if pf.first_line_indent is not None:
            return ("pt", pf.first_line_indent / PT)
        return (None, 0.0)


# --------------------------------------------------------------------------------------
# 段落分类
# --------------------------------------------------------------------------------------


def heading_level(para):
    name = (para.style.name or "").lower()
    m = re.match(r"(?:heading|标题)\s*(\d)", name)
    if m:
        return int(m.group(1))
    if name in ("title", "标题"):
        return 1
    return 0


def has_toc_field(paragraph):
    instructions = paragraph._p.xpath(".//w:instrText/text()")
    simple_fields = paragraph._p.xpath(".//w:fldSimple/@w:instr")
    return any(re.match(r"^\s*TOC(?:\s|$)", code, re.I)
               and not re.search(r"\s\\[ac](?:\s|$)", code, re.I)
               for code in ["".join(instructions), *simple_fields])


def looks_like_heading(para, ctx):
    text = para.text.strip()
    if not text or len(text) > 40:
        return 0
    m = re.match(r"^(\d+)(?:\.(\d+))?(?:\.(\d+))?\s*[、\.]?\s*\S", text)
    if not m:
        return 0
    if text.endswith("。") or "，" in text:
        return 0
    lvl = 1 + sum(1 for g in m.groups()[1:] if g)
    fonts = set()
    for r in para.runs[:4]:
        f = ctx.run_font(r, para)
        if f.get("east"):
            fonts.add(f["east"])
    bold_all = all(r.bold for r in para.runs[:4] if r.text.strip()) if para.runs else False
    if fonts & {"黑体", "黑体-简", "微软雅黑"} or bold_all:
        return lvl
    return 0


def classify_paragraphs(ctx):
    kinds = {}
    explicit_styles = {BODY_STYLE: "body", CODE_STYLE: "code", EQUATION_STYLE: "equation"}
    ref_mode = False
    toc_mode = False
    for i, block in enumerate(ctx.blocks):
        if not hasattr(block, "text"):
            kinds[i] = ("table", block)
            continue
        para = block
        text = (para.text or "").strip()
        name = (para.style.name or "")
        low = name.lower()

        if not text:
            kinds[i] = ("blank", para)
            continue
        if "toc" in low or low.startswith("目录"):
            toc_mode = True
            kinds[i] = ("toc", para)
            continue
        if name in explicit_styles:
            kinds[i] = (explicit_styles[name], para)
            continue
        h = heading_level(para) or looks_like_heading(para, ctx)
        if h:
            toc_mode = False
            flat = re.sub(r"\s+", "", text)
            if any(k in flat for k in ("参考文献", "致谢", "附录", "设计总说明", "绪论", "引言")):
                ref_mode = False
            kinds[i] = (f"heading{min(h, 3)}", para)
            continue
        if RE_TOC_LINE.match(text):
            toc_mode = True
            kinds[i] = ("toc", para)
            continue
        if RE_REF_ENTRY.match(text):
            ref_mode = True
            kinds[i] = ("ref_entry", para)
            continue
        cap = parse_caption(text)
        if cap and len(text) <= 60 and not text.endswith("。"):
            kinds[i] = ("fig_caption" if cap["noun"] == "图" else
                        "tab_caption" if cap["noun"] == "表" else "caption_other", para)
            continue
        ratio = sum(1 for c in text if ord(c) < 128) / max(len(text), 1)
        if re.match(r"^(Key\s*words|Keywords|ABSTRACT|Abstract)\b", text):
            kinds[i] = ("ref_entry" if ref_mode else "body", para)
            continue
        if RE_CODE_HINT.search(text) or (ratio > 0.9 and len(text) > 12 and RE_CODE_PUNCT.search(text)):
            kinds[i] = ("code", para)
            ref_mode = False
            continue
        kinds[i] = ("ref_entry" if ref_mode else "body", para)
    return kinds


# --------------------------------------------------------------------------------------
# 检查器
# --------------------------------------------------------------------------------------


class Checker:
    def __init__(self, path, numbering="dot", strict=False, year=None, min_words=None):
        self.path = Path(path)
        self.doc = Document(str(self.path))
        self.ctx = DocContext(self.doc)
        toc_sections = {self.ctx.section_of[i] for i, p in enumerate(self.ctx.blocks)
                        if hasattr(p, "_p") and re.sub(r"\s+", "", p.text) == "目录"}
        self.toc_fields = [i for i, p in enumerate(self.ctx.blocks)
                           if self.ctx.section_of[i] in toc_sections and hasattr(p, "_p") and has_toc_field(p)]
        self.kinds = classify_paragraphs(self.ctx)
        self.findings = []
        self.stats = OrderedDict()
        self.numbering = numbering
        self.strict = strict
        self.year = str(year or EXPECT["year"])
        self.min_words = int(min_words or EXPECT["words_main"])
        self._seen = set()
        # 封面（第1节）与原创性声明区间：不做正文字体/行距检查
        self.cover_sec = 0
        self.decl_range = (10 ** 9, -1)
        idxs = sorted(self.kinds)
        start = None
        for i in idxs:
            obj = self.kinds[i][1]
            text = (obj.text or "") if hasattr(obj, "text") else ""
            if start is None and "郑重声明" in text:
                start = i
            elif start is not None and self.kinds[i][0].startswith("heading"):
                self.decl_range = (start, i - 1)
                break
        if start is not None and self.decl_range[1] < 0:
            self.decl_range = (start, min(start + 40, idxs[-1] if idxs else start))
        # 每节第一个标题块：它之前的内容（如正文首页重复的论文题目）不按正文检查
        self.first_heading = {}
        for i in idxs:
            if not self.kinds[i][0].startswith("heading"):
                continue
            sec = self.ctx.section_of.get(i, 0)
            if sec not in self.first_heading:
                self.first_heading[sec] = i

    def add(self, code, level, where, problem, basis="", advice="", anchor=None):
        key = (code, where, problem)
        if key in self._seen:
            return
        self._seen.add(key)
        if level == SUGGEST and self.strict:
            level = WARNING
        idx = self._block_index_of(anchor) if anchor is not None else None
        self.findings.append(Finding(code, level, where, problem, basis, advice, idx))

    def _block_index_of(self, obj):
        if obj is None:
            return None
        if isinstance(obj, int):
            return obj
        for i, b in enumerate(self.ctx.blocks):
            if b is obj:
                return i
        el = getattr(obj, "_element", None)
        if el is None:
            return None
        cur = el
        while cur is not None and cur.tag != qn("w:tbl"):
            cur = cur.getparent()
        if cur is None:
            return None
        for i, b in enumerate(self.ctx.blocks):
            if getattr(b, "_element", None) is cur:
                return i
        return None

    def section_start(self, sec_index):
        """某节第一个有文字的正文块索引（用于把页眉/页脚类问题挂到对应位置）。"""
        cands = [i for i, s in self.ctx.section_of.items() if s == sec_index]
        for i in sorted(cands):
            block = self.ctx.blocks[i]
            if hasattr(block, "text") and (block.text or "").strip():
                return i
        return min(cands) if cands else None

    @staticmethod
    def _special_heading(text):
        """模板中固定的部分标题：字号/字体/对齐单独规定，其余规则不套用一级标题。"""
        t = re.sub(r"\s+", "", text or "")
        table = {
            "设计总说明": {"size": 15.0, "east": "黑体", "align": "center", "bold": True},
            "introduction": {"size": 15.0, "east": "Times New Roman", "align": "center",
                             "bold": True, "upper": True},
            "INTRODUCTION": {"size": 15.0, "east": "Times New Roman", "align": "center",
                             "bold": True, "upper": True},
            "目录": {"size": 16.0, "east": "黑体", "align": "center", "bold": True},
            "参考文献": {"size": 15.0, "east": "黑体", "align": "center", "bold": False},
            "致谢": {"size": 15.0, "east": "黑体", "align": "center", "bold": False},
            "鸣谢": {"size": 15.0, "east": "黑体", "align": "center", "bold": False},
            "附录": {"size": 15.0, "east": "黑体", "align": "center", "bold": False},
            "原创性声明": {"size": 15.0, "east": "黑体", "align": "center", "bold": True},
            "摘要": {"size": 15.0, "east": "黑体", "align": "center", "bold": True},
            "Abstract": {"size": 15.0, "east": "Times New Roman", "align": "center", "bold": True},
        }
        return table.get(t)

    # ---- 节的作用（用于页码方案检查） ----
    def section_roles(self):
        if getattr(self, "_roles", None):
            return self._roles
        roles = {}
        toc_sections = {self.ctx.section_of[i] for i in self.toc_fields}
        for sec in range(len(self.doc.sections)):
            texts = []
            for i, s in self.ctx.section_of.items():
                if s != sec:
                    continue
                block = self.ctx.blocks[i]
                if hasattr(block, "text"):
                    texts.append(block.text or "")
                else:
                    try:
                        for row in block.rows:
                            for cell in row.cells:
                                texts.append(cell.text)
                    except Exception:
                        pass
            blob = re.sub(r"\s+", "", " ".join(texts))
            titles = {re.sub(r"\s+", "", text).lower() for text in texts}
            toc_like = sum(1 for t in texts if RE_TOC_LINE.match(t.strip()))
            if sec in toc_sections or toc_like >= 3:
                roles[sec] = "toc"
            elif "原创性声明" in titles or "郑重声明" in blob:
                roles[sec] = "decl"
            elif "设计总说明" in titles:
                roles[sec] = "front_cn"
            elif "introduction" in titles:
                roles[sec] = "front_en"
            elif "参考文献" in titles:
                roles[sec] = "refs"
            elif titles & {"致谢", "鸣谢"}:
                roles[sec] = "thanks"
            elif "附录" in titles:
                roles[sec] = "appendix"
            elif re.search(r"^\d+", blob) or "绪论" in blob or "引言" in blob:
                roles[sec] = "body"
            else:
                roles[sec] = "other"
        # 封面：第 0 节（若含原创性声明则仍算封面页所在节）
        roles[0] = roles.get(0) if roles.get(0) in ("decl",) else "cover"
        self._roles = roles
        return roles

    def para_label(self, i):
        para = self.ctx.blocks[i]
        text = (para.text or "").strip().replace("\n", " ")
        sec = self.ctx.section_of.get(i, 0)
        return f"第{i + 1}段/第{sec + 1}节「{text[:24]}」"

    def iter_kind(self, *kinds):
        for i, (kind, obj) in self.kinds.items():
            if kind in kinds and hasattr(obj, "text"):
                yield i, kind, obj

    def first_anchor(self):
        for kind, obj in self.kinds.values():
            if hasattr(obj, "text") and (obj.text or "").strip():
                return obj
        return None

    @staticmethod
    def _describe_line(ls):
        try:
            if hasattr(ls, "pt"):
                return f"{ls.pt:g}磅"
            return f"{float(ls):g}倍"
        except Exception:
            return str(ls)

    # ---------------- PG：页面与分节 ----------------
    def check_page(self):
        e = EXPECT["page"]
        for n, s in enumerate(self.doc.sections, 1):
            got = {"w": cm(s.page_width), "h": cm(s.page_height), "top": cm(s.top_margin),
                   "bottom": cm(s.bottom_margin), "left": cm(s.left_margin),
                   "right": cm(s.right_margin), "gutter": cm(s.gutter)}
            bad = [f"{k}={got[k]}cm≠{e[k]}cm" for k in e if got[k] is not None and abs(got[k] - e[k]) > 0.05]
            if abs((got["w"] or 0) - 21.0) > 0.2 or abs((got["h"] or 0) - 29.7) > 0.2:
                bad.append(f"纸张 {got['w']}×{got['h']}cm 非A4")
            if bad:
                self.add("PG-01", ERROR, f"第{n}节页面设置", "页面设置不符：" + "；".join(bad),
                         "设计类模板：A4，上2.5/下2.5/左2.5/右2.0cm，装订线0.5cm（左）",
                         "页面布局→页面设置→页边距，逐项按模板重设")

        n_sec = len(self.doc.sections)
        if n_sec < 5:
            self.add("PG-02", WARNING, f"全文共 {n_sec} 节",
                     f"分节偏少（{n_sec} 节），难以让前置部分/正文/参考文献/致谢/附录分别编页码与页眉",
                     "模板共 8 节：封面 / 原创性声明 / 设计总说明 / introduction / 目录 / 正文 / 参考文献 / 致谢 / 附录",
                     "在各部分之间插入“分节符（下一页）”；不要删除模板已有的分节符")

        # ---- 页码方案：封面无页码 / 前置罗马数字 / 目录无页码 / 正文阿拉伯从1 ----
        roles = self.section_roles()
        seen_footer = set()
        for n, s in enumerate(self.doc.sections, 1):
            sec = n - 1
            role = roles.get(sec, "other")
            try:
                part_key = id(s.footer.part)
            except Exception:
                part_key = n
            foot_text = " ".join(p.text for p in s.footer.paragraphs).strip()
            has_field = "PAGE" in self._footer_xml(s)
            anchor_idx = self.section_start(sec)
            if part_key not in seen_footer and foot_text and not has_field:
                self.add("PG-03", ERROR, f"第{n}节页脚",
                         f"页脚是手打数字“{foot_text[:12]}”，不是 PAGE 域",
                         "页码必须是 PAGE 域；手打页码在分节后必然错乱",
                         "删除手打数字，改用“插入→页码→页面底端居中”", anchor_idx)
            seen_footer.add(part_key)
            pn = s._sectPr.find(qn("w:pgNumType"))
            fmt = pn.get(qn("w:fmt")) if pn is not None else None
            start = pn.get(qn("w:start")) if pn is not None else None

            if role in ("cover", "decl"):
                if has_field or foot_text:
                    self.add("PG-04", ERROR, f"第{n}节（封面/原创性声明）",
                             "封面（首页）不应有页码",
                             "封面不显示页码；原创性声明页同样不带页码",
                             "取消该节“链接到前一条页眉”后删除页脚内容或页码域", anchor_idx)
            elif role in ("front_cn", "front_en"):
                if not has_field:
                    self.add("PG-03", WARNING, f"第{n}节（前置部分）",
                             "前置部分（设计总说明 / INTRODUCTION）页脚没有页码域",
                             "设计总说明、introduction 用大写罗马数字页码（I、II…）",
                             "插入页码域，并把“页码格式”设为 i,ii…（大写罗马）", anchor_idx)
                if fmt not in ("upperRoman",):
                    self.add("PG-08", WARNING, f"第{n}节（前置部分）页码格式",
                             f"页码格式为 {fmt or '未设置（沿用正文阿拉伯数字）'}，应为大写罗马数字",
                             "设计总说明与 introduction 为罗马数字页码（I、II…）",
                             "“页码→设置页码格式→编号格式”选“I,II,III…”", anchor_idx)
            elif role == "toc":
                if has_field or re.search(r"[IVXLC\d]", foot_text or ""):
                    self.add("PG-09", ERROR, f"第{n}节（目录）",
                             "目录页脚出现了页码",
                             "目录页下方不显示页码；目录条目内正常列出各章页码（含前置部分的罗马数字）",
                             "断开与上一节的页脚链接，清空该节页脚的页码域", anchor_idx)
            else:  # body / refs / thanks / appendix / other
                if not has_field and not foot_text:
                    self.add("PG-03", WARNING, f"第{n}节页脚",
                             "正文部分页脚没有页码域",
                             "正文起用阿拉伯数字页码，从 1 开始",
                             "插入页码域（页面底端居中）", anchor_idx)
                if fmt not in (None, "decimal"):
                    self.add("PG-10", WARNING, f"第{n}节页码格式",
                             f"正文页码格式为 {fmt}，应为阿拉伯数字",
                             "正文用阿拉伯数字（1、2、3…）",
                             "“页码→设置页码格式”选“1,2,3…”", anchor_idx)
                if role == "body" and start not in (None, "1"):
                    self.add("PG-10", WARNING, f"第{n}节页码起始值",
                             f"正文页码起始值为 {start}，应从 1 开始",
                             "正文页码从 1 开始","“页码→设置页码格式→起始页码”填 1", anchor_idx)

        try:
            even = self.doc.settings.element.find(qn("w:evenAndOddHeaders"))
        except Exception:
            even = None
        if even is None:
            self.add("PG-05", WARNING, "文档设置", "未启用“奇偶页不同”",
                     f"模板要求奇偶页页眉不同：奇数页为各部分标题，偶数页为“广东海洋大学{self.year}届本科生毕业设计”",
                     "页面设置→版式→勾选“奇偶页不同”，再分别填写偶数页页眉")

    @staticmethod
    def _footer_xml(section):
        try:
            return section.footer._element.xml
        except Exception:
            return ""

    def check_headers(self):
        keys = ("广东海洋大学", "设计总说明", "introduction", "目录", "参考文献", "致谢", "鸣谢", "附录")
        year = self.year
        empty, xxxx, weird = [], [], []
        for n, s in enumerate(self.doc.sections, 1):
            if n == 1:
                continue
            txt = " ".join(p.text for p in s.header.paragraphs).strip()
            if not txt and self.section_roles().get(n - 1) == "decl":
                continue
            if not txt:
                empty.append(n)
                continue
            if re.search(r"[Xx]{3,}", txt):
                xxxx.append((n, txt))
                continue
            m = re.search(r"(\d{4})\s*届", txt)
            if m and m.group(1) != year:
                weird.append((n, f"{txt[:26]}（届次应为 {year} 届）"))
            elif not any(k in re.sub(r"\s+", "", txt).lower() for k in keys):
                weird.append((n, txt))
        if empty:
            self.add("PG-06", WARNING, "第{}节页眉".format("、".join(map(str, empty))),
                     f"{len(empty)} 节的页眉为空",
                     "前置/正文/参考文献/致谢/附录须各自有对应页眉（奇偶页不同）",
                     f"填写对应标题（“参考文献”“致 谢”“附 录”等）；正文页眉为“广东海洋大学{year}届本科生毕业设计”",
                     self.section_start(empty[0] - 1))
        for n, txt in xxxx:
            self.add("PG-07", WARNING, f"第{n}节页眉", f"页眉含未替换占位符：{txt[:30]}",
                     f"“XXXX届”需改为本届“{year}届”",
                     f"改为“广东海洋大学{year}届本科生毕业设计”", self.section_start(n - 1))
            break
        for n, txt in weird:
            self.add("PG-06", WARNING, f"第{n}节页眉", f"页眉内容可疑：{txt[:34]}",
                     "页眉应为该部分标题或“广东海洋大学{0}届本科生毕业设计”".format(year),
                     "按模板修正页眉文字", self.section_start(n - 1))

    # ---------------- FT：标题与正文 ----------------
    def check_headings(self):
        seen = defaultdict(list)
        for i, kind, para in self.iter_kind("heading1", "heading2", "heading3"):
            lvl = int(kind[-1])
            text = (para.text or "").strip()
            label = self.para_label(i)
            special = self._special_heading(text) if lvl == 1 else None
            exp_size = special["size"] if special else EXPECT[f"h{lvl}"]["size"]
            fonts, ascii_fonts, sizes = set(), set(), set()
            caps_on = False
            for r in para.runs:
                if not r.text.strip():
                    continue
                f = self.ctx.run_font(r, para)
                if f.get("caps") or f.get("small_caps"):
                    caps_on = True
                if f.get("east"):
                    fonts.add(f["east"])
                if f.get("ascii"):
                    ascii_fonts.add(f["ascii"])
                if f.get("size"):
                    sizes.add(f["size"])
                if f.get("color"):
                    self.add("FT-12", WARNING, label,
                             f"标题使用了彩色文字（{f['color']}）",
                             "各级标题一律黑色（黑体/Times New Roman 均用自动色）",
                             "字体颜色设为自动/黑色", para)
            if special is None:
                bad_font = sorted(f for f in fonts if f not in ("黑体", "黑体-简"))
                if bad_font:
                    self.add("FT-01", WARNING, label,
                             f"{lvl}级标题字体为 {','.join(bad_font)}，应为黑体",
                             "第一/二/三层标题均为黑体（14pt/14pt/12pt）",
                             "选中标题→字体改为黑体；避免继承等线/Calibri", para)
            else:
                # 英文标题按“西文字体”判，中文标题按“中文字体”判；
                # 取不到时说明是继承默认字体，不作判定（避免把 TNR 英文标题误判成黑体）
                if special["east"] == "Times New Roman":
                    judged = {f for f in ascii_fonts if f}
                else:
                    judged = {f for f in fonts if f}
                bad_font = sorted(f for f in judged if f not in (special["east"], "黑体-简"))
                if bad_font:
                    self.add("FT-01", WARNING, label,
                             f"“{text[:12]}”标题字体为 {','.join(bad_font)}，应为{special['east']}",
                             "部分标题有专门的字体规定（黑体小三 / Times New Roman 小三）",
                             f"改为 {special['east']}", para)
                align = self.ctx.para_effective_align(para)
                if special.get("align") == "center" and align != WD_ALIGN_PARAGRAPH.CENTER:
                    self.add("FT-13", WARNING, label,
                             f"“{text[:14]}”标题未居中",
                             "设计总说明 / INTRODUCTION / 目录 / 参考文献 / 致谢 / 附录 标题均须居中",
                             "段落→对齐方式→居中", para)
                # 全大写：文本本身大写，或用了“全部大写/小型大写”字符格式（w:caps / w:smallCaps），
                # 后者在 XML 里仍是小写文本，但 Word 显示为大写，不能判错
                if special.get("upper") and text != text.upper() and not caps_on:
                    self.add("FT-14", WARNING, label,
                             "英文设计总说明标题不是全大写（也没用“全部大写”字符格式）",
                             "英文设计总说明标题应写作 INTRODUCTION（全大写、小三、加粗、居中）",
                             "改为 INTRODUCTION，或用“字体→全部大写”", para)
                if special.get("bold"):
                    firsts = [r for r in para.runs if r.text.strip()][:1]
                    if firsts and firsts[0].bold is False:
                        self.add("FT-15", SUGGEST, label,
                                 f"“{text[:12]}”标题未加粗",
                                 "该部分标题为加粗（黑体本身已足够重，加粗与否以模板实例为准）",
                                 "确认与模板一致", para)
            bad_size = sorted(s for s in sizes if abs(s - exp_size) > 0.25)
            if bad_size:
                hint = "部分标题黑体/TNR 小三(15pt)" if special else "一层/二层四号(14pt)，三层小四(12pt)"
                self.add("FT-02", WARNING, label,
                         f"{lvl}级标题为 {','.join(f'{s:g}' for s in bad_size)}pt，应为 {exp_size:g}pt",
                         hint, "按模板统一字号", para)
            ls, rule = self.ctx.para_effective_line(para)
            if special is None and ls is not None and not (hasattr(ls, "pt") and abs(ls.pt - 20.0) < 0.6):
                self.add("FT-03", WARNING, label,
                         f"{lvl}级标题行距为 {self._describe_line(ls)}，应为固定值20磅",
                         "标题行距固定值20磅，段前段后各0.5行", "段落→行距→固定值20磅", para)
            if special is None:
                before, after = self.ctx.describe_spacing(para)
                bl, al, _b, _a = self.ctx.para_spacing_lines(para)
                if not (bl == 50 and al == 50):
                    self.add("FT-16", WARNING, label,
                             f"{lvl}级标题段前/段后为 {before} / {after}，应为 0.5 行 / 0.5 行",
                             "各级标题段前、段后各 0.5 行（Word“段前/段后”单位选“行”，填 0.5）",
                             "段落→缩进和间距→段前 0.5 行、段后 0.5 行（不要用磅）", para)
            m = re.match(r"^(\d+)(?:\.(\d+))?(?:\.(\d+))?", text)
            if m:
                nums = tuple(int(g) for g in m.groups() if g)
                seen[lvl].append(nums)
        for lvl, keys in seen.items():
            dup = [k for k, c in Counter(keys).items() if c > 1]
            if dup:
                ex = "、".join(".".join(map(str, d)) for d in dup[:5])
                self.add("FT-04", ERROR, f"{lvl}级标题编号", f"标题编号重复：{ex}",
                         "章节编号须唯一且连续（1、1.1、1.1.1…）", "核对章节编号，删除重号")

    def check_body(self):
        checked = 0
        for i, kind, para in self.iter_kind("body"):
            text = (para.text or "").strip()
            if len(text) < 8:
                continue
            sec = self.ctx.section_of.get(i, 0)
            if sec == self.cover_sec or self.decl_range[0] <= i <= self.decl_range[1]:
                continue  # 封面 / 原创性声明：版式另有规定（声明为1.5倍行距）
            fh = self.first_heading.get(sec)
            if fh is not None and i < fh and len(text) < 40:
                continue  # 正文首页重复的论文题目行（黑体标题，不算正文）
            checked += 1
            label = self.para_label(i)
            bad_font, bad_size = set(), set()
            for r in para.runs:
                if not r.text.strip():
                    continue
                f = self.ctx.run_font(r, para)
                if f.get("color"):
                    self.add("FT-09", WARNING, label,
                             f"正文使用彩色文字（{f['color']}）",
                             "模板明确：文字、表格、图形中的文字不得采用彩色",
                             "字体颜色改为自动/黑色", para)
                if len(r.text.strip()) < 6:
                    continue  # 短片段（如“关键词：”标签）字体另有规定，跳过
                east = f.get("east")
                if east and east not in ("宋体", "宋体-简") and RE_CJK.search(r.text):
                    bad_font.add(east)
                sz = f.get("size")
                if sz and abs(sz - 12.0) > 0.25:
                    bad_size.add(sz)
            if bad_font:
                self.add("FT-05", WARNING, label,
                         f"正文中文字体为 {','.join(sorted(bad_font))}，应为宋体",
                         "正文中文宋体小四；英文与数字 Times New Roman 小四",
                         "设置中文字体宋体、西文字体 Times New Roman", para)
            if bad_size:
                self.add("FT-06", WARNING, label,
                         f"正文字号为 {','.join(f'{s:g}' for s in sorted(bad_size))}pt，应为小四(12pt)",
                         "正文小四（12pt）", "统一为小四", para)
            ls, rule = self.ctx.para_effective_line(para)
            if ls is None:
                self.add("FT-07", WARNING, label, "正文行距未显式设置（沿用默认值）",
                         "正文行距固定值20磅", "段落→行距→固定值20磅", para)
            elif not (hasattr(ls, "pt") and abs(ls.pt - 20.0) < 0.6):
                self.add("FT-07", WARNING, label,
                         f"正文行距为 {self._describe_line(ls)}，应为固定值20磅",
                         "正文行距固定值20磅", "段落→行距→固定值20磅", para)
            if re.match(r"^(?:关键词\s*[：:]|Key\s*words\s*[:：])", text, re.I):
                continue  # 关键词单独顶格排版
            align = self.ctx.para_effective_align(para)
            if align in (WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT):
                self.add("FT-08", WARNING, label, "正文段落未两端对齐",
                         "正文两端对齐、首行缩进2字符", "段落→对齐方式→两端对齐", para)
            kind_ind, val = self.ctx.para_first_indent(para)
            if kind_ind == "chars" and abs(val - 2.0) > 0.2:
                self.add("FT-08", WARNING, label, f"正文首行缩进 {val:g} 字符，应为2字符",
                         "正文首行缩进2个字符", "段落→特殊格式→首行缩进2字符", para)
            elif kind_ind == "pt" and val > 0 and abs(val - 24.0) > 3.0:
                self.add("FT-08", WARNING, label, f"正文首行缩进 {val:g} 磅，应约24磅（2字符）",
                         "正文首行缩进2个字符", "改用“首行缩进 2 字符”", para)
        self.stats["正文段落数"] = checked

    # ---------------- FG：图 ----------------
    def check_figures(self):
        figs = OrderedDict()
        sep_ok = {"auto": None, "dot": ".", "hyphen": "-"}[self.numbering]
        roles = self.section_roles()
        for i, kind, cap in self.iter_kind("fig_caption"):
            if roles.get(self.ctx.section_of.get(i, 0)) == "toc":
                continue  # 目录/图目录里的“…… 5”行不是图题
            text = (cap.text or "").strip()
            info = parse_caption(text)
            if not info:
                continue
            num = info["num"]
            figs[num] = (i, cap, info["sep"])
            label = self.para_label(i)
            if sep_ok and info["two_part"] and info["sep"] != sep_ok:
                other = "连字符“-”" if sep_ok == "." else "点号“.”"
                self.add("FG-02", WARNING, label, f"图题编号使用了{other}",
                         "设计类模板采用“图 章号.序号”，如“图 2.1”",
                         f"改为“图 {num}”（若学院要求连字符，用 --numbering hyphen）", cap)
            fonts, sizes = set(), set()
            for r in cap.runs:
                f = self.ctx.run_font(r, cap)
                if f.get("east"):
                    fonts.add(f["east"])
                if f.get("size"):
                    sizes.add(f["size"])
            if any(abs(s - 10.5) > 0.25 for s in sizes):
                self.add("FG-03", WARNING, label,
                         f"图题字号 {','.join(f'{s:g}' for s in sorted(sizes))}pt，应为五号(10.5pt)",
                         "图题宋体五号、居中、单倍行距", "设为宋体五号", cap)
            if fonts - {"宋体"}:
                self.add("FG-03", WARNING, label, f"图题字体 {','.join(sorted(fonts))}，应为宋体",
                         "图题宋体五号", "设为宋体五号", cap)
            if self.ctx.para_effective_align(cap) != WD_ALIGN_PARAGRAPH.CENTER:
                self.add("FG-04", WARNING, label, "图题未居中",
                         "图题整体居中置于图的下方", "对齐方式设为居中", cap)
            if not info["title"]:
                self.add("FG-05", ERROR, label, "图题只有编号没有标题",
                         "每幅图均应有标题（图 x.y 空格 名称）", "补全图题文字", cap)
            elif not info["space"]:
                self.add("FG-05", SUGGEST, label, "图序号与图题之间没有空一格",
                         "标注版：序号与标题之间空一格（如“图 2.1 STM32最小系统电路图”）",
                         "编号后加一个半角空格", cap)
        self.stats["图数量"] = len(figs)
        if not figs:
            self.add("FG-01", WARNING, "全文", "未检测到任何图题（“图 x.y 标题”）",
                     "软件工程类设计应含：系统结构图、用例图、架构图/包图、类图、E-R图、时序图、界面截图",
                     "每幅图下方加图题：图 x.y + 空格 + 标题（宋体五号居中）")
        # 图题位置：应在图的下方
        for num, (i, cap, sep) in figs.items():
            above = self._neighbor_drawing(i, -1)
            below = self._neighbor_drawing(i, +1)
            if above is True:
                continue
            if below is True:
                self.add("FG-04", ERROR, self.para_label(i),
                         f"图 {num} 的图题写在了图的上方",
                         "图题整体居中置于图的下方（表题在表的上方）",
                         "把图题移到图片下方", cap)
            elif above is False and below is False:
                self.add("FG-15", SUGGEST, self.para_label(i),
                         f"图 {num} 附近未检测到嵌入图片对象",
                         "图题应紧跟对应图片（图片建议“嵌入型”，图与图题间不空行）",
                         "确认图片已嵌入且图题在其下方", cap)
        self._check_sequence(figs, "图", "FG-06")

        # 正文引用的图/表是否都有题注
        captions = set()
        for kind in ("fig_caption", "tab_caption"):
            for i, k, para in self.iter_kind(kind):
                info = parse_caption((para.text or "").strip())
                if info:
                    captions.add(info["noun"] + info["num"])
        for i, kind, para in self.iter_kind("body"):
            for m in re.finditer(r"([图表])\s*([A-Z]?\.?\d+(?:[\.\-]\d+)?)", para.text or ""):
                noun, num = m.group(1), m.group(2).replace("-", ".")
                if noun + num not in captions:
                    self.add("FG-13", WARNING, self.para_label(i),
                             f"正文引用了“{noun}{m.group(2)}”，但全文没有对应题注",
                             "正文引用的每个图/表都应有题注且编号一致", "补题注或修正引用编号", para)
                    break

    def _neighbor_drawing(self, idx, step):
        """向上下寻找最近的有内容的块，判断其中是否含图片。返回 True/False/None（找不到块）。

        空段落里也可能只放了一张图，所以先判图片、再判是否为空段落。
        """
        keys = sorted(self.kinds)
        pos = keys.index(idx) if idx in keys else None
        if pos is None:
            return None
        j = pos + step
        while 0 <= j < len(keys):
            block = self.ctx.blocks[keys[j]]
            if not hasattr(block, "text"):
                return True  # 邻块是表格，无法判定
            el = block._element
            has_pic = bool(el.findall(".//" + qn("w:drawing")) or el.findall(".//" + qn("w:pict")))
            if has_pic:
                return True
            if (block.text or "").strip():
                return False
            j += step
        return None

    def _check_sequence(self, items, noun, code):
        by_chapter = defaultdict(list)
        for num in items:
            if "." in num:
                ch, seq = num.split(".", 1)
                if seq.isdigit():
                    by_chapter[ch].append(int(seq))
        for ch, seqs in by_chapter.items():
            expect = list(range(1, len(seqs) + 1))
            if sorted(seqs) != expect:
                self.add(code, WARNING, f"{noun}编号（第{ch}章）",
                         f"第{ch}章{noun}编号不连续或重号：{sorted(seqs)}",
                         f"{noun}按章连续编号（{ch}.1、{ch}.2…）", "核对漏号/重号，按顺序重排")

    # ---------------- FG：表 ----------------
    def check_tables(self):
        tabs = OrderedDict()
        sep_ok = {"auto": None, "dot": ".", "hyphen": "-"}[self.numbering]
        for i, (kind, obj) in self.kinds.items():
            if kind != "table":
                continue
            if self.ctx.section_of.get(i, 0) == 0:
                continue  # 封面里的表（题目/信息栏）是固定版式，不做题目、三线表等正文表格检查
            cap_idx = None
            for j in range(i - 1, max(-1, i - 4), -1):
                if j in self.kinds and hasattr(self.ctx.blocks[j], "text"):
                    text = (self.ctx.blocks[j].text or "").strip()
                    if not text:
                        continue
                    info = parse_caption(text)
                    if info and info["noun"] == "表":
                        cap_idx = j
                    break
            anchor = None
            try:
                if obj.rows and obj.rows[0].cells:
                    anchor = obj.rows[0].cells[0].paragraphs[0]
            except Exception:
                anchor = None
            if cap_idx is None:
                self.add("FG-07", WARNING, f"第{i + 1}个块（表格 {len(obj.rows)}行×{len(obj.columns)}列）",
                         "表格上方没有表题（“表 x.y 标题”）",
                         "表题整体居中置于表的上方、宋体五号，序号与标题间空一格",
                         "在表格上方加表题段落", anchor)
            else:
                cap = self.ctx.blocks[cap_idx]
                info = parse_caption((cap.text or "").strip())
                num = info["num"]
                tabs[num] = (cap_idx, cap, info["sep"])
                if sep_ok and info["two_part"] and info["sep"] != sep_ok:
                    other = "连字符“-”" if sep_ok == "." else "点号“.”"
                    self.add("FG-08", WARNING, self.para_label(cap_idx), f"表题编号使用了{other}",
                             "设计类模板采用“表 章号.序号”，如“表 3.1”", f"改为“表 {num}”", cap)
            borders = self._table_borders(obj)
            vertical = {k: v for k, v in borders.items()
                        if k in ("left", "right", "insideV") and v not in ("nil", "none", None)}
            if vertical:
                self.add("FG-09", WARNING, f"第{i + 1}个块（表格）",
                         "表格含竖线或左右外框（{}），不是三线表".format(
                             ", ".join(f"{k}={v}" for k, v in vertical.items())),
                         "标注版：推荐采用三线表（顶线、表头下横线、底线，无竖线）",
                         "去掉所有竖线与左右边框", anchor)
            elif not borders.get("top") or not borders.get("bottom"):
                self.add("FG-09", SUGGEST, f"第{i + 1}个块（表格）",
                         "未检测到显式顶线/底线，三线表样式不确定（可能来自表格样式）",
                         "推荐三线表：顶线、表头下线、底线", "人工确认上下横线", anchor)
            sizes, header_bold = set(), 0
            for ri, row in enumerate(obj.rows):
                for cell in row.cells:
                    for p in cell.paragraphs:
                        for r in p.runs:
                            f = self.ctx.run_font(r, p)
                            if f.get("size"):
                                sizes.add(f["size"])
                            if ri == 0 and f.get("bold"):
                                header_bold += 1
                            if f.get("color"):
                                self.add("FG-14", WARNING, f"第{i + 1}个块（表格）",
                                         "表格中使用彩色文字", "表格中的文字不得采用彩色",
                                         "改为黑色", anchor)
            big = {s for s in sizes if s > 10.6}
            if big:
                self.add("FG-10", WARNING, f"第{i + 1}个块（表格）",
                         f"表内文字 {','.join(f'{s:g}' for s in sorted(big))}pt 超过五号",
                         "表头宋体加粗五号，表内文字五号", "全表字号改为五号", anchor)
            if header_bold == 0 and len(obj.rows) > 1:
                self.add("FG-10", SUGGEST, f"第{i + 1}个块（表格）", "表头未见加粗",
                         "表头宋体加粗五号", "首行设为宋体五号加粗", anchor)
            try:
                s = self.doc.sections[0]
                usable = (s.page_width - s.left_margin - s.right_margin - s.gutter) / CM
                widths = [c.width / CM for c in obj.columns if c.width]
                if widths and sum(widths) > usable + 0.15:
                    self.add("FG-11", SUGGEST, f"第{i + 1}个块（表格）",
                             f"表格总宽 {sum(widths):.1f}cm 超出版心 {usable:.1f}cm",
                             f"表格不得超出版心宽度（{usable:.1f}cm）",
                             "调整列宽或设置为“根据窗口自动调整”", anchor)
            except Exception:
                pass
        self.stats["表数量"] = len(tabs)
        self._check_sequence(tabs, "表", "FG-12")

    def check_table_pagination(self):
        """跨页表：首行是否设置“标题行重复”，续页是否标注“续表”。

        无法真正分页，用行数作启发式：≥6 行要求设置标题行重复；≥10 行提示标注“续表”。
        """
        continued = any("续表" in (getattr(o, "text", "") or "")
                        for k, o in self.kinds.values())
        long_tables = 0
        for i, (kind, obj) in self.kinds.items():
            if kind != "table" or self.ctx.section_of.get(i, 0) == 0:
                continue
            try:
                rows = len(obj.rows)
            except Exception:
                continue
            if rows < 6:
                continue
            anchor = None
            try:
                anchor = obj.rows[0].cells[0].paragraphs[0]
            except Exception:
                pass
            tr = obj.rows[0]._tr.find(qn("w:trPr"))
            repeat = tr is not None and tr.find(qn("w:tblHeader")) is not None
            if rows >= 10:
                long_tables += 1
            if not repeat:
                self.add("FG-17", WARNING, f"第{i + 1}个块（表格 {rows} 行）",
                         "首行没有设置“标题行重复”，表格跨页时表头会丢失",
                         "跨页的表须每页重复表头，并在续页首行写“续表 x.y”",
                         "选中首行→表格工具“布局”→“重复标题行”；续页首行加“续表 x.y”", anchor)
        if long_tables and not continued:
            self.add("FG-18", SUGGEST, "长表格",
                     f"全文有 {long_tables} 张 ≥10 行的表，但没有出现“续表”字样",
                     "跨页的表格在续页首行标注“续表 x.y”，并重复表头",
                     "确认这些表是否跨页；跨页则在续页补“续表 x.y”（判定基于行数，需人工核对）")

    # ---------------- 校教务〔2026〕36号：G1（硬性）/G2（建议级）补充检查 ----------------
    def check_school_gaps(self):
        roles = self.section_roles()

        # G1-2 标题序号顶格（FT-18）
        for i, kind, para in self.iter_kind("heading1", "heading2", "heading3"):
            kind_ind, val = self.ctx.para_first_indent(para)
            ind_left = para.paragraph_format.left_indent
            if (kind_ind == "chars" and val > 0.1) or (kind_ind == "pt" and val > 0.5) or (ind_left and ind_left > 0):
                self.add("FT-18", WARNING, self.para_label(i),
                         "标题有缩进，未顶格",
                         "校教务〔2026〕36号：标题序号均顶格书写（左缩进、首行缩进都应为 0）",
                         "段落→缩进：左 0、特殊格式无", para)
                break

        # G1-3 目录独立成页（ST-35）
        toc_lines = [i for i, (k, o) in self.kinds.items() if k == "toc"] + self.toc_fields
        if toc_lines and not any(r == "toc" for r in roles.values()):
            self.add("ST-35", WARNING, "目录",
                     "目录与前后内容在同一节/同一页，没有独立成页",
                     "校教务〔2026〕36号：目录应独立成页",
                     "在目录前后插入分节符（下一页），页眉设为“目 录”",
                     self.ctx.blocks[toc_lines[0]])

        # 摘要区间（设计总说明 / 摘要 标题 → 关键词）
        heads = [(i, o) for i, k, o in self.iter_kind("heading1", "heading2")]
        abs_range = None
        for idx, (i, head) in enumerate(heads):
            if re.sub(r"\s+", "", head.text or "") in ("设计总说明", "摘要"):
                end = heads[idx + 1][0] if idx + 1 < len(heads) else len(self.ctx.blocks)
                abs_range = (i, end, head)
                break

        if abs_range:
            i0, i1, head = abs_range
            body = []
            for j in range(i0 + 1, i1):
                b = self.ctx.blocks[j]
                if hasattr(b, "text"):
                    t = (b.text or "").strip()
                    if t.startswith("关键词") or t.lower().startswith("key"):
                        break
                    body.append(t)
            joined = " ".join(body)
            # G1-5 摘要中不宜使用图、表（ST-36）
            if re.search(r"[图表]\s*[A-Z]?\.?\d", joined) or "如图" in joined or "见表" in joined:
                self.add("ST-36", WARNING, "设计总说明（摘要）",
                         "摘要里引用了图或表",
                         "校教务〔2026〕36号：摘要中不宜使用图、表、非公知符号",
                         "把图表说明改写成文字表述", head)
            # G2-1 第三人称（ST-38，建议级）
            m = re.search(r"本人|我们|作者认为|笔者认为", joined)
            if m:
                self.add("ST-38", SUGGEST, "设计总说明（摘要）",
                         f"摘要出现第一人称“{m.group(0)}”",
                         "校教务〔2026〕36号：摘要应采用第三人称（“本文研究了……”“结果表明……”）",
                         "改为第三人称表述", head)
            # G2-3 汉字年份（ST-40，建议级）
            m = re.search(r"[一二三四五六七八九〇零]{4}\s*年", joined)
            if m:
                self.add("ST-40", SUGGEST, "设计总说明（摘要）",
                         f"出现汉字年份“{m.group(0)}”",
                         "校教务〔2026〕36号：公元纪年用阿拉伯数字",
                         "改为阿拉伯数字年份", head)

        # G1-6 结论不含图表（ST-37）
        for idx, (i, head) in enumerate(heads):
            flat = re.sub(r"\s+", "", head.text or "")
            if flat in ("结论", "结语") or flat.endswith("总结") or flat.endswith("总结和展望"):
                end = heads[idx + 1][0] if idx + 1 < len(heads) else len(self.ctx.blocks)
                found = None
                for j in range(i + 1, end):
                    b = self.ctx.blocks[j]
                    if not hasattr(b, "text"):
                        found = b
                        break
                    t = (b.text or "").strip()
                    if parse_caption(t) or re.search(r"[图表]\s*[A-Z]?\.?\d", t):
                        found = b
                        break
                if found is not None:
                    self.add("ST-37", WARNING, "结论章",
                             "结论章里出现图表",
                             "校教务〔2026〕36号：结论可以分条列出，但不含图表",
                             "把图表移到前面的章节", found)
                break

        # G1-7 表格须在正文首次提及之后（FG-23）
        tab_caps = [(i, parse_caption((o.text or "").strip())) for i, k, o in self.iter_kind("tab_caption")]
        for i, info in tab_caps:
            if not info:
                continue
            num_re = re.escape(info["num"]).replace(r"\.", r"[.．\-]")
            ref = re.compile(rf"表\s*{num_re}\s*[^\d]")
            first_mention = None
            for j, kind, para in self.iter_kind("body"):
                if ref.search(para.text or ""):
                    first_mention = j
                    break
            if first_mention is None:
                self.add("FG-23", SUGGEST, self.para_label(i),
                         f"正文没有提到“表 {info['num']}”",
                         "校教务〔2026〕36号：表格应紧接在正文首次提及之后，正文也应先提到该表",
                         "在正文补一句“如表 x.y 所示”", self.ctx.blocks[i])
            elif first_mention > i:
                self.add("FG-23", WARNING, self.para_label(i),
                         f"“表 {info['num']}”出现在正文首次提及之前",
                         "校教务〔2026〕36号：表格应紧接正文首次提及之后",
                         "把表移到首次提及之后，或调整正文提及位置", self.ctx.blocks[i])

        # G1-8 附录内章节编号 A.1（FG-24）
        app_secs = [s for s, r in roles.items() if r == "appendix"]
        if app_secs:
            for i, kind, para in self.iter_kind("heading2", "heading3"):
                if self.ctx.section_of.get(i, 0) not in app_secs:
                    continue
                t = (para.text or "").strip()
                m = re.match(r"^(\d+(?:\.\d+)*)\s", t)
                if m:
                    self.add("FG-24", WARNING, self.para_label(i),
                             f"附录内章节用正文式编号“{m.group(1)}”",
                             "校教务〔2026〕36号：附录内章节按“A.1、A.1.1”编号",
                             "改为 A.1 / A.1.1 形式", para)
                    break

        # G1-4 参考文献作者 >3 人须用“等/et al.”（RF-08）
        for i, kind, para in self.iter_kind("ref_entry"):
            text = re.sub(r"^\s*[\[［]\d+[\]］]\s*", "", (para.text or "").strip())
            author_part = re.split(r"[\.．]|\[[JMCNDSPR]\]", text)[0]
            n = len([x for x in re.split(r"[，,]", author_part) if x.strip()])
            if n > 3 and "等" not in author_part and "et al" not in author_part.lower():
                self.add("RF-08", WARNING, self.para_label(i),
                         f"作者列了 {n} 位，超过 3 位",
                         "GB/T 7714-2015（36号引用）：3 人以内全录，超过 3 人只录前 3 位，后加“，等”或“, et al.”",
                         "改为“前三位, 等.”", para)
                break

        # G1-1 引文标注须上标（RF-09）
        for i, kind, para in self.iter_kind("body"):
            for r in para.runs:
                txt = r.text or ""
                if not re.search(r"[\[［]\d+[\]］]", txt):
                    continue
                if not r.font.superscript:
                    self.add("RF-09", WARNING, self.para_label(i),
                             "引文标注 [n] 没有用上标",
                             "校教务〔2026〕36号：序号用半角方括号、以上标形式置于引文结束处右上角",
                             "选中该标注→字体→勾选“上标”", para)
                    break
            else:
                continue
            break

        # G2-2 缩略语首现未注明（ST-39，建议级）
        seen = {}
        cnt = 0
        skip_words = {"HTTP", "HTML", "JSON", "API", "URL", "SQL", "NULL", "END", "BEGIN",
                      "RETURN", "FOR", "IF", "AND", "OR", "NOT", "SELECT", "INSERT", "UPDATE",
                      "TODO", "OK", "ID", "UI", "DB"}
        for i, kind, para in self.iter_kind("body"):
            t = para.text or ""
            if len(t.strip()) < 24 or self.kinds[i][0] == "code":
                continue
            for m in re.finditer(r"\b([A-Z]{2,6})\b", t):
                w = m.group(1)
                if w in seen or w in skip_words:
                    continue
                seen[w] = i
                after = t[m.end():m.end() + 24]
                if "（" not in after and "(" not in after:
                    self.add("ST-39", SUGGEST, self.para_label(i),
                             f"缩略语“{w}”首次出现未见括号全称",
                             "校教务〔2026〕36号：外文缩写首次出现应在括号内注明完整外文全称及中文释义",
                             f"改为“{w}(Full Name，中文名)”", para)
                    cnt += 1
                    break
            if cnt >= 2:
                break

    def _table_borders(self, table):
        info = {}
        tblPr = table._element.find(qn("w:tblPr"))
        if tblPr is None:
            return info
        borders = tblPr.find(qn("w:tblBorders"))
        if borders is None:
            return info
        for tag in ("top", "bottom", "left", "right", "insideH", "insideV"):
            el = borders.find(qn("w:" + tag))
            if el is not None:
                info[tag] = el.get(qn("w:val"))
        return info

    # ---------------- EQ：公式 ----------------
    def check_formulas(self):
        count = 0
        for i, kind, para in self.iter_kind("body", "equation"):
            text = (para.text or "").strip()
            m = re.search(r"[（(]\s*([A-Z]|\d+)([\.\-])(\d+)\s*[）)]\s*$", text)
            if not m or ("=" not in text and kind != "equation"):
                continue
            count += 1
            if self.numbering in ("auto", "dot") and m.group(2) == "-":
                self.add("EQ-01", WARNING, self.para_label(i), "公式编号使用了连字符",
                         "公式按章连续编号，写成（章号.序号），如（3.1）", "改为（章号.序号）", para)
            tab_alignments = {stop.alignment for stop in para.paragraph_format.tab_stops}
            aligned_by_tabs = (para.text.startswith("\t") and para.text.count("\t") == 2
                               and {WD_TAB_ALIGNMENT.CENTER, WD_TAB_ALIGNMENT.RIGHT} <= tab_alignments)
            if not aligned_by_tabs and self.ctx.para_effective_align(para) not in (WD_ALIGN_PARAGRAPH.CENTER, None):
                self.add("EQ-02", WARNING, self.para_label(i),
                         "公式段落未居中（编号应右对齐于行末）",
                         "公式居中排列，编号右对齐于行末圆括号内",
                         "用制表位：居中制表位放公式、右对齐制表位放编号", para)
        self.stats["公式数量"] = count

    # ---------------- RF：参考文献 ----------------
    def _reference_blocks(self):
        """“参考文献”标题下的所有非空段落（不看是否有 [n] 编号）。"""
        start = None
        for i, (kind, obj) in self.kinds.items():
            if not hasattr(obj, "text"):
                continue
            if re.sub(r"\s+", "", obj.text or "") == "参考文献":
                start = i
                break
        if start is None:
            return []
        out = []
        keys = sorted(self.kinds)
        for i in keys[keys.index(start) + 1 :]:
            block = self.ctx.blocks[i]
            if not hasattr(block, "text"):
                out.append((i, block))
                continue
            text = (block.text or "").strip()
            if self.kinds[i][0].startswith("heading") and text:
                break  # 到了下一部分（致谢/附录…）
            if re.sub(r"\s+", "", text) in ("致谢", "鸣谢", "附录"):
                break
            if text:
                out.append((i, block))
        return out

    def check_references(self):
        numbered = [(i, p) for i, k, p in self.iter_kind("ref_entry")]
        if numbered:
            entries = numbered
        else:
            # 没有 [n] 编号时，仍按“参考文献”标题下的段落统计，并提示补编号
            cand = [(i, p) for i, p in self._reference_blocks()
                    if len((p.text or "").strip()) >= 14]
            entries = cand
            if cand:
                self.add("RF-01", ERROR, "参考文献",
                         f"“参考文献”下有 {len(cand)} 条文献，但没有顺序编码 [1][2][3]…",
                         "GB/T 7714-2015 顺序编码制：文献按正文引用顺序编号，正文用上标 [n] 标注",
                         "每条前加 [n]（与正文引用序号一致），并改为悬挂缩进", cand[0][1])
            else:
                self.add("RF-01", ERROR, "全文", "未检测到参考文献条目（形如“[1] 作者. 题名[J]. …”）",
                         "GB/T 7714-2015 顺序编码制，正文以上标 [n] 标注引用",
                         "在“参考文献”标题下按引用顺序列出，≥10 篇、外文≥2 篇")
                return
        total = len(entries)
        self.stats["参考文献数量"] = total
        foreign = 0
        for i, para in entries:
            text = (para.text or "").strip()
            if len(RE_CJK.findall(text)) <= 2:
                foreign += 1
            if not RE_REF_TYPE.search(text):
                self.add("RF-02", WARNING, self.para_label(i),
                         "参考文献缺少文献类型标识（[J]/[M]/[C]/[D]/[S]/[P]/[N]/[EB/OL]…）",
                         "GB/T 7714-2015：题名后须标注文献类型", "补文献类型标识", para)
            if not re.search(r"\d{4}", text):
                self.add("RF-03", SUGGEST, self.para_label(i), "参考文献未检测到出版年",
                         "GB/T 7714-2015 要求著录年、卷(期)、起止页码", "补年份/卷期/页码", para)
        if total < 10:
            self.add("RF-04", ERROR, "参考文献列表", f"参考文献仅 {total} 篇，少于 10 篇",
                     "校教务〔2026〕36号：参考文献总数不少于 10 篇，其中外文不少于 2 篇",
                     "补充文献（优先近5年、含外文）", entries[0][1])
        if foreign < 2:
            self.add("RF-05", ERROR, "参考文献列表",
                     f"外文文献约 {foreign} 篇（按中文少于3字判定），少于 2 篇",
                     "校教务〔2026〕36号：外文文献不少于 2 篇",
                     "补充英文期刊/会议论文", entries[0][1])

        cited = set()
        for i, kind, para in self.iter_kind("body", "heading1", "heading2", "heading3"):
            for m in RE_CITATION.finditer(para.text or ""):
                for part in re.split(r"[，,、]", m.group(1)):
                    part = part.strip()
                    if "-" in part:
                        try:
                            a, b = part.split("-")
                            cited.update(range(int(a), int(b) + 1))
                        except ValueError:
                            pass
                    elif part.isdigit():
                        cited.add(int(part))
        nums = set()
        for i, para in entries:
            m = RE_REF_ENTRY.match((para.text or "").strip())
            if m:
                nums.add(int(m.group(1)))
        if not numbered:
            return  # 没有编号时 RF-01 已说明，不再重复报“引用对不上”
        missing = sorted(n for n in cited if n not in nums)
        if missing:
            self.add("RF-06", ERROR, "正文引用",
                     "正文引用了 [{}]，但参考文献列表没有这些编号".format("],[".join(map(str, missing[:8]))),
                     "顺序编码制：正文引用编号与文献表须一一对应", "补文献或修正引用编号", entries[0][1])
        uncited = sorted(n for n in nums if n not in cited)
        if uncited and cited:
            self.add("RF-07", WARNING, "参考文献列表",
                     f"{len(uncited)} 篇文献未被正文引用（如 [{'],['.join(map(str, uncited[:6]))}]）",
                     "顺序编码制要求每条文献都在正文中被引用", "在正文补引用或删除该文献", entries[0][1])

    # ---------------- ST：各部分先后顺序 ----------------
    def check_part_order(self):
        """封面 → 原创性声明 → 设计总说明 → INTRODUCTION → 目录 → 正文 → 参考文献 → 致谢 → 附录。"""
        labels = [("原创性声明", "原创性声明"), ("设计总说明", "设计总说明"),
                  ("introduction", "英文设计总说明"), ("目录", "目录"),
                  ("参考文献", "参考文献"), ("致谢", "致谢"), ("鸣谢", "致谢"),
                  ("附录", "附录")]
        pos = OrderedDict()
        for i in sorted(self.kinds):
            kind, obj = self.kinds[i]
            if not hasattr(obj, "text"):
                continue
            flat = re.sub(r"\s+", "", obj.text or "").lower()
            for key, label in labels:
                if flat == key.lower() and label not in pos:
                    pos[label] = (i, obj)
        # 目录必须在两个摘要之后
        if "目录" in pos and "设计总说明" in pos and pos["目录"][0] < pos["设计总说明"][0]:
            self.add("ST-24", ERROR, "前置部分顺序",
                     "“目录”排在了“设计总说明”之前",
                     "顺序应为：封面 → 原创性声明 → 设计总说明 → INTRODUCTION → 目录 → 正文",
                     "把目录整节（含分节符）移到 INTRODUCTION 之后、正文之前", pos["目录"][1])
        if "目录" in pos and "英文设计总说明" in pos and pos["目录"][0] < pos["英文设计总说明"][0]:
            self.add("ST-24", ERROR, "前置部分顺序",
                     "“目录”排在了英文设计总说明（INTRODUCTION）之前",
                     "顺序应为：封面 → 原创性声明 → 设计总说明 → INTRODUCTION → 目录 → 正文",
                     "把目录整节移到 INTRODUCTION 之后", pos["目录"][1])
        # 文后顺序：参考文献 → 致谢 → 附录
        tail = [(k, v) for k, v in pos.items() if k in ("参考文献", "致谢", "附录")]
        tail.sort(key=lambda kv: kv[1][0])
        names = [k for k, _ in tail]
        if names and names != sorted(names, key=lambda n: ["参考文献", "致谢", "附录"].index(n)):
            self.add("ST-25", SUGGEST, "文后部分顺序",
                     "文后顺序为：" + " → ".join(names),
                     "模板顺序：参考文献 → 致 谢 → 附 录",
                     "按模板调整三部分先后；若学院另有规定可忽略", tail[0][1][1])

    # ---------------- ST：部分标题样式与用词 ----------------
    def check_part_headings(self):
        wanted = OrderedDict([
            ("设计总说明", "设计总说明"), ("introduction", "英文设计总说明"),
            ("abstract", "英文摘要（应改为 INTRODUCTION）"), ("摘要", "中文摘要（应改为 设计总说明）"),
            ("目录", "目录"), ("参考文献", "参考文献"),
            ("致谢", "致谢"), ("鸣谢", "致谢（模板用“致谢”，不是“鸣谢”）"),
            ("附录", "附录"), ("原创性声明", "原创性声明"),
        ])
        found = {}
        for i, (kind, obj) in self.kinds.items():
            if not hasattr(obj, "text"):
                continue
            flat = re.sub(r"\s+", "", obj.text or "").lower()
            for key, label in wanted.items():
                if flat == key.lower() and key not in found:
                    found[key] = (i, kind, obj)
        for key, (i, kind, obj) in found.items():
            label = wanted[key]
            if key in ("目录", "原创性声明"):
                continue  # 模板目录不收录这两个标题
            if not kind.startswith("heading"):
                self.add("ST-22", WARNING, self.para_label(i),
                         f"“{label}”用的是正文样式（不是“标题 1”），自动目录不会收录它",
                         "官方模板的目录里是含“附 录 / 参考文献 / 致 谢”这些条目的：正文样式不会进自动目录，"
                         "页眉也无法按“该节标题”自动对应",
                         "若要自动目录：选中该行→应用“标题 1”，再更新目录域；若目录是手打的，本条可忽略",
                         obj)
            if key == "鸣谢":
                self.add("ST-23", SUGGEST, self.para_label(i),
                         "模板用“致 谢”，本文写成“鸣  谢”",
                         "格式模板与页眉均为“致 谢”",
                         "改成“致  谢”，并把页眉、目录一并更新", obj)
            if key in ("摘要", "abstract"):
                right = "设计总说明" if key == "摘要" else "INTRODUCTION"
                self.add("ST-34", WARNING, self.para_label(i),
                         f"用了“{obj.text.strip()[:12]}”作{'中文' if key == '摘要' else '英文'}摘要标题",
                         f"已确认的标准：摘要标题只认“设计总说明 / INTRODUCTION”，不用“摘要 / ABSTRACT”",
                         f"标题改为“{right}”（目录、页眉一并改）", obj)

    # ---------------- ST：目录条目格式 ----------------
    def check_toc_format(self):
        toc = [(i, o) for i, k, o in self.iter_kind("toc")]
        if not toc:
            return
        bad_size, bad_bold, no_page = [], [], []
        for i, para in toc:
            text = (para.text or "").strip()
            if not re.search(r"[IVXLC\d]\s*$", text):
                no_page.append((i, para))
            sizes, bolds = set(), []
            for r in para.runs:
                if not r.text.strip():
                    continue
                f = self.ctx.run_font(r, para)
                if f.get("size"):
                    sizes.add(f["size"])
                bolds.append(bool(f.get("bold")))
            if sizes and any(abs(s - 12.0) > 0.3 for s in sizes):
                bad_size.append((i, para, sorted(sizes)))
            # 一级条目（行首是数字且无小数点）应按模板加粗
            if re.match(r"^\s*\d+\s+\S", text) and bolds and not any(bolds):
                bad_bold.append((i, para))
        if no_page:
            self.add("ST-27", WARNING, "目录",
                     f"{len(no_page)} 个目录条目后面没有页码",
                     "目录每项后都要标明页码（与正文实际页码一致）",
                     "用自动目录并更新域，或手工补页码", no_page[0][1])
        if bad_size:
            self.add("ST-27", WARNING, "目录",
                     f"{len(bad_size)} 个目录条目字号不是小四（如 {','.join(f'{s:g}' for s in bad_size[0][2])}pt）",
                     "目录：章节序号 Times New Roman 小四、章标题宋体加粗小四、其余宋体小四",
                     "按模板统一目录字号为小四（12pt）", bad_size[0][1])
        if bad_bold:
            self.add("ST-27", SUGGEST, "目录",
                     f"{len(bad_bold)} 个一级目录条目未加粗",
                     "目录里“章的标题”用宋体加粗小四，其余宋体小四",
                     "把这些条目设为加粗", bad_bold[0][1])

    # ---------------- ST：前置部分 / 目录 / 占位 / 代码 / 字数 ----------------
    def check_front_matter(self):
        cn_kw = en_kw = None
        for i, kind, para in self.iter_kind("body", "heading1", "heading2"):
            t = (para.text or "").strip()
            if re.match(r"^关键词\s*[：:]?", t) and cn_kw is None:
                cn_kw = (i, para)
            if re.match(r"^Key\s*words", t, re.IGNORECASE) and en_kw is None:
                en_kw = (i, para)
        if cn_kw:
            i, para = cn_kw
            body = re.sub(r"^关键词\s*[：:\s]*", "", para.text.strip())
            kws = [k for k in re.split(r"[；;，,、]", body) if k.strip()]
            if not 3 <= len(kws) <= 5:
                self.add("ST-01", WARNING, self.para_label(i), f"中文关键词 {len(kws)} 个，应为3~5个",
                         "关键词3~5个，之间用中文全角分号“；”，末词后不加标点", "按模板增删", para)
            if re.search(r"[；;]\s*$", body):
                self.add("ST-02", WARNING, self.para_label(i), "最后一个关键词后面有标点",
                         "最后一个关键词后不加标点", "删除结尾分号", para)
            if ";" in body and "；" not in body:
                self.add("ST-03", WARNING, self.para_label(i), "中文关键词用了英文半角分号",
                         "中文关键词之间用中文全角分号“；”", "替换为全角分号", para)
            label = "关键词："
            m = re.match(r"^(关键词)\s*[：:]", para.text.strip())
            if m:
                first = para.runs[0] if para.runs else None
                bold = first.bold if first is not None else None
                if bold is False:
                    self.add("ST-16", SUGGEST, self.para_label(i), "“关键词：”标签未加粗",
                             "标注版：标签“关键词：”为黑体小四（顶格、后接冒号）",
                             "把“关键词：”设为黑体小四加粗，具体关键词宋体小四", para)
        else:
            self.add("ST-04", ERROR, "前置部分", "未找到“关键词：”段落",
                     "设计总说明须有“关键词：”（黑体小四顶格、后接冒号）",
                     "按模板补写3~5个关键词")
        if en_kw:
            i, para = en_kw
            body = re.sub(r"^Key\s*words\s*[:：]\s*", "", para.text.strip(), flags=re.IGNORECASE)
            kws = [k for k in body.split(";") if k.strip()]
            if not 3 <= len(kws) <= 5:
                self.add("ST-05", WARNING, self.para_label(i), f"英文关键词 {len(kws)} 个，应为3~5个",
                         "Key words 3~5个，半角分号“;”+一个空格分隔", "按模板调整", para)
            if "；" in body:
                self.add("ST-05", WARNING, self.para_label(i), "英文关键词用了中文全角分号",
                         "英文关键词用半角分号“;”后加一个空格", "替换为半角分号", para)
        else:
            self.add("ST-06", WARNING, "前置部分", "未找到“Key words:”段落",
                     "英文设计总说明须有 Key words（Times New Roman 小四，标签加粗）", "补写英文关键词")

        toc_lines = [i for i, (k, o) in self.kinds.items() if k == "toc"]
        heads = [(i, (o.text or "").strip()) for i, k, o in
                 self.iter_kind("heading1", "heading2", "heading3")]
        if not toc_lines and self.toc_fields:
            self.add("ST-27", WARNING, "目录", "目录域待更新，尚无可检查的条目和页码",
                     "目录列至三级，每项应显示实际页码",
                     "在 Word 中右键目录 → 更新域 → 更新整个目录", self.toc_fields[0])
        elif not toc_lines:
            self.add("ST-07", ERROR, "目录", "未检测到目录条目（“…… 1”式）",
                     "目录列至三级标题，标题“目录”黑体三号加粗居中，每项标明页码",
                     "用“引用→目录”自动生成，不要手打")
        elif heads:
            toc_text = re.sub(r"\s+", "", " ".join((self.ctx.blocks[i].text or "") for i in toc_lines)).lower()
            # 目录与标题比对时不区分大小写（“introduction”与目录里的“INTRODUCTION”视为一致）
            missing = [t for _, t in heads if re.sub(r"\s+", "", t)[:14].lower() not in toc_text]
            if missing:
                self.add("ST-08", WARNING, "目录",
                         f"{len(missing)} 个标题未出现在目录中（如“{missing[0][:20]}”）",
                         "目录须与正文标题自动对应", "右键目录→更新域→更新整个目录",
                         self.ctx.blocks[toc_lines[0]])
        self.stats["一级标题"] = [t for i, k, o in self.iter_kind("heading1")
                              for t in [(o.text or "").strip()]][:12]

    def check_placeholders(self):
        for i, (kind, obj) in self.kinds.items():
            if not hasattr(obj, "text"):
                continue
            text = obj.text or ""
            for pat, desc in RE_PLACEHOLDER:
                if re.search(pat, text):
                    self.add("ST-09", WARNING, self.para_label(i), f"存在{desc}",
                             "模板占位/说明文字在实际提交前必须删除或替换",
                             "按实际内容替换，模板中的说明文字全部删除", obj)
                    break

    def check_code(self):
        n = 0
        for i, kind, para in self.iter_kind("code"):
            n += 1
            for r in para.runs:
                if not r.text.strip():
                    continue
                f = self.ctx.run_font(r, para)
                ascii_f = f.get("ascii") or f.get("east") or ""
                if ascii_f and ascii_f not in ("Times New Roman", "宋体"):
                    self.add("FT-10", WARNING, self.para_label(i),
                             f"代码段字体为 {ascii_f}，应为 Times New Roman",
                             "代码按英文处理：Times New Roman 小四、固定值20磅",
                             "代码段字体改为 Times New Roman（不要用 Consolas 等等宽字体）", para)
                    break
                if f.get("shading"):
                    self.add("FT-11", WARNING, self.para_label(i), f"代码段带底纹（{f['shading']}）",
                             "禁止灰色底纹与彩色高亮", "清除字符/段落底纹", para)
                    break
        self.stats["代码段数量"] = n

    def check_word_count(self):
        cjk = 0
        for i, (kind, obj) in self.kinds.items():
            if not hasattr(obj, "text") or kind in ("toc", "blank"):
                continue
            cjk += len(RE_CJK.findall(obj.text or ""))
        for t in self.doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    cjk += len(RE_CJK.findall(cell.text))
        self.stats["中文字数（估算）"] = cjk

    # ---------------- ST：封面 / 原创性声明 ----------------
    def _cover_texts(self):
        """封面所在节的所有文字（含表格单元格）。"""
        sec = 0
        out = []
        for i, s in self.ctx.section_of.items():
            if s != sec:
                continue
            block = self.ctx.blocks[i]
            if hasattr(block, "text"):
                out.append(block.text or "")
            else:
                try:
                    for row in block.rows:
                        for cell in row.cells:
                            out.append(cell.text)
                except Exception:
                    pass
        return [t for t in out if t.strip()]

    def check_cover(self):
        year = self.year
        texts = self._cover_texts()
        blob = re.sub(r"\s+", "", " ".join(texts))
        anchor = self.section_start(0)
        if not blob:
            self.add("ST-17", ERROR, "封面", "未检测到封面内容",
                     "封面必须使用 assets 中官方模板的封面页（不得自制）",
                     "把官方模板的封面页整页复制过来，只改个人信息", anchor)
            return
        need = OrderedDict([
            ("学生姓名", "学生姓名"), ("学号", "学号"), ("所在学院", "所在学院"),
            ("班级", "班级"), ("所在专业", "所在专业"), ("申请学位", "申请学位"),
            ("指导教师", "指导教师"), ("职称", "职称"),
        ])
        missing = [label for key, label in need.items() if key not in blob]
        if missing:
            self.add("ST-17", ERROR, "封面信息栏",
                     "封面缺少官方模板中的信息项：" + "、".join(missing),
                     "封面须与官方模板一致：学生姓名/学号/所在学院/班级/所在专业/申请学位/指导教师（职称）/副指导教师（职称）",
                     "按模板补全，不要自行增删信息行", anchor)
        if "答辩时间" in blob or "答辩日期" in blob:
            self.add("ST-18", ERROR, "封面",
                     "封面出现“答辩时间/答辩日期”行",
                     "本版官方模板封面已删除该行，不得自行添加",
                     "删除该行（答辩时间由学院统一填写在成绩评定页）", anchor)
        m = re.search(r"(\d{4})\s*届", blob)
        # 届次可能只写在封面页的页眉（“2025届本科生毕业设计”），要一并算作“已写”
        header_year = self._cover_header_year()
        if not m and header_year:
            m = re.match(r"(\d{4})", header_year)
        if not m:
            self.add("ST-19", WARNING, "封面",
                     f"封面（含封面页页眉）未写届次（应为“{year}届本科生毕业设计”）",
                     f"本届为 {year} 届，封面与页眉的届次必须一致",
                     f"在封面页页眉改为“{year}届本科生毕业设计”", anchor)
        elif m.group(1) != year:
            self.add("ST-19", ERROR, "封面",
                     f"封面届次为“{m.group(1)}届”，本届应为“{year}届”",
                     "届次与页眉、封面必须统一到本届",
                     f"改为“{year}届本科生毕业设计”", anchor)

        self.check_cover_fonts()

    def _cover_header_year(self):
        """封面页页眉里的届次（首页页眉与普通页眉都看）。"""
        try:
            sec = self.doc.sections[0]
        except IndexError:
            return None
        for part in (getattr(sec, "first_page_header", None), getattr(sec, "header", None)):
            if part is None:
                continue
            txt = " ".join(p.text for p in part.paragraphs)
            m = re.search(r"(\d{4})\s*届", txt)
            if m:
                return m.group(1)
        return None

    def check_cover_fonts(self):
        """封面三块文字的规定：中文题目 黑体加粗二号；英文题目 TNR 三号不加粗；个人信息 仿宋小三。"""
        cover_blocks = [i for i, s in self.ctx.section_of.items() if s == 0]
        paras = []
        for i in sorted(cover_blocks):
            block = self.ctx.blocks[i]
            if hasattr(block, "text"):
                paras.append((i, block))
            else:
                try:
                    for row in block.rows:
                        for cell in row.cells:
                            for p in cell.paragraphs:
                                if (p.text or "").strip():
                                    paras.append((-1, p))
                except Exception:
                    pass
        if not paras:
            return
        def judge(role, p, exp, basis):
            if p is None:
                return
            fonts, ascii_fonts, sizes, bold = set(), set(), set(), None
            for r in p.runs:
                if not r.text.strip():
                    continue
                f = self.ctx.run_font(r, p)
                if f.get("east"):
                    fonts.add(f["east"])
                if f.get("ascii"):
                    ascii_fonts.add(f["ascii"])
                if f.get("size"):
                    sizes.add(f["size"])
                if bold is None:
                    bold = f.get("bold")
            judged = ascii_fonts if exp.get("ascii") else fonts
            want = exp.get("ascii") or exp.get("east")
            bad = sorted(x for x in judged if x and x != want)
            bad_size = sorted(s for s in sizes if abs(s - exp["size"]) > 0.3)
            problems = []
            if bad:
                problems.append(f"字体为 {','.join(bad)}（应为 {want}）")
            if bad_size:
                problems.append(f"字号为 {','.join(f'{s:g}' for s in bad_size)}pt（应为 {exp['size']:g}pt）")
            if exp["bold"] and bold is False:
                problems.append("未加粗")
            if not exp["bold"] and bold is True:
                problems.append("不应加粗")
            if problems:
                self.add("ST-26", WARNING, f"封面·{role}",
                         "；".join(problems), basis,
                         f"按模板设置：{basis}", p)
            if role == "中文题目":
                n = len(re.sub(r"\s+", "", p.text or ""))
                if n > 30:
                    self.add("ST-28", WARNING, f"封面·中文题目（{n} 字）",
                             f"论文题目 {n} 个字，超过 30 字",
                             "校教务〔2026〕36号：标题字数一般不宜超过 30 个字，必要时用主标题+副标题",
                             "压缩题目，或拆成主标题与副标题", p)

        info_re = re.compile(r"^(学生姓名|学号|所在学院|班级|所在专业|申请学位|指导教师|副指导教师|职称)$")

        # 官方封面是固定版式：第 1 张表=中文题目、第 2 张表=英文题目、第 3 张表=信息栏。
        tables = [self.ctx.blocks[i] for i in sorted(cover_blocks)
                  if not hasattr(self.ctx.blocks[i], "text")]

        def first_para(tbl):
            try:
                for row in tbl.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            if (p.text or "").strip():
                                return p
            except Exception:
                pass
            return None

        title_cn = first_para(tables[0]) if len(tables) >= 1 else None
        title_en = first_para(tables[1]) if len(tables) >= 2 else None
        if title_cn is None or title_en is None:
            # 兜底：非表格版封面，按文字特征猜
            cand_cn = [(i, p) for i, p in paras
                       if len(re.findall(r"[\u4e00-\u9fff]", p.text or "")) >= 8
                       and not info_re.match((p.text or "").strip())]
            cand_en = [(i, p) for i, p in paras
                       if re.match(r"^[A-Za-z][A-Za-z\s,:;\-]{12,}$", (p.text or "").strip())]
            title_cn = title_cn or (cand_cn[0][1] if cand_cn else None)
            title_en = title_en or (cand_en[0][1] if cand_en else None)
        judge("中文题目", title_cn, {"east": "黑体", "size": 22.0, "bold": True},
              "中文题目：黑体、加粗、二号（22pt）")
        judge("英文题目", title_en, {"ascii": "Times New Roman", "size": 16.0, "bold": False},
              "英文题目：Times New Roman、三号（16pt）、不加粗")
        # 个人信息行：仿宋 小三
        for idx, p in paras:
            t = (p.text or "").strip()
            if not (info_re.match(t) or re.fullmatch(r"[\u4e00-\u9fff]{2,4}", t)):
                continue
            fonts, sizes = set(), set()
            for r in p.runs:
                if not r.text.strip():
                    continue
                f = self.ctx.run_font(r, p)
                if f.get("east"):
                    fonts.add(f["east"])
                if f.get("size"):
                    sizes.add(f["size"])
            bad = sorted(f for f in fonts if f not in ("仿宋", "仿宋_GB2312", "仿宋-简"))
            bad_size = sorted(s for s in sizes if abs(s - 15.0) > 0.3)
            if bad or bad_size:
                self.add("ST-26", WARNING, "封面·个人信息",
                         "；".join([x for x in [
                             f"字体为 {','.join(bad)}（应为仿宋）" if bad else "",
                             f"字号为 {','.join(f'{s:g}' for s in bad_size)}pt（应为小三 15pt）" if bad_size else "",
                         ] if x]),
                         "封面个人信息（姓名/学号/学院/班级/专业/学位/教师/职称）：仿宋、小三",
                         "按模板设置仿宋小三", p)
                break

    def check_declaration(self):
        found_title = found_body = False
        anchor = None
        title_idx = None
        for i, (kind, obj) in self.kinds.items():
            if not hasattr(obj, "text"):
                continue
            text = re.sub(r"\s+", "", obj.text or "")
            if "原创性声明" in text:
                found_title = True
                title_idx = i
                anchor = obj if anchor is None else anchor
            if "郑重声明" in text:
                found_body = True
                anchor = obj if anchor is None else anchor
        if not found_title or not found_body:
            self.add("ST-20", ERROR, "前置部分",
                     "缺少“原创性声明”页" + ("（有标题无声明正文）" if found_title else ""),
                     "原创性声明是学校规定的必备页，位于封面之后、设计总说明之前",
                     "从官方模板复制整页“原创性声明”，签名处插入手写签名图片", anchor)
            return
        # 位置：必须在设计总说明之前
        for i, (kind, obj) in self.kinds.items():
            if hasattr(obj, "text") and "设计总说明" in re.sub(r"\s+", "", obj.text or ""):
                if title_idx is not None and title_idx > i:
                    self.add("ST-20", ERROR, "前置部分",
                             "“原创性声明”排在“设计总说明”之后",
                             "页序：封面 → 原创性声明 → 设计总说明 → INTRODUCTION → 目录 → 正文",
                             "把原创性声明整页移到设计总说明之前",
                             self.ctx.blocks[title_idx])
                break
        # 签名与日期
        joined = re.sub(r"\s+", "", " ".join(
            (o.text or "") for k, o in self.kinds.values() if hasattr(o, "text")))
        if "本人签名" not in joined:
            self.add("ST-21", SUGGEST, "原创性声明",
                     "未检测到“本人签名：”",
                     "原创性声明末尾须有本人签名与日期（可插入手写签名图片）",
                     "补“本人签名：”与日期", self.ctx.blocks[title_idx] if title_idx else anchor)

    # ---------------- ST：各章内容要素建议 ----------------
    def _chapter_text(self, start_idx, end_idx):
        """某章范围内的全部文字（段落 + 表格单元格 + 图表题），用于判断要素是否已写。"""
        parts = []
        for i in range(start_idx + 1, end_idx):
            block = self.ctx.blocks[i]
            if hasattr(block, "text"):
                parts.append(block.text or "")
            else:
                try:
                    for row in block.rows:
                        for cell in row.cells:
                            parts.append(cell.text)
                except Exception:
                    pass
        return "\n".join(parts)

    def check_elements(self):
        h1 = [(i, (o.text or "").strip()) for i, k, o in self.iter_kind("heading1")]
        if not h1:
            self.add("ST-10", WARNING, "全文", "未识别到任何一级标题",
                     "章标题形如“1 绪论”，并套用“标题1”样式",
                     "为章标题应用“标题1”样式，便于自动生成目录")
            return

        matched = {}
        for i, text in h1:
            for keys, spec in CHAPTER_TEMPLATE.items():
                if any(k in text for k in keys):
                    matched.setdefault(spec["no"], (i, text, spec))
                    break

        # 缺章
        for keys, spec in CHAPTER_TEMPLATE.items():
            if spec["no"] in matched:
                continue
            later = [v for v in matched.values() if v[2]["no"] > spec["no"]]
            anchor_idx = later[0][0] if later else h1[-1][0]
            names = "、".join(name for name, _ in spec["elements"])
            self.add("ST-11", SUGGEST, f"第{spec['no']}章（{spec['title']}）",
                     f"未找到“{spec['title']}”一章，其内容要素无处可查：" + names,
                     "软件工程毕业设计规范：按九章骨架组织内容",
                     "按规范补写本章；若章节命名不同（如“结论”代替“总结”）可忽略",
                     self.ctx.blocks[anchor_idx])

        # 章内要素：已写到的就不再批注
        for no in sorted(matched):
            idx, text, spec = matched[no]
            end = len(self.ctx.blocks)
            for j, _t in h1:
                if j > idx:
                    end = min(end, j)
            body = self._chapter_text(idx, end)
            if not body.strip():
                self.add("ST-12", SUGGEST, f"第{no}章 {text[:20]}",
                         "本章只有标题、没有内容",
                         "软件工程毕业设计规范：每章应写足内容",
                         "补写本章内容", self.ctx.blocks[idx])
                continue
            missing = [name for name, pat in spec["elements"] if not re.search(pat, body, re.I)]
            if not missing:
                continue
            self.add("ST-12", SUGGEST, f"第{no}章 {text[:20]}",
                     "本章未见以下要素：" + "、".join(missing),
                     "软件工程毕业设计规范：该章应包含上述要素",
                     "按课题实际情况补齐；若已用其他章节承载可忽略", self.ctx.blocks[idx])
        self.stats["章节骨架匹配"] = f"{len(matched)}/9 章可对应"

    # ---------------- FG：编号一致性 ----------------
    def check_numbering_consistency(self):
        dots = hyph = 0
        anchor = None
        for kind in ("fig_caption", "tab_caption"):
            for i, k, para in self.iter_kind(kind):
                info = parse_caption((para.text or "").strip())
                if not info or not info["two_part"]:
                    continue
                if info["sep"] == ".":
                    dots += 1
                elif info["sep"] == "-":
                    hyph += 1
                    anchor = anchor or para
        self.stats["图表编号分隔符"] = f"点号 {dots} 处 / 连字符 {hyph} 处"
        if dots and hyph:
            self.add("FG-16", WARNING, "全文图表编号",
                     f"编号分隔符不统一：点号“图/表 x.y”{dots} 处，连字符“图/表 x-y”{hyph} 处",
                     "同一个文档内图/表编号格式必须统一",
                     "设计类模板采用点号（图 2.1）；若学院要求连字符，请统一全文",
                     anchor)

    # ---------------- 校教务〔2026〕36号：新增检查 ----------------
    def _section_blocks(self, role):
        secs = [s for s, r in self.section_roles().items() if r == role]
        out = []
        for i, s in sorted(self.ctx.section_of.items()):
            if s in secs:
                out.append((i, self.ctx.blocks[i]))
        return out

    def _count_cjk(self, text):
        return len(RE_CJK.findall(text or ""))

    def check_heading_style_rules(self):
        """FT-17 标题层级写法与末尾标点；FG-21 标题上使用引文标注。"""
        for i, kind, para in self.iter_kind("heading1", "heading2", "heading3"):
            text = (para.text or "").strip()
            if not text:
                continue
            label = self.para_label(i)
            if RE_HEADING_TITLE_PUNCT.search(text):
                self.add("FT-17", WARNING, label,
                         f"标题末尾带标点：…{text[-6:]}",
                         "校教务〔2026〕36号：标题末尾不加标点",
                         "删除标题末尾的句号/冒号/顿号", para)
            if RE_HEADING_CN_NUM.match(text):
                self.add("FT-17", WARNING, label,
                         f"标题用了中文序号：{text[:12]}",
                         "校教务〔2026〕36号：章节用阿拉伯数字分级编号 1 / 1.1 / 1.1.1",
                         "改为阿拉伯数字编号（1、1.1、1.1.1）", para)
            if RE_CITATION.search(text):
                self.add("FG-21", ERROR, label,
                         "标题上使用了引文标注 [n]",
                         "校教务〔2026〕36号：各级标题上不得使用引文标注",
                         "把该引文移到正文对应句子处", para)

    def check_abstract_length(self):
        """ST-29 中文摘要 300~500 字；ST-30 设计总说明 ≥500 字。"""
        texts = [(i, o) for i, k, o in self.iter_kind("heading1", "heading2") if hasattr(o, "text")]
        for idx, (i, head) in enumerate(texts):
            name = re.sub(r"\s+", "", head.text or "")
            if name not in ("摘要", "设计总说明"):
                continue
            end = texts[idx + 1][0] if idx + 1 < len(texts) else len(self.ctx.blocks)
            body = []
            for j in range(i + 1, end):
                block = self.ctx.blocks[j]
                if not hasattr(block, "text"):
                    continue
                t = (block.text or "").strip()
                if t.startswith("关键词") or t.lower().startswith("key"):
                    break
                body.append(t)
            n = self._count_cjk(" ".join(body))
            if name == "摘要" and not (300 <= n <= 500):
                self.add("ST-29", WARNING, f"{name}（{n} 字）",
                         f"中文摘要 {n} 字，要求 300~500 字",
                         "校教务〔2026〕36号：摘要通常 300~500 个汉字",
                         "压缩或补充到 300~500 字", head)
            if name == "设计总说明" and n < 500:
                self.add("ST-30", WARNING, f"{name}（{n} 字）",
                         f"设计总说明 {n} 字，要求不少于 500 字",
                         "校教务〔2026〕36号：设计总说明中文字数不少于 500 字",
                         "补写设计任务来源、设计标准、设计原则与主要技术资料", head)

    def check_body_words(self, min_words=10000):
        """ST-32 正文主体字数（绪论→结论），工学·计算机类 ≥1 万字。"""
        h1 = [(i, (o.text or "").strip()) for i, k, o in self.iter_kind("heading1")]
        start = None
        for i, t in h1:
            flat = re.sub(r"\s+", "", t)
            if re.match(r"^(第?[一二三四五六七八九十\d]+[章节]|[1-9]\s|绪论|引言)", t) or "绪论" in flat or "引言" in flat:
                start = i
                break
        if start is None:
            return
        end = len(self.ctx.blocks)
        for i, t in h1:
            if i > start and re.sub(r"\s+", "", t) in ("参考文献", "致谢", "鸣谢", "附录"):
                end = i
                break
        cjk = 0
        for j in range(start, end):
            block = self.ctx.blocks[j]
            if hasattr(block, "text"):
                cjk += self._count_cjk(block.text)
            else:
                try:
                    for row in block.rows:
                        for cell in row.cells:
                            cjk += self._count_cjk(cell.text)
                except Exception:
                    pass
        self.stats["正文主体字数"] = cjk
        if cjk < min_words:
            self.add("ST-32", WARNING, "正文主体",
                     f"正文主体约 {cjk} 字，少于 {min_words} 字",
                     "校教务〔2026〕36号：工学·计算机类设计说明书不少于 1 万字（绪论→结论，不含摘要/目录/文献/致谢/附录）",
                     f"补足至 {min_words} 字以上", self.ctx.blocks[start])

    def check_circled_numbering(self):
        """ST-31 分述序号（⑴①…）后不应紧跟标点。"""
        for i, kind, para in self.iter_kind("body"):
            t = (para.text or "").strip()
            m = RE_CIRCLED.search(t)
            if m:
                self.add("ST-31", SUGGEST, self.para_label(i),
                         f"分述序号后带标点：“{m.group(0)}”",
                         "校教务〔2026〕36号：⑴⑵⑶ 或 ①②③ 等序号后不加任何标点，直接书写内容",
                         "删掉序号后的标点", para)
                break

    def check_short_year(self):
        """ST-33 年份不得简写（99年）。"""
        hits = []
        for i, kind, para in self.iter_kind("body"):
            for m in RE_SHORT_YEAR.finditer(para.text or ""):
                if m.group(1)[0] in "01" or True:
                    hits.append((i, para, m.group(0)))
                    break
        for i, para, frag in hits[:3]:
            self.add("ST-33", WARNING, self.para_label(i),
                     f"年份疑似简写：“{frag}”",
                     "校教务〔2026〕36号：年份必须写全数（1999 年不能写成 99 年）",
                     "改为四位年份", para)

    # 致谢、附录正文字号：用户确认「两者都不管」，故不做检查

    def check_table_same_as_above(self):
        """FG-20 表内不得使用“同上/同左”。"""
        for i, (kind, obj) in self.kinds.items():
            if kind != "table":
                continue
            try:
                for row in obj.rows:
                    for cell in row.cells:
                        if RE_SAME_AS_ABOVE.search(cell.text or ""):
                            self.add("FG-20", WARNING, f"第{i + 1}个块（表格）",
                                     f"表内出现“{RE_SAME_AS_ABOVE.search(cell.text).group(0)}”",
                                     "校教务〔2026〕36号：相邻栏内容相同时应重新填写，不得用“同上”“同左”",
                                     "把重复内容具体写出来",
                                     obj.rows[0].cells[0].paragraphs[0])
                            raise StopIteration
            except StopIteration:
                continue
            except Exception:
                continue

    def check_appendix_caption_number(self):
        """FG-22 附录内图表编号：用附录字母 + 点号（图A.1 / 表B.1，按带标注版模板）。"""
        secs = [s for s, r in self.section_roles().items() if r == "appendix"]
        if not secs:
            return
        for kind in ("fig_caption", "tab_caption"):
            for i, k, para in self.iter_kind(kind):
                if self.ctx.section_of.get(i, 0) not in secs:
                    continue
                info = parse_caption((para.text or "").strip())
                if not info:
                    continue
                noun, num = info["noun"], info["num"]
                if info["chap"].isdigit() or not re.match(r"^[A-Z]\.\d+$", num):
                    self.add("FG-22", WARNING, self.para_label(i),
                             f"附录内的{noun}编号是“{noun}{num}”",
                             "带标注版模板：附录内图表按“附录字母.序号”编号（图A.1、表B.1、图C.2）",
                             f"改为“{noun}A.1”这类带附录字母与点号的编号", para)

    def run(self):
        self.check_page()
        self.check_headers()
        self.check_cover()
        self.check_declaration()
        self.check_headings()
        self.check_body()
        self.check_figures()
        self.check_tables()
        self.check_table_pagination()
        self.check_numbering_consistency()
        self.check_formulas()
        self.check_references()
        self.check_part_order()
        self.check_part_headings()
        self.check_toc_format()
        self.check_front_matter()
        self.check_placeholders()
        self.check_code()
        self.check_word_count()
        # 均已按用户 2026-11-30 的逐条确认纳入标准（致谢/附录正文字号按“不管”处理，不检查）
        self.check_heading_style_rules()
        self.check_abstract_length()
        self.check_body_words(self.min_words)
        self.check_circled_numbering()
        self.check_short_year()
        self.check_table_same_as_above()
        self.check_appendix_caption_number()
        self.check_school_gaps()
        self.check_elements()
        self.findings.sort(key=lambda f: LEVEL_ORDER.get(f.level, 9))
        return self.findings


# --------------------------------------------------------------------------------------
# 批注写入
# --------------------------------------------------------------------------------------


# 这些检查项同类问题可能很多，批注条数按 --max-per-code 限制；其余项每条都批注
CAPPED_CODES = {
    "FT-05", "FT-06", "FT-07", "FT-08", "FT-09", "FT-10", "FT-11", "FT-16", "FT-18",
    "FG-02", "FG-03", "FG-05", "FG-08", "FG-10", "FG-11", "FG-13", "FG-15", "FG-23", "FG-24",
    "RF-02", "RF-03", "RF-08", "RF-09", "ST-09", "ST-16", "ST-36", "ST-37", "ST-38", "ST-39", "ST-40",
}


def annotate(src_path, out_path, findings, author="GDOU格式检查", max_per_code=4):
    doc = Document(str(src_path))
    ctx = DocContext(doc)
    first = None
    for b in ctx.blocks:
        if hasattr(b, "text") and (b.text or "").strip():
            first = b
            break
    used = Counter()
    n_ok = 0

    def pick(block):
        """把块转成可加批注的段落。"""
        if block is None:
            return first
        if hasattr(block, "runs"):
            return block
        try:  # 表格：挂到左上角单元格
            return block.rows[0].cells[0].paragraphs[0]
        except Exception:
            return first

    for f in findings:
        limit = max_per_code if f.code in CAPPED_CODES else 999
        if used[f.code] >= limit:
            continue
        block = None
        if f.anchor_idx is not None and 0 <= f.anchor_idx < len(ctx.blocks):
            block = ctx.blocks[f.anchor_idx]
        para = pick(block)
        if para is None:
            continue
        runs = list(para.runs) or [para.add_run("")]
        try:
            doc.add_comment(runs, text=f.comment_text(), author=author, initials="GDOU")
            used[f.code] += 1
            n_ok += 1
        except Exception as exc:  # pragma: no cover
            safe_print(f"  [warn] 批注失败（{f.code}）：{exc}")
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return n_ok


# --------------------------------------------------------------------------------------
# 报告
# --------------------------------------------------------------------------------------


def render_markdown(path, findings, stats, args):
    lines = ["# 毕业设计格式检查报告", "",
             f"- 文件：`{Path(args.input).name}`",
             f"- 图表编号规范：{args.numbering}",
             f"- 结论：ERROR {sum(1 for f in findings if f.level == ERROR)} / "
             f"WARNING {sum(1 for f in findings if f.level == WARNING)} / "
             f"建议 {sum(1 for f in findings if f.level == SUGGEST)}", ""]
    if stats:
        lines += ["## 统计", "", "| 项目 | 数值 |", "| --- | --- |"]
        for k, v in stats.items():
            if isinstance(v, list):
                v = "；".join(v)
            lines.append(f"| {k} | {v} |")
        lines.append("")
    for level, title in ((ERROR, "必须修改（ERROR）"), (WARNING, "需要确认（WARNING）"),
                         (SUGGEST, "建议（对照软件工程报告模板要素）")):
        group = [f for f in findings if f.level == level]
        if not group:
            continue
        lines += [f"## {title}", "", "| 编号 | 位置 | 问题 | 依据 | 建议 |",
                  "| --- | --- | --- | --- | --- |"]
        for f in group:
            lines.append("| {c} | {w} | {p} | {b} | {a} |".format(
                c=f.code, w=f.where.replace("|", "/"), p=f.problem.replace("|", "/"),
                b=f.basis.replace("|", "/"), a=f.advice.replace("|", "/")))
        lines.append("")
    Path(path).write_text("\n".join(lines), encoding="utf-8")


def main(argv=None):
    ap = argparse.ArgumentParser(description="广东海洋大学本科生毕业设计（设计类）格式与要素检查")
    ap.add_argument("input", help="待检查的 .docx 文件")
    ap.add_argument("--annotate", nargs="?", const=True, default=False,
                    help="生成带批注的副本，默认 <原名>_批注版.docx")
    ap.add_argument("--report", help="输出 Markdown 校验报告")
    ap.add_argument("--json", help="输出 JSON 结果")
    ap.add_argument("--numbering", choices=["dot", "hyphen", "auto"], default="dot",
                    help="图表编号：dot=图2.1「章号.序号」（默认，官方模板）；hyphen=图2-1；auto=不判错")
    ap.add_argument("--year", default=EXPECT["year"],
                    help=f"本届届次（封面/页眉应为“YYYY届”），默认 {EXPECT['year']}；明年换数字即可")
    ap.add_argument("--min-words", type=int, default=EXPECT["words_main"],
                    help=f"正文主体最少字数，默认 {EXPECT['words_main']}（工学·计算机类）；"
                         "其他门类可用 8000 或 7000")
    ap.add_argument("--strict", action="store_true", help="把“建议”升级为 WARNING")
    ap.add_argument("--max-per-code", type=int, default=4, help="同一检查项最多批注几条")
    args = ap.parse_args(argv)

    if Path(args.input).suffix.lower() != ".docx":
        safe_print("仅支持 .docx；请先用 Word 另存为 .docx")
        return 2

    checker = Checker(args.input, numbering=args.numbering, strict=args.strict,
                      year=args.year, min_words=args.min_words)
    findings = checker.run()
    err = sum(1 for f in findings if f.level == ERROR)
    warn = sum(1 for f in findings if f.level == WARNING)
    sug = sum(1 for f in findings if f.level == SUGGEST)

    safe_print(f"\n=== 广东海洋大学毕业设计格式检查：{Path(args.input).name} ===")
    for k, v in checker.stats.items():
        if isinstance(v, list):
            v = "；".join(map(str, v))
        safe_print(f"  {k}: {v}")
    safe_print(f"\nERROR {err} 项 / WARNING {warn} 项 / 建议 {sug} 项\n")
    for f in findings:
        mark = {ERROR: "[X]", WARNING: "[!]", SUGGEST: "[建议]"}.get(f.level, "[-]")
        safe_print(f"{mark} {f.code} {f.where}：{f.problem}")
        if f.advice:
            safe_print(f"      → {f.advice}")

    if args.json:
        Path(args.json).write_text(json.dumps(
            {"file": str(args.input), "stats": checker.stats,
             "findings": [f.as_dict() for f in findings]},
            ensure_ascii=False, indent=2), encoding="utf-8")
        safe_print(f"\nJSON 已写入 {args.json}")

    if args.report:
        render_markdown(args.report, findings, checker.stats, args)
        safe_print(f"报告已写入 {args.report}")

    if args.annotate:
        out = args.annotate if isinstance(args.annotate, str) else \
            str(Path(args.input).with_name(Path(args.input).stem + "_批注版.docx"))
        n = annotate(args.input, out, findings, max_per_code=args.max_per_code)
        safe_print(f"已写入 {n} 条 Word 批注 → {out}")

    return 1 if err else 0


if __name__ == "__main__":
    sys.exit(main())
