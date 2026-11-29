# -*- coding: utf-8 -*-
"""构造一份“带典型缺陷”的软件工程类毕业设计样例，用于验证检查器与批注。"""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os


def set_run(r, cn="宋体", en="Times New Roman", size=12, bold=False, color=None, ascii_font=None):
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.name = en
    rpr = r._element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts')
        rpr.append(rf)
    rf.set(qn('w:ascii'), en)
    rf.set(qn('w:hAnsi'), en)
    rf.set(qn('w:eastAsia'), cn)
    if color:
        r.font.color.rgb = color


def body(doc, text, indent=2, size=12, cn="宋体", en="Times New Roman", line=20, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Pt(indent * size)
    pf.line_spacing = Pt(line)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.alignment = align
    r = p.add_run(text)
    set_run(r, cn=cn, en=en, size=size)
    return p


def h(doc, text, level=1, size=14, cn="黑体"):
    p = doc.add_paragraph(style=f"Heading {level}")
    pf = p.paragraph_format
    pf.line_spacing = Pt(20)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.space_before = Pt(10)
    pf.space_after = Pt(10)
    r = p.add_run(text)
    set_run(r, cn=cn, en="Times New Roman", size=size)
    return p


def caption(doc, text, size=10.5, cn="宋体", center=True):
    p = doc.add_paragraph()
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text)
    set_run(r, cn=cn, size=size)
    return p


doc = Document()
s = doc.sections[0]
s.page_width, s.page_height = Cm(21), Cm(29.7)
s.left_margin, s.right_margin = Cm(2.5), Cm(2.0)
s.top_margin, s.bottom_margin = Cm(2.5), Cm(2.5)
s.gutter = Cm(0.5)

# 封面（无页眉页脚要求，此处从简）
p = caption(doc, "XXXX届本科生毕业设计", size=10.5)
p = doc.add_paragraph()
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("基于springboot的校园二手交易系统设计与实现")
set_run(r, cn="黑体", size=16, bold=True)
caption(doc, "学生姓名  张三        学号  202211701199", size=12)
caption(doc, "所在学院  数学与计算机学院   班级  软件1221", size=12)

# 设计总说明
doc.add_section(WD_SECTION.NEW_PAGE)
h(doc, "设计总说明", 1, size=15)
body(doc, "随着移动互联网的发展，校园二手交易需求日益增长。本设计基于Spring Boot与微信小程序，实现了一个面向校园的二手交易系统，包含商品、求购、文章、聊天、订单等模块。"
          "系统采用前后端分离架构，后端使用MySQL存储数据，Redis做缓存，并通过协同过滤算法实现个性化推荐。测试结果表明系统功能完整、运行稳定。")
p = doc.add_paragraph()
p.paragraph_format.first_line_indent = Pt(0)
p.paragraph_format.line_spacing = Pt(20)
p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
r = p.add_run("关键词：")
set_run(r, cn="黑体", size=12, bold=True)
r = p.add_run("校园二手交易；Spring Boot；微信小程序；")
set_run(r, cn="宋体", size=12)

# INTRODUCTION
doc.add_section(WD_SECTION.NEW_PAGE)
h(doc, "introduction", 1, size=15)
p = body(doc, "With the rapid development of mobile Internet, the demand for second-hand trading on campus keeps growing. "
              "This design implements a campus second-hand trading system based on Spring Boot and WeChat Mini Program.")
r = p.runs[0]
set_run(r, cn="宋体", en="Times New Roman", size=12)
p = doc.add_paragraph()
r = p.add_run("Key words: campus trading; Spring Boot; WeChat Mini Program")
set_run(r, en="Times New Roman", size=12)
r.font.bold = True

# 目录（简化：手打，故意与正文不完全一致）
doc.add_section(WD_SECTION.NEW_PAGE)
p = caption(doc, "目  录", size=16, cn="黑体")
p.runs[0].font.bold = True
for line in ["1 绪论\t1", "2 相关技术介绍\t2", "3 需求分析\t3", "4 概要设计\t5", "5 数据库设计\t7",
             "6 详细设计\t9", "7 系统实现\t11", "8 系统测试\t13", "参考文献\t15"]:
    p = doc.add_paragraph()
    p.paragraph_format.tab_stops  # noqa
    r = p.add_run(line)
    set_run(r, cn="宋体", size=12)

# 正文
doc.add_section(WD_SECTION.NEW_PAGE)
h(doc, "1 绪论", 1)
h(doc, "1.1 研究背景及意义", 2)
body(doc, "随着互联网技术的飞速发展，电子商务平台蓬勃发展[1]。校园内学生流动性大，闲置物品交易需求旺盛[2]，"
          "但现有平台存在信息不对称、交易流程繁琐等问题，因此开发面向校园的二手交易平台具有现实意义。")
h(doc, "2 相关技术介绍", 1)
body(doc, "Spring Boot 简化了 Spring 应用的配置，通过自动配置与起步依赖提高开发效率[3]。系统前端采用微信小程序，"
          "后端采用 Spring Boot，数据库使用 MySQL 8.0，缓存使用 Redis。")
h(doc, "3 需求分析", 1)
body(doc, "本系统分为客户端与管理端。客户端面向学生，管理端面向管理员。系统功能结构如图3-1所示。")
# 图题写在了图的上方（缺陷）
caption(doc, "图3-1 系统功能结构图")
p = doc.add_paragraph()
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("［此处为系统功能结构图］")
set_run(r, size=10.5)
body(doc, "功能性需求包括商品发布、商品浏览、求购发布、订单管理、即时通讯等。非功能性需求包括：响应时间不超过2秒，"
          "支持500并发用户，数据需加密存储。")
h(doc, "3.1 用例分析", 2)
body(doc, "用户用例图如图 3.2 所示。")
p = doc.add_paragraph()
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("［用例图］")
set_run(r, size=10.5)
caption(doc, "图 3.2 用户用例图")
# 表：无表题 + 全框线（缺陷）
p = doc.add_paragraph()
r = p.add_run("系统角色与权限如下表所示。")
set_run(r, size=12)
t = doc.add_table(rows=3, cols=2)
t.style = "Table Grid"
hdr = ["角色", "权限功能描述"]
rows = [["管理员", "用户管理、商品审核、分类管理"], ["小程序用户", "商品浏览、发布、下单、聊天"]]
for j, v in enumerate(hdr):
    cell = t.rows[0].cells[j]
    cell.paragraphs[0].add_run(v)
    for r in cell.paragraphs[0].runs:
        set_run(r, size=10.5, bold=True)
for i, row in enumerate(rows, start=1):
    for j, v in enumerate(row):
        t.rows[i].cells[j].paragraphs[0].add_run(v)
        for r in t.rows[i].cells[j].paragraphs[0].runs:
            set_run(r, size=12)  # 故意用小四（应为五号）

h(doc, "4 概要设计", 1)
body(doc, "系统采用前后端分离架构，分为视图层、控制层、业务层与持久层，如图4.1所示。")
p = doc.add_paragraph()
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("［系统架构图］")
set_run(r, size=10.5)
caption(doc, "图 4.1 系统架构图")
body(doc, "架构中各类的汇总如表 4.1（见表4-5）。")
caption(doc, "表 4.1 类作用表")
t2 = doc.add_table(rows=2, cols=2)
hdr2 = ["类名", "作用"]
for j, v in enumerate(hdr2):
    c = t2.rows[0].cells[j]
    rr = c.paragraphs[0].add_run(v)
    set_run(rr, size=10.5, bold=True)
for j, v in enumerate(["ProductService", "商品业务处理"]):
    c = t2.rows[1].cells[j]
    rr = c.paragraphs[0].add_run(v)
    set_run(rr, size=10.5)
# 三线表：手动加边框
tblPr = t2._element.tblPr
borders = OxmlElement('w:tblBorders')
for tag, val in (("top", "single"), ("bottom", "single"), ("insideH", "single"), ("left", "nil"), ("right", "nil"), ("insideV", "nil")):
    el = OxmlElement(f'w:{tag}')
    el.set(qn('w:val'), val)
    el.set(qn('w:sz'), "8" if val != "nil" else "0")
    borders.append(el)
tblPr.append(borders)

h(doc, "5 数据库设计", 1)
body(doc, "数据库逻辑设计如图5.1所示，共有20张表，其中用户表结构见表 5.1。")
p = doc.add_paragraph()
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("［E-R图］")
set_run(r, size=10.5)
caption(doc, "图 5.1 数据库表关联关系图")
caption(doc, "表 5.1 用户表 user")
t3 = doc.add_table(rows=3, cols=4)
hdr3 = ["主外键", "字段名", "数据类型", "备注"]
for j, v in enumerate(hdr3):
    rr = t3.rows[0].cells[j].paragraphs[0].add_run(v)
    set_run(rr, size=10.5, bold=True)
for j, v in enumerate(["主键", "id", "varchar(32)", "用户ID"]):
    rr = t3.rows[1].cells[j].paragraphs[0].add_run(v)
    set_run(rr, size=10.5)
for j, v in enumerate(["", "username", "varchar(50)", "用户名"]):
    rr = t3.rows[2].cells[j].paragraphs[0].add_run(v)
    set_run(rr, size=10.5)

h(doc, "6 详细设计", 1)
body(doc, "求购模块的浏览时序如图 6.1 所示，推荐算法伪代码见算法 6.1。")
p = doc.add_paragraph()
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("［时序图］")
set_run(r, size=10.5)
caption(doc, "图 6.1 浏览求购列表时序图")
caption(doc, "算法 6.1 基于物品的协同过滤算法伪代码")
for line in ["// 计算商品相似度", "FUNCTION ItemCF(userId, topN)", "    similar = buildMatrix()", "    RETURN recommend(userId, similar, topN)", "END"]:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = Pt(18)
    r = p.add_run(line)
    set_run(r, en="Consolas", size=10.5)   # 缺陷：等宽字体
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:fill'), 'F2F2F2')        # 缺陷：灰色底纹
    r._element.get_or_add_rPr().append(shd)

h(doc, "7 系统实现", 1)
body(doc, "首页商品列表实现效果如图 7.1 所示。")
p = doc.add_paragraph()
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("［首页截图］")
set_run(r, size=10.5)
caption(doc, "图 7.1 首页商品列表")

h(doc, "8 系统测试", 1)
body(doc, "系统采用黑盒测试方法，测试用例及结果见表 8.1。")
caption(doc, "表 8.1 用户登录测试用例")
t4 = doc.add_table(rows=2, cols=2)
for j, v in enumerate(["测试编号", "001"]):
    rr = t4.rows[0].cells[j].paragraphs[0].add_run(v)
    set_run(rr, size=10.5, bold=True)
for j, v in enumerate(["测试标题", "验证用户登录功能"]):
    rr = t4.rows[1].cells[j].paragraphs[0].add_run(v)
    set_run(rr, size=10.5)

h(doc, "9 总结", 1)
body(doc, "本设计完成了校园二手交易系统的设计与实现，实现了商品、求购、文章、聊天、订单等模块，"
          "后续可在推荐算法优化、性能与可扩展性、安全性等方面继续改进。")
body(doc, "（第二层标题）")  # 缺陷：模板占位残留

# 参考文献（不足10篇）
doc.add_section(WD_SECTION.NEW_PAGE)
h(doc, "参考文献", 1, size=15)
refs = [
    "[1] 刘珉彤, 朱敏娜, 潘柯文, 等. 社区闲置交易系统开发实施的前景分析[J]. 经济研究导刊, 2024(10): 54-57.",
    "[2] 王亚波, 卢柳倩. 二手平台发展现状、问题及对策[J]. 办公自动化, 2021, 26(01): 15-18.",
    "[3] Hubli S C, Jaiswal R C. Efficient Backend Development with Spring Boot[J]. IJRASET, 2023, 11(11): 759-765.",
    "[4] 欧阳宏基, 葛萌. MyBatis框架在数据持久层中的应用研究[J]. 微型电脑应用, 2023, 39(01): 73-75.",
    "[5] 苏永辉. 基于协同过滤算法的校园社团推荐软件的设计与应用[J]. 黑龙江科学, 2024, 15(13): 76-78.",
]
for t in refs:
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Pt(30)
    pf.first_line_indent = Pt(-30)
    pf.line_spacing = Pt(20)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    r = p.add_run(t)
    set_run(r, size=12)

# 致谢
doc.add_section(WD_SECTION.NEW_PAGE)
h(doc, "致  谢", 1, size=15)
body(doc, "感谢指导教师在选题、方案设计与论文撰写过程中给予的悉心指导，感谢同学们在系统测试中提供的帮助。")

# 附录
doc.add_section(WD_SECTION.NEW_PAGE)
h(doc, "附  录", 1, size=15)
h(doc, "附录 A 核心代码", 2)
for line in ["public List<String> recommend(String userId) {", "    return service.recommend(userId, 10);", "}"]:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = Pt(20)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    r = p.add_run(line)
    set_run(r, en="Times New Roman", size=12)

# 页脚手打数字（缺陷）
for sec in doc.sections:
    p = sec.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("5")

out = os.path.join(os.path.dirname(__file__), "样例-软件工程毕业设计.docx")
doc.save(out)
print("written:", out)
