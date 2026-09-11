from pathlib import Path
import os
import shutil

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(r"C:\Users\Y\Documents\天文馆\Euclid")
TMP = ROOT / "tmp" / "euclid_docx"
OUT = ROOT / "报告" / "Euclid布展建议.docx"
BACKUP = TMP / "Euclid布展建议_模板误用版.docx"

# narrative_proposal preset + named Euclid visual override
NAVY = "172033"
VIOLET = "6D4AFF"
CYAN = "00A7C4"
INK = "242936"
MUTED = "687080"
PALE = "F3F5F9"
PALE_VIOLET = "F0EDFF"
WHITE = "FFFFFF"
LINE = "D8DCE5"

BODY_FONT = "Microsoft YaHei"
LATIN_FONT = "Aptos"
BODY_SIZE = 10.5


def rgb(hex_value):
    return RGBColor.from_string(hex_value)


def set_run(run, size=None, bold=None, color=INK, font=BODY_FONT, italic=None):
    run.font.name = font
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), LATIN_FONT if font == BODY_FONT else font)
    rfonts.set(qn("w:hAnsi"), LATIN_FONT if font == BODY_FONT else font)
    rfonts.set(qn("w:eastAsia"), font)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color:
        run.font.color.rgb = rgb(color)


def set_cell_shading(cell, fill):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = tcpr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcpr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=90, start=120, bottom=90, end=120):
    tcpr = cell._tc.get_or_add_tcPr()
    mar = tcpr.find(qn("w:tcMar"))
    if mar is None:
        mar = OxmlElement("w:tcMar")
        tcpr.append(mar)
    for name, val in [("top", top), ("start", start), ("bottom", bottom), ("end", end)]:
        el = mar.find(qn(f"w:{name}"))
        if el is None:
            el = OxmlElement(f"w:{name}")
            mar.append(el)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")


def set_table_geometry(table, widths_dxa, indent=120):
    table.autofit = False
    tblpr = table._tbl.tblPr
    tblw = tblpr.find(qn("w:tblW"))
    if tblw is None:
        tblw = OxmlElement("w:tblW")
        tblpr.append(tblw)
    tblw.set(qn("w:w"), str(sum(widths_dxa)))
    tblw.set(qn("w:type"), "dxa")
    tblind = tblpr.find(qn("w:tblInd"))
    if tblind is None:
        tblind = OxmlElement("w:tblInd")
        tblpr.append(tblind)
    tblind.set(qn("w:w"), str(indent))
    tblind.set(qn("w:type"), "dxa")
    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths_dxa:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            tcpr = cell._tc.get_or_add_tcPr()
            tcw = tcpr.find(qn("w:tcW"))
            if tcw is None:
                tcw = OxmlElement("w:tcW")
                tcpr.append(tcw)
            tcw.set(qn("w:w"), str(widths_dxa[i]))
            tcw.set(qn("w:type"), "dxa")
            set_cell_margins(cell)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def mark_header_row(row):
    trpr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    trpr.append(header)


def set_bottom_border(paragraph, color=VIOLET, size=16, space=6):
    ppr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    ppr.append(pbdr)


def set_left_border(paragraph, color=CYAN, size=18, space=8):
    ppr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), str(size))
    left.set(qn("w:space"), str(space))
    left.set(qn("w:color"), color)
    pbdr.append(left)
    ppr.append(pbdr)


def add_page_field(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = paragraph.add_run("PAGE ")
    set_run(r, size=8.5, color=MUTED, font=LATIN_FONT)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    r._r.extend([begin, instr, separate, text, end])


def add_hyperlink(paragraph, label, url):
    rid = paragraph.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), rid)
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), VIOLET)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    rpr.extend([color, underline])
    run.append(rpr)
    t = OxmlElement("w:t")
    t.text = label
    run.append(t)
    link.append(run)
    paragraph._p.append(link)


def add_alt_text(picture_run, title, description):
    for docpr in picture_run._r.xpath(".//wp:docPr"):
        docpr.set("title", title)
        docpr.set("descr", description)


def build_numbering(doc):
    numbering = doc.part.numbering_part.element
    existing_abs = [int(x.get(qn("w:abstractNumId"))) for x in numbering.findall(qn("w:abstractNum"))]
    existing_num = [int(x.get(qn("w:numId"))) for x in numbering.findall(qn("w:num"))]
    next_abs = max(existing_abs, default=-1) + 1
    next_num = max(existing_num, default=0) + 1

    def add_scheme(abstract_id, num_id, fmt, text, font=None):
        abstract = OxmlElement("w:abstractNum")
        abstract.set(qn("w:abstractNumId"), str(abstract_id))
        multi = OxmlElement("w:multiLevelType")
        multi.set(qn("w:val"), "singleLevel")
        abstract.append(multi)
        lvl = OxmlElement("w:lvl")
        lvl.set(qn("w:ilvl"), "0")
        start = OxmlElement("w:start")
        start.set(qn("w:val"), "1")
        numfmt = OxmlElement("w:numFmt")
        numfmt.set(qn("w:val"), fmt)
        lvltext = OxmlElement("w:lvlText")
        lvltext.set(qn("w:val"), text)
        suff = OxmlElement("w:suff")
        suff.set(qn("w:val"), "tab")
        ppr = OxmlElement("w:pPr")
        tabs = OxmlElement("w:tabs")
        tab = OxmlElement("w:tab")
        tab.set(qn("w:val"), "num")
        tab.set(qn("w:pos"), "720")
        tabs.append(tab)
        ind = OxmlElement("w:ind")
        ind.set(qn("w:left"), "720")
        ind.set(qn("w:hanging"), "360")
        ppr.extend([tabs, ind])
        lvl.extend([start, numfmt, lvltext, suff, ppr])
        if font:
            rpr = OxmlElement("w:rPr")
            rfonts = OxmlElement("w:rFonts")
            rfonts.set(qn("w:ascii"), font)
            rpr.append(rfonts)
            lvl.append(rpr)
        abstract.append(lvl)
        numbering.append(abstract)
        num = OxmlElement("w:num")
        num.set(qn("w:numId"), str(num_id))
        absid = OxmlElement("w:abstractNumId")
        absid.set(qn("w:val"), str(abstract_id))
        num.append(absid)
        numbering.append(num)

    add_scheme(next_abs, next_num, "decimal", "%1.")
    add_scheme(next_abs + 1, next_num + 1, "bullet", "•", "Symbol")
    return next_num, next_num + 1


def apply_num(paragraph, num_id):
    ppr = paragraph._p.get_or_add_pPr()
    numpr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), "0")
    numid = OxmlElement("w:numId")
    numid.set(qn("w:val"), str(num_id))
    numpr.extend([ilvl, numid])
    ppr.append(numpr)


def paragraph(doc, text="", style="Normal", align=None, after=None, before=None, keep=False):
    p = doc.add_paragraph(style=style)
    if text:
        r = p.add_run(text)
        set_run(r, size=BODY_SIZE)
    if align is not None:
        p.alignment = align
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    if before is not None:
        p.paragraph_format.space_before = Pt(before)
    if keep:
        p.paragraph_format.keep_with_next = True
    return p


def lead(doc, label, text):
    p = doc.add_paragraph(style="Lead Callout")
    r = p.add_run(label + "  ")
    set_run(r, size=11, bold=True, color=CYAN)
    r = p.add_run(text)
    set_run(r, size=11, bold=True, color=NAVY)
    set_left_border(p)
    return p


def label_para(doc, label, text, after=6):
    p = doc.add_paragraph(style="Normal")
    r = p.add_run(label)
    set_run(r, size=BODY_SIZE, bold=True, color=NAVY)
    r = p.add_run(text)
    set_run(r, size=BODY_SIZE)
    p.paragraph_format.space_after = Pt(after)
    return p


def numbered_item(doc, title, text, num_id):
    p = doc.add_paragraph(style="Normal")
    apply_num(p, num_id)
    r = p.add_run(title)
    set_run(r, size=BODY_SIZE, bold=True, color=NAVY)
    r = p.add_run(text)
    set_run(r, size=BODY_SIZE)
    p.paragraph_format.space_after = Pt(7)
    p.paragraph_format.line_spacing = 1.25
    return p


def bullet_item(doc, title, text, bullet_id):
    p = doc.add_paragraph(style="Normal")
    apply_num(p, bullet_id)
    r = p.add_run(title)
    set_run(r, size=BODY_SIZE, bold=True, color=NAVY)
    r = p.add_run(text)
    set_run(r, size=BODY_SIZE)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.25
    return p


def figure(doc, path, width, caption, title, descr):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run()
    run.add_picture(str(path), width=Inches(width))
    add_alt_text(run, title, descr)
    c = doc.add_paragraph(style="Caption")
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = c.add_run(caption)
    set_run(r, size=8.5, color=MUTED)
    return p


def two_figures(doc, left, right, caption):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(3)
    for path in [left, right]:
        run = p.add_run()
        run.add_picture(str(path), width=Inches(3.05))
        add_alt_text(run, "Euclid Q1 data chart", "Chart generated from local Euclid Q1 FITS catalog products")
    c = doc.add_paragraph(style="Caption")
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = c.add_run(caption)
    set_run(r, size=8.5, color=MUTED)


def page_break(doc):
    doc.add_page_break()


if OUT.exists() and not BACKUP.exists():
    shutil.copy2(OUT, BACKUP)

doc = Document()
sec = doc.sections[0]
sec.page_width = Inches(8.5)
sec.page_height = Inches(11)
sec.top_margin = Inches(0.82)
sec.bottom_margin = Inches(0.78)
sec.left_margin = Inches(0.92)
sec.right_margin = Inches(0.92)

# Styles: narrative_proposal tokens with Euclid CJK override.
styles = doc.styles
normal = styles["Normal"]
normal.font.name = BODY_FONT
normal._element.rPr.rFonts.set(qn("w:ascii"), LATIN_FONT)
normal._element.rPr.rFonts.set(qn("w:hAnsi"), LATIN_FONT)
normal._element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
normal.font.size = Pt(BODY_SIZE)
normal.font.color.rgb = rgb(INK)
normal.paragraph_format.space_before = Pt(0)
normal.paragraph_format.space_after = Pt(7)
normal.paragraph_format.line_spacing = 1.25
normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

for name, size, color, before, after in [
    ("Heading 1", 18, NAVY, 18, 8),
    ("Heading 2", 13.5, VIOLET, 12, 5),
    ("Heading 3", 11.5, CYAN, 9, 4),
]:
    st = styles[name]
    st.font.name = BODY_FONT
    st._element.rPr.rFonts.set(qn("w:ascii"), LATIN_FONT)
    st._element.rPr.rFonts.set(qn("w:hAnsi"), LATIN_FONT)
    st._element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = rgb(color)
    st.paragraph_format.space_before = Pt(before)
    st.paragraph_format.space_after = Pt(after)
    st.paragraph_format.keep_with_next = True

caption = styles["Caption"]
caption.font.name = BODY_FONT
caption.font.size = Pt(8.5)
caption.font.color.rgb = rgb(MUTED)
caption.paragraph_format.space_after = Pt(8)
caption.paragraph_format.keep_with_next = False

lead_style = styles.add_style("Lead Callout", WD_STYLE_TYPE.PARAGRAPH)
lead_style.base_style = normal
lead_style.paragraph_format.left_indent = Inches(0.12)
lead_style.paragraph_format.right_indent = Inches(0.05)
lead_style.paragraph_format.space_before = Pt(8)
lead_style.paragraph_format.space_after = Pt(10)
lead_style.paragraph_format.line_spacing = 1.25

num_id, bullet_id = build_numbering(doc)

# COVER
paragraph(doc, "科研数据驱动展陈提案", align=WD_ALIGN_PARAGRAPH.LEFT, after=34)
p = paragraph(doc, align=WD_ALIGN_PARAGRAPH.LEFT, after=2)
r = p.add_run("EUCLID")
set_run(r, size=42, bold=True, color=NAVY, font=LATIN_FONT)
p = paragraph(doc, align=WD_ALIGN_PARAGRAPH.LEFT, after=8)
r = p.add_run("看见不可见的宇宙")
set_run(r, size=25, bold=True, color=VIOLET)
p = paragraph(doc, align=WD_ALIGN_PARAGRAPH.LEFT, after=18)
r = p.add_run("从巡天规则、公众发现到三维宇宙结构")
set_run(r, size=13.5, color=MUTED)
set_bottom_border(p, color=CYAN, size=14, space=10)
paragraph(doc, "这不是一组天文图片播放器，而是一条让观众亲自完成“测量—识别—推断”的科学体验。", after=14)
figure(
    doc,
    ROOT / "报告" / "figures" / "data_product_montage.png",
    6.42,
    "Euclid 本地真实数据产品：拼接图、校准图、二维光谱、PSF 与拥挤场切图。",
    "Euclid data product montage",
    "Montage of local Euclid FITS-derived image, spectrum, PSF and cutout products",
)
p = paragraph(doc, align=WD_ALIGN_PARAGRAPH.LEFT, after=0)
r = p.add_run("交付建议稿  ·  2026.08  ·  基于 Q1/Q2 公开资料与本地样例数据")
set_run(r, size=9.5, bold=True, color=MUTED)

page_break(doc)
doc.add_heading("一页结论", level=1)
lead(doc, "建议", "以“暗物质侦探局”为核心记忆点，以“巡天控制室”和“宇宙光锥”组成前后叙事；三个模块共用一条数据链，不再各做一个网页。")
numbered_item(doc, "不是数据不足。", "现有资料已经覆盖任务设计、VIS/NISP 仪器、Q1/Q2 图像与目录、PSF、噪声、质量标志、二维光谱及公众传播素材，足以完成第一轮展项原型。", num_id)
numbered_item(doc, "真正缺少的是展陈转换。", "旧 Demo 能解释概念，却没有把观众放进科学过程；新方案让观众承担望远镜操作员、透镜筛选者和宇宙地图探索者三种角色。", num_id)
numbered_item(doc, "优先做一件能被记住的展项。", "如果预算只允许先深化一个模块，选择“暗物质侦探局”：真实 Euclid 图像、人类与 AI 协作、强视觉现象和明确科学问题同时成立。", num_id)
doc.add_heading("交付目标", level=2)
bullet_item(doc, "数据源：", "保留官方页面、论文、公开媒体、Q1/Q2 代表样例、下载清单与授权信息。", bullet_id)
bullet_item(doc, "研究报告：", "解释 Euclid 为什么巡天、如何产生数据，以及如何由统计推断暗物质和暗能量。", bullet_id)
bullet_item(doc, "展项 Demo：", "三幕各一套可运行原型，并附数据映射、交互脚本、设备清单、科学风险和升级路径。", bullet_id)
doc.add_heading("对外表达的核心句", level=2)
lead(doc, "主叙事", "Euclid 不是直接拍到暗物质；它用同一规则测量海量星系，再从微弱但一致的统计规律中推断不可见宇宙。")

page_break(doc)
doc.add_heading("已有数据能支撑什么", level=1)
paragraph(doc, "截至本次整理，本地已核验 1,666 个内容文件，约 6.82 GiB。数据量不是主要约束，更重要的是把每种数据的科学含义、展示用途和边界分开。")
table = doc.add_table(rows=1, cols=4)
headers = ["证据层", "本地已有内容", "可支撑的展陈", "必须说明的边界"]
mark_header_row(table.rows[0])
for i, text in enumerate(headers):
    cell = table.cell(0, i)
    set_cell_shading(cell, NAVY)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    set_run(r, size=9, bold=True, color=WHITE)
rows = [
    ("观测", "VIS/NISP、四次抖动、巡天足迹", "扫描与均匀覆盖", "规划参数会随任务更新"),
    ("像素", "SCI/BKG/RMS/FLG、PSF、二维光谱", "误差、坏像素与处理复杂度", "质量层不能当普通亮度"),
    ("对象", "MER/PHZ/SPE 目录与样例统计", "从图像到红移和对象属性", "样例不能外推全任务"),
    ("发现", "公开强透镜图集与 Space Warps", "公众识别、人机协作", "强透镜不等于弱透镜主探针"),
]
for ridx, row in enumerate(rows, start=1):
    cells = table.add_row().cells
    if ridx % 2 == 0:
        for c in cells:
            set_cell_shading(c, PALE)
    for i, text in enumerate(row):
        p = cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 0 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(text)
        set_run(r, size=8.8, bold=(i == 0), color=NAVY if i == 0 else INK)
set_table_geometry(table, [1320, 2640, 2640, 2760])
paragraph(doc, "表 1｜本地数据与展陈用途的对应关系。", style="Caption", align=WD_ALIGN_PARAGRAPH.CENTER, after=10)
doc.add_heading("三个明确的科学判断", level=2)
bullet_item(doc, "巡天不是拍大图：", "统一选区、重复观测、稳定仪器、统一处理和可建模选择函数共同构成“巡天”。", bullet_id)
bullet_item(doc, "图像不是科学终点：", "科学信号必须与背景、噪声、质量标志和 PSF 一起解释，再转化为目录与统计量。", bullet_id)
bullet_item(doc, "暗宇宙来自统计推断：", "单个星系外观不足以证明弱透镜；需要海量星系的形状、位置和红移关系。", bullet_id)
lead(doc, "因此", "旧版“科学图像四层”和“从像素到数据库”仍有用，但应成为大展项的反馈层，而不是独立终点。")

page_break(doc)
doc.add_heading("总体体验：三种角色，一条证据链", level=1)
paragraph(doc, "观众不需要先读懂暗物质和暗能量。体验从一个可完成的动作开始，每一幕只保留一个主要交互，并把上一幕的结果交给下一幕。")
numbered_item(doc, "第一幕｜我是望远镜操作员。", "在限定时间内完成四次抖动扫描；漏扫、重复过多和坏像素都会影响最终覆盖。观众首先理解：公平测量比“拍得多”更重要。", num_id)
numbered_item(doc, "第二幕｜我是透镜筛选者。", "在真实 Euclid 图像中判断弧、重复像和爱因斯坦环；系统随后揭示 AI 置信度、其他观众意见与专家结论。", num_id)
numbered_item(doc, "第三幕｜我是宇宙地图探索者。", "沿红移方向走入三维光锥，从一个对象退回数万对象，看到质量筛选如何改变宇宙结构。", num_id)
doc.add_heading("三幕之间如何连接", level=2)
label_para(doc, "扫描 → 识别：", "第一幕生成的“可用天区”在第二幕变成候选图像来源，观众知道发现建立在合格观测之上。")
label_para(doc, "识别 → 推断：", "第二幕找到的单个特殊对象被放回第三幕的大样本中，说明个案发现与统计宇宙学是两种不同证据。")
label_para(doc, "出口信息：", "观众带走的不是“我看过一张星图”，而是“我完成过一次测量，并知道科学家如何从不可见现象留下的痕迹作出判断”。")
lead(doc, "空间原则", "网页负责运算和控制，墙面、地面、实体控制器、多人意见和声音负责形成展览体验。")

page_break(doc)
doc.add_heading("第一幕｜巡天控制室", level=1)
lead(doc, "一句话", "让观众用身体完成一次可能失败、能够修正的巡天。")
label_para(doc, "空间形式：", "墙面主投影 + 地面扫描区 + 实体控制环或方向盘；1–4 人共同操作。")
label_para(doc, "唯一主动作：", "移动下一次曝光的位置，使四次抖动覆盖探测器缝隙，同时保持各区域曝光尽量均匀。")
doc.add_heading("60 秒交互", level=2)
numbered_item(doc, "进入。", "地面出现不完整的天区网格，墙面显示当前覆盖率与剩余时间。", num_id)
numbered_item(doc, "扫描。", "观众推动曝光框；移动过快会漏扫，重复过多会浪费时间，背景和坏像素随扫描进入画面。", num_id)
numbered_item(doc, "合并。", "四次曝光自动拼接，系统计算完成度、均匀度和可用像素率。", num_id)
numbered_item(doc, "揭示。", "画面展开 SCI、RMS、FLG 与 PSF，说明每个像素都带着误差和质量边界。", num_id)
doc.add_heading("真实数据与设备层级", level=2)
bullet_item(doc, "数据：", "Q1 探测器布局、NIR/VIS 校准帧、Q2 SCI/BKG/RMS/FLG，以及官方抖动与巡天足迹。", bullet_id)
bullet_item(doc, "基础版：", "单屏 + 手柄；先验证规则和 20 秒上手。", bullet_id)
bullet_item(doc, "标准版：", "墙地联动投影 + 位置追踪；形成全身动作。", bullet_id)
bullet_item(doc, "标志版：", "加入实体控制环与 4–6 人协作，使“均匀测量”成为团队任务。", bullet_id)
lead(doc, "与旧 Demo 的区别", "旧版让观众在网页里比较采样；新版把均匀、重复、缺口与质量变成身体动作和即时后果。")

page_break(doc)
doc.add_heading("第二幕｜暗物质侦探局", level=1)
lead(doc, "一句话", "不是让 AI 给答案，而是让观众进入真实的“AI 预筛—公众识别—专家确认—模型解释”发现链。")
figure(
    doc,
    ROOT / "data" / "08_展项与传播素材" / "ESA_Euclid_strong_lenses_2025.jpg",
    5.95,
    "Euclid 捕获的强引力透镜候选。ESA/Euclid/Euclid Consortium/NASA；CC BY-SA 3.0 IGO。",
    "Euclid strong gravitational lens candidates",
    "Grid of strong gravitational lens candidates captured by Euclid",
)
doc.add_heading("观众如何参与", level=2)
numbered_item(doc, "先判断。", "在 8–12 秒内寻找弧、重复像或爱因斯坦环，并圈出可疑结构。", num_id)
numbered_item(doc, "再比较。", "系统揭示 AI 置信度、其他观众选择和专家结论；意见不一致时必须说明依据。", num_id)
numbered_item(doc, "最后建模。", "观众移动“隐藏质量”控制器，观察同一背景源如何形成弧、重复像或完整环。", num_id)
bullet_item(doc, "真实性：", "ESA 2026 年 Space Warps 向公众提供约 30 万幅经 AI 预筛的 Euclid 图像；此前工作已形成 500 个星系—星系强透镜候选。", bullet_id)
bullet_item(doc, "记忆点：", "每位观众的判断汇入候选墙，展厅当天形成一张不断变化的“公众发现地图”。", bullet_id)
lead(doc, "科学边界", "强透镜是公众可识别的入口；Euclid 主宇宙学还依赖弱透镜与星系聚类。普通星系的椭圆外观不能被解释为单体弱透镜证据。")

page_break(doc)
doc.add_heading("第三幕｜宇宙光锥", level=1)
lead(doc, "一句话", "让“距离就是回望时间”成为可以行走的空间，而不是菜单里的一个滑块。")
label_para(doc, "空间形式：", "6–10 米半透明幕或竖向光纤形成可穿行光锥；低配可改为弧形大屏与定向声场。")
label_para(doc, "唯一主动作：", "观众从“今天”向远处行走；位置对应红移层，沿途星系点云和声音随数据变化。")
two_figures(
    doc,
    ROOT / "报告" / "figures" / "catalog_sky_map.png",
    ROOT / "报告" / "figures" / "photoz_distribution.png",
    "本地 Q1 目录的天球分布与光度红移分布；光锥原型将由对象坐标和红移生成。",
)
doc.add_heading("观众看到的不是普通 3D 星空", level=2)
bullet_item(doc, "对象有来源：", "每个光点来自目录记录，能够回溯到图像、颜色、红移概率和质量标志。", bullet_id)
bullet_item(doc, "地图会变化：", "切换“原始选择/质量筛选”后，点云发生可解释变化，显示宇宙地图不是天然存在的成品。", bullet_id)
bullet_item(doc, "声音有数据规则：", "声音编码局部密度与红移层，并保留方位信息；不把亮度随意配成装饰性旋律。", bullet_id)
bullet_item(doc, "原型有现实入口：", "当前可用 Q1 PHZ 样例约 4 万行制作；正式展项再接入匹配目录或官方 Flagship 模拟。", bullet_id)
lead(doc, "关键区别", "普通飞行展示“对象在哪里”；宇宙光锥展示“位置如何由观测、红移估计、质量筛选和统计共同构成”。")

page_break(doc)
doc.add_heading("组合、预算与优先级", level=1)
paragraph(doc, "三个模块应共用视觉语言、数据服务和对象 ID，但可以按预算逐级落地。")
table = doc.add_table(rows=1, cols=4)
headers = ["版本", "空间配置", "主要设备", "适用目标"]
mark_header_row(table.rows[0])
for i, text in enumerate(headers):
    cell = table.cell(0, i)
    set_cell_shading(cell, NAVY)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    set_run(r, size=9, bold=True, color=WHITE)
budget_rows = [
    ("基础版", "三套独立屏幕", "触摸屏/手柄、普通音响", "完成 Demo 与内容验证"),
    ("标准版", "墙地扫描 + 多人透镜桌 + 弧形光锥", "投影、位置追踪、定向声音", "形成完整参观动线"),
    ("标志版", "沉浸扫描区 + 候选墙 + 半透明光锥", "实体控制器、多人追踪、光纤/幕、声场", "形成可传播的馆级装置"),
]
for ridx, row in enumerate(budget_rows, start=1):
    cells = table.add_row().cells
    if ridx == 2:
        for c in cells:
            set_cell_shading(c, PALE_VIOLET)
    for i, text in enumerate(row):
        p = cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i in (0, 3) else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(text)
        set_run(r, size=8.8, bold=(i == 0), color=VIOLET if i == 0 else INK)
set_table_geometry(table, [1200, 3000, 2760, 2400])
paragraph(doc, "表 2｜三种落地层级。标准版是本阶段推荐目标。", style="Caption", align=WD_ALIGN_PARAGRAPH.CENTER, after=10)
doc.add_heading("不再单独立项", level=2)
bullet_item(doc, "科学图像四层查看器：", "并入“巡天控制室”的结果揭示。", bullet_id)
bullet_item(doc, "从像素到数据库浏览器：", "并入“宇宙光锥”的对象回溯。", bullet_id)
bullet_item(doc, "普通缩放天图或 3D 星空：", "若不呈现选择、误差和推断，只会重复已有数字星空产品。", bullet_id)
bullet_item(doc, "装饰性暗物质灯光网：", "没有明确数据映射规则时不能称为暗物质分布。", bullet_id)
lead(doc, "优先级", "先完成“暗物质侦探局”高辨识度 Demo；其余两幕同步做低成本逻辑原型，待空间与预算明确后升级。")

page_break(doc)
doc.add_heading("Demo、科研校验与交付", level=1)
doc.add_heading("三项原型", level=2)
numbered_item(doc, "D1｜巡天控制室。", "实现四次抖动、缝隙/坏像素、均匀度评分和墙地双画面映射，验证 20 秒上手。", num_id)
numbered_item(doc, "D2｜暗物质侦探局。", "制作 30–50 个公开候选的分类包、伪影对照、AI 结果揭示和透镜质量模拟，明确图像授权与署名。", num_id)
numbered_item(doc, "D3｜宇宙光锥。", "由 PHZ/MER 字段生成 WebGL 点云，加入质量筛选、对象回溯和数据驱动声场。", num_id)
doc.add_heading("科研校验", level=2)
bullet_item(doc, "标记数据身份：", "所有画面区分真实公开数据、本地样例、官方模拟与教学模拟。", bullet_id)
bullet_item(doc, "表达不确定性：", "噪声、掩膜、PSF、选择函数和红移概率至少在一个交互节点可见。", bullet_id)
bullet_item(doc, "限制结论范围：", "不把漂亮图像等同于暗物质地图，不把 Q2 银河核球专项替代主河外巡天。", bullet_id)
bullet_item(doc, "保持可维护：", "图片、目录和叙事脚本分离；未来 Q2/DR1 更新时替换数据包，不重做整套程序。", bullet_id)
doc.add_heading("最终交付物", level=2)
bullet_item(doc, "数据源：", "`data/` 内官方资料、公开媒体、样例数据、清单及授权信息。", bullet_id)
bullet_item(doc, "文档：", "本布展建议用于决策；完整科研报告用于证据追溯。", bullet_id)
bullet_item(doc, "Demo：", "三幕可运行原型及交互脚本、设备清单、数据映射、科学风险和升级路径。", bullet_id)
doc.add_heading("主要外部依据", level=2)
sources = [
    ("ESA Euclid mission", "https://www.esa.int/Science_Exploration/Space_Science/Euclid"),
    ("ESA Euclid Space Warps", "https://www.esa.int/Science_Exploration/Space_Science/Euclid/Euclid_Space_Warps_help_spot_galaxies_bending_spacetime"),
    ("Euclid Q1 archive", "https://euclid.esac.esa.int/dr/q1/"),
    ("AMNH science visualization", "https://www.amnh.org/research/hayden-planetarium/science-visualization"),
    ("CERN HALO and exhibitions", "https://sciencegateway.cern/past-exhibitions-beyond-cern"),
    ("Exploratorium data visualization workshop", "https://annex.exploratorium.edu/new-media-studio/files/DatavisWorkshopSummary.pdf"),
]
for label, url in sources:
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.space_after = Pt(3)
    add_hyperlink(p, label, url)

doc.core_properties.title = "Euclid 布展建议"
doc.core_properties.subject = "Euclid 科研数据驱动展陈方案"
doc.core_properties.author = ""
doc.core_properties.keywords = "Euclid, 巡天, 暗物质, 科学展览, 数据可视化"

# Update fields on open.
settings = doc.settings._element
update = OxmlElement("w:updateFields")
update.set(qn("w:val"), "true")
settings.append(update)

if OUT.exists():
    os.chmod(OUT, 0o666)
doc.save(OUT)
print(OUT)
