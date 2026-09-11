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
OUT = ROOT / "报告" / "Euclid布展策划建议.docx"
BACKUP = TMP / "Euclid布展策划建议_上一版.docx"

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

# COVER — customer_pack structure with an independent Euclid visual override.
paragraph(doc, "空间科学主题展览策划建议书", align=WD_ALIGN_PARAGRAPH.LEFT, after=22)
p = paragraph(doc, align=WD_ALIGN_PARAGRAPH.LEFT, after=2)
r = p.add_run("EUCLID")
set_run(r, size=40, bold=True, color=NAVY, font=LATIN_FONT)
p = paragraph(doc, align=WD_ALIGN_PARAGRAPH.LEFT, after=7)
r = p.add_run("看不见的证据")
set_run(r, size=27, bold=True, color=VIOLET)
p = paragraph(doc, align=WD_ALIGN_PARAGRAPH.LEFT, after=13)
r = p.add_run("从天空普查到暗宇宙推断")
set_run(r, size=14, color=MUTED)
set_bottom_border(p, color=CYAN, size=14, space=9)
paragraph(doc, "本建议面向内容策划、空间设计与项目决策，提出一条可被观众参与、可由真实科研数据支撑、并具有公共传播辨识度的 Euclid 展览主线。", after=10)
figure(
    doc,
    ROOT / "报告" / "figures" / "data_product_montage.png",
    6.30,
    "Euclid 公开数据产品并非单张天图，而是图像、噪声、质量标志、光谱、PSF 与目录共同组成的证据系统。",
    "Euclid scientific data products",
    "Montage showing Euclid image, spectrum, point spread function and catalog-derived products",
)
p = paragraph(doc, align=WD_ALIGN_PARAGRAPH.LEFT, after=0)
r = p.add_run("策划建议版  ·  2026.08  ·  基于 ESA / Euclid Consortium / ENSCI / IRSA 公开资料与本地样例分析")
set_run(r, size=9.2, bold=True, color=MUTED)

page_break(doc)
doc.add_heading("策划摘要", level=1)
lead(doc, "核心提案", "将 Euclid 展览定位为一场“证据如何形成”的公众科学体验：观众不是旁观宇宙图片，而是在天空普查、证据判断和宇宙重建三个环节中，理解科学家如何从可见之光推断不可见的暗物质与宇宙演化。")
doc.add_heading("为什么这个题目值得做", level=2)
numbered_item(doc, "议题具有天然吸引力。", "暗物质、暗能量和宇宙地图拥有强烈的未知感，但公众通常只接触结论，缺少对“结论如何得到”的理解。Euclid 恰好能够把仪器、巡天、数据处理与统计推断串成完整故事。", num_id)
numbered_item(doc, "数据已经能够支撑策划深化。", "现有资料库含 1,666 个内容文件，约 6.82 GiB，覆盖任务论文、巡天设计、VIS/NISP 仪器、Q1/Q2 发布、代表性 FITS、高清图像与视频。策划可以直接围绕真实材料展开，而非依靠抽象概念包装。", num_id)
numbered_item(doc, "展览具备形成馆级记忆点的条件。", "建议以“暗物质法庭”为核心装置，以“天空普查局”和“宇宙切片机”构成前后叙事，并用“一张图的背面”作为随时可进入的辅助节点。三类空间分别承担协作、判断与沉浸。", num_id)
doc.add_heading("观众最终带走什么", level=2)
bullet_item(doc, "一句话认知：", "Euclid 不是直接拍到暗物质，而是以统一规则测量海量星系，再从微弱而一致的统计痕迹中推断不可见宇宙。", bullet_id)
bullet_item(doc, "一次身体经验：", "观众亲自经历“测量不完整会产生偏差”“单张图像不足以定案”“宇宙地图依赖距离与质量筛选”三个转折。", bullet_id)
bullet_item(doc, "一个传播记忆点：", "看不见的对象也可以被审理——它留下的形变、分布和时间演化就是证据。", bullet_id)
lead(doc, "推荐结论", "优先保证核心装置的叙事完整和群体参与，再增加沉浸面积。单纯扩大屏幕、播放高清星图，不会自然转化为更强的科学体验。")

page_break(doc)
doc.add_heading("一、选题基础：Euclid 为什么适合成为展览", level=1)
doc.add_heading("1. 一个正在发生的重大空间任务", level=2)
paragraph(doc, "Euclid 是欧洲空间局主导的空间宇宙学任务，利用高分辨率可见光成像、近红外成像和无狭缝光谱研究宇宙的大尺度结构。当前任务表述为覆盖约 14,000 平方度河外天空，主巡天约持续六年；目标量级包括约 15 亿个星系形状和约 3,500 万个光谱红移。它所回答的不是“某一颗星系长什么样”，而是“物质如何分布、结构如何增长、宇宙膨胀如何变化”。")
paragraph(doc, "这一任务的公共传播价值在于：它把极其抽象的暗物质、暗能量问题，落实为一套能够被解释的测量行动。观众可以从望远镜为何选择某片天空、为何重复观测、为何需要红外颜色与光谱，一直追问到星系形状和位置如何进入统计分析。")
doc.add_heading("2. 师兄提出的第二个问题：什么是巡天，为什么要巡天", level=2)
lead(doc, "适合展厅的解释", "定点观测像用显微镜研究一个样本；巡天像为天空测绘和进行人口普查。巡天的关键不是照片多，而是选区、深度、测量标准与遗漏规律都能够被描述。")
bullet_item(doc, "发现未知：", "系统扫描不只检查已知目标，也会发现异常对象和此前未列入目标清单的结构。", bullet_id)
bullet_item(doc, "建立总体：", "只有样本如何进入目录是可解释的，观测到的比例和分布才可能代表宇宙中的总体规律。", bullet_id)
bullet_item(doc, "测量微弱信号：", "弱引力透镜对单个星系形状的改变小于星系本身的随机差异，必须依靠大样本平均并控制仪器系统误差。", bullet_id)
bullet_item(doc, "覆盖宇宙体积：", "星系聚类需要大量对象的位置与距离，才能看见宇宙网并比较不同宇宙时期的结构增长。", bullet_id)
doc.add_heading("3. 仪器参数应服务于故事", level=2)
paragraph(doc, "VIS 由 36 块 CCD 组成，总像素约 609 MP，主要用于稳定测量星系形状；NISP 以 Y/J/H 近红外成像和无狭缝光谱估计距离。常规观测包含四次抖动，用于覆盖探测器间隙、降低坏像素影响并改善光谱处理。策划表达应把这些参数转化为“为什么这样测”，而非制作一面参数墙。")

page_break(doc)
doc.add_heading("二、科学叙事：从光到证据", level=1)
paragraph(doc, "展览的科学主线应保持一条连续因果链。每个展项只承担其中一个关键转折，但所有画面、数据和互动都能回到这条链上。")
numbered_item(doc, "先决定如何测。", "科学问题决定天空选区、面积、深度、波段和重复方式；银河平面、尘埃和黄道光会影响可用天空。", num_id)
numbered_item(doc, "再记录光。", "VIS 测量清晰形状，NISP 提供近红外颜色和光谱；同一片天空经过多次抖动观测。", num_id)
numbered_item(doc, "给每个像素附上可信度。", "科学图像必须与背景、噪声、方差、质量位和 PSF 一起使用，漂亮不等于可靠。", num_id)
numbered_item(doc, "把光点变成对象。", "图像中的源被赋予统一编号，并形成位置、亮度、颜色、形态、光度红移和谱线等目录字段。", num_id)
numbered_item(doc, "从对象形成总体。", "星系形状、位置、红移、掩膜与选择函数共同进入弱透镜、星系聚类及其交叉相关。", num_id)
numbered_item(doc, "最后讨论不可见宇宙。", "暗物质分布、结构增长和膨胀史不是从一张图片直接读出，而是统计模型对大量证据的联合解释。", num_id)
doc.add_heading("本地资料可以支撑到哪一层", level=2)
table = doc.add_table(rows=1, cols=4)
headers = ["证据层", "已有材料", "策划用途", "表达边界"]
mark_header_row(table.rows[0])
for i, text in enumerate(headers):
    cell = table.cell(0, i); set_cell_shading(cell, NAVY)
    p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text); set_run(r, size=8.8, bold=True, color=WHITE)
rows = [
    ("巡天设计", "任务论文、宽/深场、四次抖动、足迹", "解释为何统一测量", "任务参数会更新"),
    ("像素产品", "SCI/BKG/RMS/FLG、二维光谱、PSF", "表现误差与处理", "质量位不能当亮度"),
    ("对象目录", "MER/PHZ/SPE 与本地统计", "解释图像如何成为数据库", "样例不代表全任务"),
    ("公众发现", "强透镜候选、ESA 图像与公众科学资料", "形成判断与协作", "强透镜不是弱透镜主探针"),
]
for ridx, row in enumerate(rows, 1):
    cells = table.add_row().cells
    if ridx % 2 == 0:
        for c in cells: set_cell_shading(c, PALE)
    for i, text in enumerate(row):
        p = cells[i].paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 0 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(text); set_run(r, size=8.5, bold=(i == 0), color=NAVY if i == 0 else INK)
set_table_geometry(table, [1320, 2660, 2640, 2740])
paragraph(doc, "表 1｜科研证据与策划用途。", style="Caption", align=WD_ALIGN_PARAGRAPH.CENTER, after=8)
lead(doc, "策划原则", "每一处视觉奇观都要回答两个问题：它由什么数据或模型产生？观众通过什么动作理解它，而不是只被它包围？")

doc.add_heading("三、国际同类实践带来的方法启示", level=1)
paragraph(doc, "国际优秀项目的共同点不是“屏幕更大”，而是让数据、叙事、空间和现场引导形成同一体验系统。以下案例用于提炼方法，不作为版式或装置复制对象。")
doc.add_heading("1. 美国自然历史博物馆：让数据成为有时间方向的故事", level=2)
paragraph(doc, "Hayden Planetarium 的空间节目由天文学家、科学可视化人员与艺术家共同开发。其近期 Gaia 主题节目以近 20 亿颗恒星的位置、距离和运动数据为基础，把观众带入银河系过去与未来的运动过程。可借鉴之处是：数据不是作为说明文字出现，而是决定镜头路径、时间尺度、声音与叙事转折。")
doc.add_heading("2. CERN Science Gateway：把看不见的尺度转化为感官秩序", level=2)
paragraph(doc, "Ryoji Ikeda 的五通道视听装置 data.gram [n°4] 使用 CERN、NASA 等机构的数据，在量子尺度、人体尺度与星系团尺度之间建立严格的视听对应。其启示不是追随极简视觉风格，而是为每种声音、亮度、速度和排列建立数据规则，使观众能够感到“尺度变化”，而不是观看随机生成的科技纹理。")
doc.add_heading("3. Ars Electronica Deep Space 8K：沉浸空间需要现场控制", level=2)
paragraph(doc, "Deep Space 8K 采用 16×9 米墙面与同尺度地面投影，并结合激光追踪、实时三维数据与定时讲解。其经验说明，大型沉浸空间最有效的状态往往不是全天自动循环，而是“自由探索 + 短时现场节目”并行；讲解员可以改变视角、追问观众并把壮观画面重新锚定到科学问题。")
doc.add_heading("转化为本项目的四项原则", level=2)
bullet_item(doc, "真实数据决定视觉行为：", "颜色、亮度、密度、声音和运动都应有明确映射，不用装饰性“宇宙粒子”代替证据。", bullet_id)
bullet_item(doc, "群体参与优于单人点屏：", "宇宙学是总体测量，协作、投票和意见差异本身就是合适的展览语言。", bullet_id)
bullet_item(doc, "沉浸与解释同时存在：", "每个大型画面应配一个能够被看懂的转折，而不是连续输出奇观。", bullet_id)
bullet_item(doc, "现场节目能够提升复访：", "核心空间预留 5–8 分钟讲解模式，用同一装置支持日常自由体验、团体课程和主题活动。", bullet_id)

doc.add_heading("四、总体策划结构", level=1)
lead(doc, "展览名称建议", "《看不见的证据：Euclid 与暗宇宙测量》")
doc.add_heading("1. 三幕主叙事", level=2)
numbered_item(doc, "天空不是随便拍：天空普查局。", "观众协作安排观测，第一次直观看见漏测、重复、背景和坏像素如何改变样本。", num_id)
numbered_item(doc, "看见不等于定案：暗物质法庭。", "观众围绕同一组图像和统计证据进行判断，理解科学结论来自多条证据而非权威揭晓。", num_id)
numbered_item(doc, "地图不是天然存在：宇宙切片机。", "观众沿红移方向进入可行走的数据空间，看到距离、质量筛选和样本选择如何改变宇宙结构。", num_id)
doc.add_heading("2. 一条完整参观路径", level=2)
table = doc.add_table(rows=1, cols=5)
headers = ["阶段", "空间角色", "观众动作", "主要认知", "建议停留"]
mark_header_row(table.rows[0])
for i, text in enumerate(headers):
    cell = table.cell(0, i); set_cell_shading(cell, NAVY)
    p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text); set_run(r, size=8.4, bold=True, color=WHITE)
journey = [
    ("引子", "证据入口", "选择“你相信什么”", "提出暗宇宙问题", "2 分钟"),
    ("第一幕", "测量者", "协作完成天空覆盖", "巡天是受控测量", "5 分钟"),
    ("第二幕", "陪审员", "标记、比较、辩论", "单一线索不足", "7–9 分钟"),
    ("第三幕", "地图探索者", "行走、筛选、回溯", "距离与选择塑造地图", "5–7 分钟"),
    ("出口", "证据签名", "留下判断并查看总体", "个人判断进入群体统计", "2 分钟"),
]
for ridx, row in enumerate(journey, 1):
    cells = table.add_row().cells
    if ridx % 2 == 0:
        for c in cells: set_cell_shading(c, PALE)
    for i, text in enumerate(row):
        p = cells[i].paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i in (0, 1, 4) else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(text); set_run(r, size=8.2, bold=(i == 0), color=VIOLET if i == 0 else INK)
set_table_geometry(table, [920, 1300, 2500, 3200, 1440])
paragraph(doc, "表 2｜完整路径约 21–25 分钟，也可在 10 分钟内完成核心体验。", style="Caption", align=WD_ALIGN_PARAGRAPH.CENTER, after=8)
doc.add_heading("3. 目标人群与阅读层级", level=2)
bullet_item(doc, "亲子与普通观众：", "先通过身体动作和判断获得结论，术语在结果出现后解释。", bullet_id)
bullet_item(doc, "中学生与学校团体：", "增加选择函数、PSF、红移和证据不确定性的任务卡。", bullet_id)
bullet_item(doc, "天文爱好者与专业观众：", "开放数据来源、产品字段、论文与下载入口，允许继续追溯。", bullet_id)
lead(doc, "统一视觉母题", "“证据标记”贯穿全展：网格表示测量规则，细线表示数据关联，紫色表示推断，青色表示可核验的观测。")

doc.add_heading("五、核心展项 A：天空普查局", level=1)
lead(doc, "核心问题", "为什么研究宇宙不能只挑最好看的目标，而要用统一规则测量大片天空？")
doc.add_heading("空间与场景", level=2)
paragraph(doc, "建议采用 5–8 米墙面主画面与可感应地面形成“观测调度大厅”。墙面不是播放任务宣传片，而是显示尚未完成的天空网格、观测时间、背景条件和探测器状态；地面对应望远镜当前指向。中央设置一个低学习成本的实体控制环，支持 2–6 人共同决定下一次曝光位置。")
doc.add_heading("观众行为脚本", level=2)
numbered_item(doc, "接收任务。", "系统给出有限时间和一片包含亮星、尘埃、探测器缝隙的目标天区。", num_id)
numbered_item(doc, "安排四次抖动。", "参与者必须用有限次数覆盖缝隙，同时避免大面积重复和背景过高区域。", num_id)
numbered_item(doc, "合并观测。", "墙面从单次曝光切换为拼接图，并给出覆盖率、均匀度、可用像素率和遗漏对象。", num_id)
numbered_item(doc, "比较另一组结果。", "不同团队的策略并列出现，使“选择方法会改变样本”成为可讨论结果。", num_id)
doc.add_heading("内容与数据", level=2)
bullet_item(doc, "任务规则：", "采用 Euclid 真实的多次抖动、探测器布局和宽巡天选区逻辑；时长与范围按展厅节奏缩放。", bullet_id)
bullet_item(doc, "反馈图层：", "引入 SCI、RMS、FLG 与 PSF 概念，让观众知道可用数据不只由亮度决定。", bullet_id)
bullet_item(doc, "群体输出：", "当天各团队结果汇总为一张“测量偏差地图”，可用于讲解员追问：哪一种策略最公平？", bullet_id)
doc.add_heading("策划辨识度与实施要点", level=2)
paragraph(doc, "该展项的识别度来自“全身协作完成一次可能失败的测量”，而不是常见的望远镜操控模拟。主要设备包括墙面投影或 LED、地面投影、位置追踪、实体控制器与本地运算主机。应提供 60–90 秒自由体验和 5 分钟讲解模式；操作区不宜只允许一名观众，否则会削弱巡天的总体性。")
lead(doc, "成功标准", "观众离开时能说出：覆盖得多不等于测得好；只有规则一致、遗漏可知，样本才可用于统计。")

doc.add_heading("六、核心展项 B：暗物质法庭", level=1)
lead(doc, "核心问题", "看不见的暗物质凭什么被科学家认为存在？")
figure(
    doc,
    ROOT / "data" / "08_展项与传播素材" / "ESA_Euclid_strong_lenses_2025.jpg",
    5.75,
    "Euclid 强引力透镜候选图像。强透镜提供直观入口，但完整暗宇宙叙事还必须区分弱透镜、星系聚类与统计推断。",
    "Euclid gravitational lens candidates",
    "A grid of Euclid strong gravitational lens candidates showing arcs and repeated images",
)
doc.add_heading("空间与角色", level=2)
paragraph(doc, "建议设置一张 6–10 人环形“证据桌”和一面竖向证据墙。观众不是寻找唯一正确答案的答题者，而是陪审员：每轮面对一组图像、伪影、AI 评分、其他观众意见和简化模型，必须决定“证据是否足够”“还缺什么”。主持系统只在提交理由后揭示专家判断。")
doc.add_heading("三类证据连续出现", level=2)
numbered_item(doc, "个案证据：强透镜。", "观众寻找弧、重复像和环状结构，同时与旋涡臂、星系并合和图像伪影对照。", num_id)
numbered_item(doc, "总体证据：弱透镜。", "画面从单个星系退到成千上万星系；只有相关形变在统计上累积后，隐藏质量的分布才开始显现。", num_id)
numbered_item(doc, "结构证据：星系聚类。", "加入星系位置和红移，比较不同宇宙时期的宇宙网与结构增长，说明同一问题需要多种探针互相校验。", num_id)
doc.add_heading("为什么这比普通“找透镜”更成立", level=2)
bullet_item(doc, "它把不确定性放在台面上：", "AI、公众和专家可能不一致，科学判断因此表现为证据权重而非答案揭晓。", bullet_id)
bullet_item(doc, "它具有群体戏剧性：", "同一轮参与者可以公开站队，证据墙实时显示意见如何随新证据改变。", bullet_id)
bullet_item(doc, "它能承接公共科学：", "公众对候选的标记可与 ESA/Euclid 的公民科学方法相呼应，但展厅数据集应经过科学团队预先筛选与授权核验。", bullet_id)
bullet_item(doc, "它能准确解释暗物质：", "强透镜负责“看见痕迹”，弱透镜与聚类负责“形成总体”；不把任何一张漂亮图直接称为暗物质地图。", bullet_id)
lead(doc, "核心传播句", "法庭没有拍到被告，但不同证据都要求某种不可见质量存在；科学的力量来自证据可以被重复检查。")

page_break(doc)
doc.add_heading("七、核心展项 C：宇宙切片机", level=1)
lead(doc, "核心问题", "二维天空如何变成具有距离和时间方向的宇宙地图？")
two_figures(
    doc,
    ROOT / "报告" / "figures" / "catalog_sky_map.png",
    ROOT / "报告" / "figures" / "photoz_distribution.png",
    "本地 Q1 目录的天球分布与光度红移样例。图中统计仅代表所下载样例及其选择条件。",
)
doc.add_heading("空间构想", level=2)
paragraph(doc, "建议以 6–10 米半透明幕、竖向光纤或弧形屏形成可以穿行的“光锥”。入口端代表今天，向内行走对应更高红移和更早宇宙。观众所在位置决定当前切片；星系点云、局部密度与声音层随切片变化。空间不是一段预录飞行，而是一台可以停下、回退、筛选和追溯对象的测量装置。")
doc.add_heading("三次认知转折", level=2)
numbered_item(doc, "从角位置到距离。", "同一片二维星空因红移信息获得第三维；观众理解颜色与光谱为何是宇宙地图的一部分。", num_id)
numbered_item(doc, "从原始目录到可用样本。", "切换质量标志、红移可信度和深度筛选，点云明显变化，显示地图包含测量条件。", num_id)
numbered_item(doc, "从单个对象到宇宙网。", "继续后退时，单个星系失去主角地位，密度、空洞和丝状结构成为可见对象。", num_id)
doc.add_heading("声音与视觉映射规则", level=2)
bullet_item(doc, "颜色：", "优先表示红移层、数据类型或可信度，不将不可见波段随意染成“真实颜色”。", bullet_id)
bullet_item(doc, "亮度与尺寸：", "采用对数压缩并设置上限，避免少数亮源遮蔽总体结构。", bullet_id)
bullet_item(doc, "声音：", "声源方向对应空间位置，密度影响事件频率，红移层影响音色；所有映射在展签中可查。", bullet_id)
bullet_item(doc, "对象回溯：", "选择任一光点，可返回其图像、测光、红移概率和质量信息，保证沉浸画面与数据证据相连。", bullet_id)
lead(doc, "与常见宇宙飞行的区别", "普通飞行回答“宇宙里有什么”；宇宙切片机回答“这张宇宙地图是怎样被测量、筛选和重建出来的”。")

doc.add_heading("八、辅助节点：一张图的背面", level=1)
paragraph(doc, "主展项之外，需要一个不排队、可在 30 秒内进入的辅助节点，负责解释“科学图像为什么不是一张普通照片”。建议以真实 Q2 或 Q1 图像为中心，把同一位置的科学信号、背景、噪声、质量标志和 PSF 并置在一张可翻转的数字证物台上。")
doc.add_heading("观众可以做什么", level=2)
numbered_item(doc, "先凭眼睛选一个亮点。", "系统记录观众认为“最值得研究”的对象。", num_id)
numbered_item(doc, "再翻到背景和噪声层。", "某些亮点可能位于高背景区，或不确定度很大。", num_id)
numbered_item(doc, "最后查看质量标志与 PSF。", "观众重新判断该对象是否可用，并看到仪器模糊会如何改变形状。", num_id)
doc.add_heading("节点价值", level=2)
bullet_item(doc, "承担术语解释：", "SCI、RMS、FLG、PSF 等术语在操作后出现，避免入口堆叠概念。", bullet_id)
bullet_item(doc, "承担排队缓冲：", "可布置 2–4 个并行台位，也可嵌入三大主展项之间。", bullet_id)
bullet_item(doc, "承担科学可信度：", "把误差和坏数据公开展示，表明本展不是用“真实数据”作为装饰标签。", bullet_id)
doc.add_heading("可配套的非互动内容", level=2)
paragraph(doc, "一面小型实物与图解墙可解释 VIS 探测器拼接、NISP 滤镜与无狭缝光谱；另一面展示 Euclid 宽巡天、深场和银河核球专项的区别。高清图像与任务视频适合用于入口吸引和休息区，但不应替代核心因果叙事。")
figure(
    doc,
    ROOT / "报告" / "figures" / "data_product_montage.png",
    5.95,
    "本地真实 FITS 生成的多类产品快视：不同图层承担不同科学作用。",
    "Euclid data layers and products",
    "Montage of multiple Euclid scientific data layers and derived products",
)

doc.add_heading("九、空间组合与建设层级", level=1)
paragraph(doc, "三大主展项不应被理解为三台独立设备，而应共享视觉语言、对象编号、数据服务和讲解脚本。空间大小变化时，优先保持叙事顺序和群体关系，再调整投影尺度。")
table = doc.add_table(rows=1, cols=5)
headers = ["建设层级", "建议面积", "核心组合", "主要系统", "适用情境"]
mark_header_row(table.rows[0])
for i, text in enumerate(headers):
    cell = table.cell(0, i); set_cell_shading(cell, NAVY)
    p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text); set_run(r, size=8.4, bold=True, color=WHITE)
levels = [
    ("紧凑型", "120–180 m²", "法庭为核心；普查局与切片机缩为墙面版", "3–5 台主机、4–6 路显示、定向声音", "临展或既有空间改造"),
    ("标准型", "220–320 m²", "三幕完整；加入证物台和短讲区", "墙地投影、多人追踪、环形桌、弧形屏", "本阶段优先建议"),
    ("标志型", "400 m²以上", "可穿行光锥、完整证据墙、现场节目", "高亮投影/LED、光纤或半透幕、空间声场", "馆级重点更新"),
]
for ridx, row in enumerate(levels, 1):
    cells = table.add_row().cells
    if ridx == 2:
        for c in cells: set_cell_shading(c, PALE_VIOLET)
    for i, text in enumerate(row):
        p = cells[i].paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i in (0, 1, 4) else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(text); set_run(r, size=8.1, bold=(i == 0), color=VIOLET if i == 0 else INK)
set_table_geometry(table, [1120, 1120, 2860, 2860, 1400])
paragraph(doc, "表 3｜面积与设备均为前期策划尺度，须在场地测绘和系统询价后确认。", style="Caption", align=WD_ALIGN_PARAGRAPH.CENTER, after=8)
doc.add_heading("动线与运营建议", level=2)
bullet_item(doc, "入口不要先讲任务历史：", "用“你能证明看不见的东西存在吗？”直接提出问题，再在行动中补充任务背景。", bullet_id)
bullet_item(doc, "核心装置允许旁观：", "围观者应能从大画面理解当前任务，不必只有操作者获得内容。", bullet_id)
bullet_item(doc, "自由参观与现场节目并行：", "每小时安排若干次 5–8 分钟的讲解模式，提升团体接待、活动策划和复访价值。", bullet_id)
bullet_item(doc, "考虑无障碍替代操作：", "站立感应装置同时提供手持或低位控制；音频信息配字幕，色彩编码同时配形状或文字。", bullet_id)
doc.add_heading("不建议作为主展项的形式", level=2)
bullet_item(doc, "只可缩放的高清星图：", "视觉资源丰富，但缺少问题、行动和反馈，适合作为背景素材而非核心。", bullet_id)
bullet_item(doc, "普通三维宇宙漫游：", "如果不表现红移、筛选和误差，只会重复成熟的数字星空产品。", bullet_id)
bullet_item(doc, "装饰性暗物质光网：", "没有数据映射和科学说明时，不应被命名为暗物质分布。", bullet_id)

page_break(doc)
doc.add_heading("十、内容资源与科学资产", level=1)
paragraph(doc, "现有资料已经覆盖策划深化所需的主要证据。下一阶段重点不是继续无边界下载，而是为选定展项建立可授权、可追溯、可替换的内容包。")
table = doc.add_table(rows=1, cols=4)
headers = ["资源类别", "现有内容", "主要用途", "后续处理"]
mark_header_row(table.rows[0])
for i, text in enumerate(headers):
    cell = table.cell(0, i); set_cell_shading(cell, NAVY)
    p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text); set_run(r, size=8.7, bold=True, color=WHITE)
assets = [
    ("任务与仪器", "ESA/Euclid 页面、任务总览、VIS/NISP 论文", "任务背景、参数、仪器图解", "核验最新表述与图片许可"),
    ("Q1 样例", "35 个代表性 FITS，覆盖图像、光谱、PSF、目录", "普查局、证物台、切片机", "选定同一 tile 并建立对象关联"),
    ("Q2 专项", "545 个 FITS、切图、PSF、银河核球图像", "拥挤场、背景、噪声与质量层", "按正式编码解释质量位"),
    ("传播素材", "ESA 高分辨率图像、动画和视频", "入口、休息区、媒体宣传", "逐项登记署名与使用条件"),
    ("模拟与模型", "Euclid Flagship 论文与公开入口", "弱透镜与宇宙网表达", "获取适合展示的授权数据切片"),
]
for ridx, row in enumerate(assets, 1):
    cells = table.add_row().cells
    if ridx % 2 == 0:
        for c in cells: set_cell_shading(c, PALE)
    for i, text in enumerate(row):
        p = cells[i].paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 0 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(text); set_run(r, size=8.25, bold=(i == 0), color=NAVY if i == 0 else INK)
set_table_geometry(table, [1440, 3000, 2460, 2460])
paragraph(doc, "表 4｜现有内容资源及后续处理重点。", style="Caption", align=WD_ALIGN_PARAGRAPH.CENTER, after=8)
doc.add_heading("内容生产的四条底线", level=2)
bullet_item(doc, "区分数据身份：", "真实公开数据、经过选择的样例、官方模拟和教学模型必须有清楚标记。", bullet_id)
bullet_item(doc, "保存来源链：", "每张图、每段视频、每个目录字段都保留来源、版本、许可和加工记录。", bullet_id)
bullet_item(doc, "不放大样例结论：", "本地目录的行数、红移分布和天区结构只描述所下载产品，不外推为整个任务结果。", bullet_id)
bullet_item(doc, "为更新预留接口：", "未来数据发布时替换内容包，不把日期、面积和数据量写死在程序画面中。", bullet_id)

page_break(doc)
doc.add_heading("十一、实施路径与评估", level=1)
doc.add_heading("建议工作阶段", level=2)
numbered_item(doc, "概念深化与科学审查。", "确定展览名称、主问题、三幕关系、目标人群和关键科学表述；形成空间草图、交互脚本和内容清单。", num_id)
numbered_item(doc, "内容样片与交互验证。", "用代表性数据制作短流程样片，分别测试理解度、等待时间、多人协作和讲解员控制；此阶段不追求最终硬件效果。", num_id)
numbered_item(doc, "技术设计与场地联调。", "完成投影、追踪、声场、控制器、网络与维护方案；同步确定素材授权、字幕、无障碍与消防动线。", num_id)
numbered_item(doc, "试运行与持续更新。", "通过观众观察、访谈和系统日志调整难度；建立数据替换、故障降级和内容审校流程。", num_id)
doc.add_heading("策划评估指标", level=2)
table = doc.add_table(rows=1, cols=4)
headers = ["维度", "关键问题", "建议指标", "观察方式"]
mark_header_row(table.rows[0])
for i, text in enumerate(headers):
    cell = table.cell(0, i); set_cell_shading(cell, NAVY)
    p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text); set_run(r, size=8.7, bold=True, color=WHITE)
metrics = [
    ("吸引", "观众是否愿意停下", "3 秒内识别问题；旁观者可看懂进度", "停留与围观记录"),
    ("操作", "是否无需长说明", "20 秒内开始；多人冲突可控", "首轮完成率"),
    ("理解", "是否形成因果认知", "能复述一个测量限制和一个证据链", "出口提问"),
    ("传播", "是否有独特记忆点", "愿意拍摄或向同伴解释，而非只拍背景", "访谈与分享内容"),
    ("维护", "是否可长期运营", "断网可运行、硬件降级有替代画面", "故障与恢复日志"),
]
for ridx, row in enumerate(metrics, 1):
    cells = table.add_row().cells
    if ridx % 2 == 0:
        for c in cells: set_cell_shading(c, PALE)
    for i, text in enumerate(row):
        p = cells[i].paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 0 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(text); set_run(r, size=8.2, bold=(i == 0), color=VIOLET if i == 0 else INK)
set_table_geometry(table, [1200, 2520, 3300, 2340])
paragraph(doc, "表 5｜评估应同时覆盖吸引、理解、传播和维护，而非只统计点击量。", style="Caption", align=WD_ALIGN_PARAGRAPH.CENTER, after=8)
doc.add_heading("优先决策事项", level=2)
bullet_item(doc, "先确定空间级别：", "120–180、220–320 或 400 平方米以上将直接影响叙事是否可穿行。", bullet_id)
bullet_item(doc, "先确定核心装置：", "若只能重点建设一项，优先“暗物质法庭”；它兼具科学问题、群体参与和传播辨识度。", bullet_id)
bullet_item(doc, "尽早引入科学顾问与讲解团队：", "科学审查不应只在完工前验收，讲解员也应参与脚本和控制模式设计。", bullet_id)

doc.add_heading("十二、科学表达边界与主要依据", level=1)
doc.add_heading("必须避免的误导", level=2)
bullet_item(doc, "不说 Euclid 直接拍到暗物质。", "应说它测量可见星系的形状、位置和距离，并通过透镜与聚类等统计痕迹推断物质分布。", bullet_id)
bullet_item(doc, "不把单个椭圆星系解释为弱透镜。", "星系本征形状差异远大于微弱剪切，必须依赖大量星系的相关统计。", bullet_id)
bullet_item(doc, "不把强透镜等同于主宇宙学探针。", "强透镜适合作为直观入口，Euclid 的主要宇宙学探针仍是弱透镜与星系聚类。", bullet_id)
bullet_item(doc, "不把 Q2 银河核球专项替代河外宽巡天。", "Q2 体现高分辨率和遗产科学能力，但研究对象和观测程序与主巡天不同。", bullet_id)
bullet_item(doc, "不把模拟伪装成观测。", "模拟可以帮助观众理解不可直接成像的结构，但必须明确模型假设与视觉编码。", bullet_id)
doc.add_heading("主要任务与数据依据", level=2)
sources = [
    ("Euclid Collaboration, Euclid. I. Overview of the Euclid mission", "https://doi.org/10.1051/0004-6361/202450810"),
    ("Euclid Collaboration, Euclid. II. The VIS instrument", "https://doi.org/10.1051/0004-6361/202450996"),
    ("Euclid Collaboration, Euclid. III. The NISP instrument", "https://doi.org/10.1051/0004-6361/202450786"),
    ("Euclid Consortium: The Euclid Surveys", "https://www.euclid-ec.org/science/surveys/"),
    ("NASA/IPAC IRSA: Euclid Quick Release 1 Overview", "https://irsa.ipac.caltech.edu/data/Euclid/docs/overview_q1.html"),
    ("Euclid Consortium: Q2 Galactic Bulge Survey", "https://www.euclid-ec.org/science/q2/"),
]
for label, url in sources:
    p = doc.add_paragraph(style="Normal"); p.paragraph_format.space_after = Pt(1)
    add_hyperlink(p, label, url)
doc.add_heading("国际展陈方法参考", level=2)
references = [
    ("American Museum of Natural History: Encounters in the Milky Way", "https://www.amnh.org/exhibitions/space-show"),
    ("Arts at CERN: Ryoji Ikeda, data.gram [n°4]", "https://arts.cern/commission/data-gram-n-4/"),
    ("Ars Electronica Center: Deep Space 8K", "https://ars.electronica.art/center/en/deepspace/"),
    ("Ars Electronica / ZEISS: Uniview 3.0", "https://ars.electronica.art/solutions/en/uniview-3-0/"),
]
for label, url in references:
    p = doc.add_paragraph(style="Normal"); p.paragraph_format.space_after = Pt(1)
    add_hyperlink(p, label, url)
p = label_para(doc, "最终判断  ", "Euclid 展览最有价值的不是再现一片更大的星空，而是让公众理解：看不见并不等于无法认识；当测量规则、误差和多条证据都可以被检查时，科学能够为不可见宇宙建立可靠解释。", after=2)
set_left_border(p)
doc.add_heading("提交策划会议确认的五项决议", level=2)
numbered_item(doc, "确认展览定位。", "以“看不见的证据”为总主题，以科学测量过程而非天文图片陈列作为项目差异点。", num_id)
numbered_item(doc, "确认建设层级。", "在紧凑型、标准型和标志型三档中确定目标面积与运营方式，作为后续空间和系统设计的边界。", num_id)
numbered_item(doc, "确认核心装置。", "原则上优先“暗物质法庭”，并明确天空普查局、宇宙切片机与辅助节点的配置关系。", num_id)
numbered_item(doc, "确认审查机制。", "建立策划、空间设计、教育传播与科学顾问共同参加的阶段审查，避免科学问题在视觉方案完成后才被动修正。", num_id)
numbered_item(doc, "确认内容资产流程。", "为图片、视频、目录和模拟建立来源、版本、授权、加工与替换记录，使展览能够跟随 Euclid 后续发布持续更新。", num_id)
lead(doc, "建议起点", "先围绕核心装置完成一次由策划、科学顾问、空间设计和讲解团队共同参加的脚本工作坊，再进入造型与设备方案。")

doc.core_properties.title = "Euclid 布展策划建议"
doc.core_properties.subject = "面向策划人的 Euclid 科研数据驱动展览建议"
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
