from pathlib import Path
from copy import deepcopy
import hashlib
import shutil
import os

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(r"C:\Users\Y\Documents\天文馆\Euclid")
TMP = ROOT / "tmp" / "euclid_docx"
REF = Path(r"C:\Software\Tencent\File\xwechat_files\wxid_4shecikg27xy22_8dab\msg\file\2026-08\LSST布展建议.docx")
OUT = ROOT / "报告" / "Euclid布展建议.docx"
EXPECTED_HASH = "907DFF511AA92B6C3349329650C9717D7678129673244F7600C2D4D15A64FAA4"

GREEN = "00AB44"
DARK = "353744"
GRAY = "666666"
LIGHT_GREEN = "EAF7EF"


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest().upper()


def set_run_font(run, size=10, bold=None, color=DARK, name="SimSun"):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def format_body(p, size=10, after=5, line=1.3, first=0):
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if first:
        pf.first_line_indent = Inches(first)
    for r in p.runs:
        set_run_font(r, size=size)
    return p


def add_body(doc, text="", *, first=0, size=10, after=5, bold_prefix=None):
    p = doc.add_paragraph(style="normal")
    if bold_prefix and text.startswith(bold_prefix):
        r1 = p.add_run(bold_prefix)
        set_run_font(r1, size=size, bold=True)
        r2 = p.add_run(text[len(bold_prefix):])
        set_run_font(r2, size=size)
    else:
        r = p.add_run(text)
        set_run_font(r, size=size)
    return format_body(p, size=size, after=after, first=first)


def add_bullet(doc, label, text, size=10):
    p = doc.add_paragraph(style="normal")
    pf = p.paragraph_format
    pf.left_indent = Inches(0.30)
    pf.first_line_indent = Inches(-0.18)
    pf.space_after = Pt(5)
    pf.line_spacing = 1.25
    r = p.add_run("●  ")
    set_run_font(r, size=size, color=DARK)
    r = p.add_run(label)
    set_run_font(r, size=size, bold=True)
    r = p.add_run(text)
    set_run_font(r, size=size)
    return p


def add_h1(doc, text):
    p = doc.add_paragraph(style="Heading 1")
    r = p.add_run(text)
    set_run_font(r, size=14, bold=True, color=DARK)
    p.paragraph_format.keep_with_next = True
    return p


def add_h2(doc, text):
    p = doc.add_paragraph(style="Heading 2")
    r = p.add_run(text)
    set_run_font(r, size=14, bold=True, color=GREEN)
    p.paragraph_format.keep_with_next = True
    return p


def shade_paragraph(p, fill=LIGHT_GREEN, left_color=GREEN):
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)
    bdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "18")
    left.set(qn("w:space"), "8")
    left.set(qn("w:color"), left_color)
    bdr.append(left)
    pPr.append(bdr)
    p.paragraph_format.left_indent = Inches(0.10)
    p.paragraph_format.right_indent = Inches(0.05)
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(8)
    return p


def add_callout(doc, title, text):
    p = doc.add_paragraph(style="normal")
    r = p.add_run(title + "  ")
    set_run_font(r, size=10, bold=True, color=GREEN)
    r = p.add_run(text)
    set_run_font(r, size=10)
    format_body(p, size=10, after=8, line=1.25)
    return shade_paragraph(p)


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    rid = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), rid)
    run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    rfonts = OxmlElement("w:rFonts")
    rfonts.set(qn("w:ascii"), "Arial Unicode MS")
    rfonts.set(qn("w:hAnsi"), "Arial Unicode MS")
    size = OxmlElement("w:sz")
    size.set(qn("w:val"), "18")
    rPr.extend([rfonts, color, underline, size])
    run.append(rPr)
    text_node = OxmlElement("w:t")
    text_node.text = text
    run.append(text_node)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def add_link(doc, label, url):
    p = doc.add_paragraph(style="normal")
    r = p.add_run(label + "：")
    set_run_font(r, size=9, bold=True)
    add_hyperlink(p, "打开官方页面", url)
    p.paragraph_format.space_after = Pt(5)
    return p


def add_picture(doc, path: Path, width, caption):
    p = doc.add_paragraph(style="normal")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(3)
    p.add_run().add_picture(str(path), width=Inches(width))
    c = doc.add_paragraph(style="normal")
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = c.add_run(caption)
    set_run_font(r, size=8, color=GRAY)
    c.paragraph_format.space_after = Pt(7)


def add_two_pictures(doc, left: Path, right: Path, caption: str):
    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for i, path in enumerate([left, right]):
        cell = table.cell(0, i)
        cell.width = Inches(3.15)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        cell.margin_left = cell.margin_right = 0
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(path), width=Inches(3.02))
        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = OxmlElement("w:tcBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:val"), "nil")
            tcBorders.append(el)
        tcPr.append(tcBorders)
    c = doc.add_paragraph(style="normal")
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = c.add_run(caption)
    set_run_font(r, size=8, color=GRAY)
    c.paragraph_format.space_after = Pt(7)


def new_page(doc):
    doc.add_page_break()


def clear_body(doc):
    body = doc._element.body
    sectPr = body.sectPr
    for child in list(body):
        if child is not sectPr:
            body.remove(child)


if sha256(REF) != EXPECTED_HASH:
    raise RuntimeError("Reference DOCX hash changed; distill again before building.")

if OUT.exists():
    os.chmod(OUT, 0o666)
shutil.copy2(REF, OUT)
os.chmod(OUT, 0o666)
doc = Document(OUT)
clear_body(doc)

# First-page rule and identity block.
line_img = TMP / "reference-package-a" / "word" / "media" / "image1.png"
p = doc.add_paragraph(style="normal")
p.paragraph_format.space_after = Pt(8)
p.add_run().add_picture(str(line_img), width=Inches(6.5))

p = doc.add_paragraph(style="normal")
r = p.add_run("Euclid 巡天研究与布展项目")
set_run_font(r, size=14, bold=True, color=GREEN)
p.paragraph_format.space_after = Pt(0)
add_body(doc, "交付建议稿｜2026 年 8 月", size=10, after=1)
add_body(doc, "依据现有 Q1/Q2 公开数据、科研文献与国际展陈案例", size=10, after=8)

p = doc.add_paragraph(style="Title")
r = p.add_run("Euclid 巡天布展建议")
set_run_font(r, size=36, color=DARK)
p.paragraph_format.keep_with_next = True
p = doc.add_paragraph(style="Subtitle")
r = p.add_run("从真实数据到可参与的“暗宇宙”体验")
set_run_font(r, size=14, bold=True, color=GRAY)
p.paragraph_format.space_after = Pt(12)

add_h1(doc, "OVERVIEW")
add_body(doc, "Euclid 的核心不是展示一张更大的宇宙照片，而是用统一巡天把不可直接看见的暗物质与暗能量转化为可统计、可检验的证据。任务以 VIS 可见光成像和 NISP 近红外成像/光谱观测约 14,000 平方度河外天空，并以宽巡天、深场和统一处理管线构建宇宙三维结构。", first=0.22)
add_body(doc, "本项目已经具备足够的第一阶段布展基础：本地数据源覆盖任务设计、仪器、数据产品、Q1/Q2 发布、核心论文和公众传播素材；已核验 1,666 个内容文件，约 6.82 GiB，包含真实 FITS 图像、目录、PSF、二维光谱、背景、噪声与质量标志。问题不在于“数据不够”，而在于此前三个 Demo 仍停留在屏幕浏览，缺少空间体验、角色代入和集体行为。", first=0.22)
add_callout(doc, "策展判断", "将三个独立网页改造成一条三幕体验线：观众先“完成一次巡天”，再“参与一次发现”，最后“走进统计结果”。网页只作为控制与原型层，不再充当展项本身。")
add_bullet(doc, "第一幕｜扫：", "用身体与多人协作完成四次抖动扫描，理解为什么巡天必须均匀、重复并带质量控制。")
add_bullet(doc, "第二幕｜辨：", "在人类与 AI 的共同筛选中寻找真实 Euclid 强引力透镜，直接接触“看见暗物质”的证据链。")
add_bullet(doc, "第三幕｜推：", "从图像进入目录与红移，把数万个对象组成可穿行、可听见的三维宇宙光锥。")

new_page(doc)
add_h1(doc, "从巡天到科学发现")
add_h2(doc, "Survey geometry（巡天几何）")
add_body(doc, "Euclid 宽巡天覆盖约 14,000 平方度，深巡天约 50–53 平方度。它不是机械扫遍全天：银河平面会带来恒星拥挤和尘埃消光，黄道附近会增加黄道光背景，因此巡天首先是一套“选择哪里、以何种规则反复观测”的实验设计。", first=0.22)
add_bullet(doc, "宽场：", "获得足够大的宇宙体积和统计样本，降低样本方差。")
add_bullet(doc, "深场：", "以更深的重复观测支撑标定、系统误差检验和更暗天体研究。")
add_h2(doc, "VIS + NISP（形状、颜色与距离）")
add_body(doc, "VIS 由 36 块 4k×4k CCD 组成，约 609 MP，用稳定而清晰的可见光成像测量星系形状；NISP 以 Y/J/H 近红外成像和无狭缝光谱提供颜色与红移信息。常规观测通过四次抖动覆盖探测器间隙、坏像素并改善光谱重叠处理。", first=0.22)
add_h2(doc, "Data pipeline（图像不是终点）")
add_callout(doc, "处理主线", "巡天策略 → VIS/NISP 曝光 → 原始帧 → 校准图像、噪声与质量标志 → 多波段拼接与源目录 → 光度/光谱红移、星系形状和选择函数 → 星系聚类与宇宙剪切 → 暗物质分布和宇宙膨胀史。")
add_picture(doc, ROOT / "报告" / "figures" / "data_product_montage.png", 6.25, "本地真实 FITS 快视：拼接图、校准图像、二维光谱、PSF 与拥挤场切图。")
add_h2(doc, "为什么必须巡天？")
add_body(doc, "暗物质和暗能量不是在单张图像中直接显形。弱透镜信号小于单个星系的本征形状差异，星系聚类又需要足够大的宇宙体积；只有统一仪器、统一选择、海量对象和可建模误差共同成立，统计规律才可信。因此展览必须让观众体验“许多次、许多对象、同一规则”，而不是只把高清图放大。", first=0.22)

add_h1(doc, "国际展陈参照")
add_bullet(doc, "AMNH Hayden Planetarium：", "《Encounters in the Milky Way》把 Gaia 的近 20 亿颗恒星巡天数据转化为 24 分钟沉浸式时间旅行；重点不是浏览数据库，而是把真实数据组织成有起点、冲突与发现的叙事。")
add_bullet(doc, "Frost Science vizLab：", "以 40 英尺、9K 曲面屏承载持续更新的数据故事，强调“数据只有经过可视化和叙事才产生意义”。")
add_bullet(doc, "CERN HALO：", "将粒子碰撞数据同时驱动 360° 投影与 384 根实体弦线的声音，使观众置身数据内部，而不是站在屏幕外观看。")
add_bullet(doc, "CERN Seeing the Invisible：", "用球与隐藏结构的物理实验，让观众通过间接证据推断不可见对象；这一逻辑与用引力透镜推断暗物质高度同构。")
add_bullet(doc, "ESA Euclid Space Warps：", "约 30 万幅经 AI 预筛的 Euclid 图像交给公众寻找强引力透镜，形成“AI 初筛—公众识别—专家确认—模型解释”的真实发现链。")
add_bullet(doc, "Exploratorium：", "数据展项应保持一个主要交互，让路过者立即理解、好奇者可以继续深入；可视化应像物理现象一样可操纵。")
add_callout(doc, "提炼出的设计规则", "一件展项只做一个主动作；动作必须改变真实数据或可信模拟；观众应获得明确角色；结果要在 20 秒内显现，同时允许 3–5 分钟深入；空间、声音与多人关系必须承担信息，而不是只做装饰。")
add_link(doc, "AMNH", "https://www.amnh.org/exhibitions/space-show")
add_link(doc, "Frost Science vizLab", "https://www.frostscience.org/exhibition/planetarium/vizlab/")
add_link(doc, "CERN HALO", "https://sciencegateway.cern/past-exhibitions-beyond-cern")
add_link(doc, "CERN Seeing the Invisible", "https://sciencegateway.cern/seeing-the-invisible")
add_link(doc, "ESA Euclid Space Warps", "https://www.esa.int/Science_Exploration/Space_Science/Euclid/Euclid_Space_Warps_help_spot_galaxies_bending_spacetime")

new_page(doc)
add_h1(doc, "布展方案")
add_h2(doc, "1. 巡天控制室｜Sweep the Sky")
add_body(doc, "形式：墙面主投影 + 地面扫描区 + 1 个实体控制环/方向盘；可由 1–4 人共同操作。", bold_prefix="形式：")
add_body(doc, "观众任务不是“找一颗星”，而是在限定时间内让四次抖动覆盖探测器缝隙，同时保持各区域曝光次数尽量一致。移动过快会造成漏扫，重复过多会浪费时间；背景、坏像素和遮罩会随扫描进入画面。", first=0.22)
add_bullet(doc, "20 秒入口：", "地面出现未完成的天区网格，观众站入控制区即可推动下一次曝光。")
add_bullet(doc, "核心反馈：", "完成度、均匀度和可用像素率同步变化；得分依据不是“拍得最多”，而是“选择函数最可控”。")
add_bullet(doc, "收束画面：", "四次曝光合成为完整拼接图，随后自动展开 SCI、RMS、FLG 与 PSF，说明每个像素都带证据边界。")
add_bullet(doc, "数据基础：", "本地 Q1 探测器布局、NIR/VIS 校准帧和 Q2 SCI/BKG/RMS/FLG；巡天足迹与抖动参数来自官方文档。")
add_callout(doc, "为什么比旧 Demo 强", "旧版让观众在网页上比较采样；新版把“均匀、重复、缺口与质量”变成全身动作和多人协作，巡天从概念变成可失败、可修正的任务。")
add_body(doc, "落地层级：低配为单屏 + 手柄；中配为墙地联动投影；高配加入实体控制环、位置追踪和 4–6 人协作。首个 Demo 仍可用 HTML/WebGL 实现逻辑，但交付目标是展场输入与投影映射。", first=0.22)

new_page(doc)
add_h2(doc, "2. 暗物质侦探局｜Human × AI Lens Hunt")
add_body(doc, "形式：一张多人操作台 + 一面“候选墙”；观众与 AI 共同筛选真实 Euclid 强引力透镜。", bold_prefix="形式：")
add_picture(doc, ROOT / "data" / "08_展项与传播素材" / "ESA_Euclid_strong_lenses_2025.jpg", 6.35, "Euclid 捕获的强引力透镜候选。ESA/Euclid/Euclid Consortium/NASA；CC BY-SA 3.0 IGO。")
add_body(doc, "观众在 8–12 秒内判断图像中是否存在弧、重复像或爱因斯坦环，并用手势圈出结构；随后才显示 AI 置信度、其他观众选择与专家结论。多人意见不一致时，系统要求指出“为什么”，从而把看图游戏变成证据讨论。", first=0.22)
add_bullet(doc, "第一层：", "识别弧线、环和重复像，排除旋臂、衍射尖峰与图像伪影。")
add_bullet(doc, "第二层：", "移动“隐藏质量”控制器，模拟光线如何绕过前景星系，直观看到同一背景源形成弧或环。")
add_bullet(doc, "第三层：", "全部参与者的分类汇入候选墙，展示“AI 预筛—公众识别—专家确认—质量建模”的协作链。")
add_bullet(doc, "真实依据：", "ESA 2026 年 Space Warps 使用约 30 万幅 AI 预筛图像；2025 年首批工作已形成 500 个星系—星系强透镜候选。")
add_callout(doc, "科学边界", "强透镜适合做公众可识别的入口，但 Euclid 主宇宙学探针还包括弱透镜与星系聚类。展项必须明确：单个弧线可以提示强透镜，单个普通星系的椭圆外观不能证明弱透镜。")

new_page(doc)
add_h2(doc, "3. 宇宙光锥｜Walk through 10 Billion Years")
add_body(doc, "形式：6–10 米半透明幕/竖向光纤形成的可穿行光锥；低配可改为弧形大屏与定向声场。", bold_prefix="形式：")
add_body(doc, "观众从“今天”向远处行走，经过按红移分层的星系点云。每一颗光点来自目录中的一个对象；颜色对应红移或星系类型，密度变化转化为声音和轻微振动。观众停在某一层时，系统从统计云中抽出一个真实对象，回溯到它的图像、颜色、红移概率和质量标志。", first=0.22)
add_two_pictures(doc, ROOT / "报告" / "figures" / "catalog_sky_map.png", ROOT / "报告" / "figures" / "photoz_distribution.png", "本地 Q1 目录的天球分布与光度红移分布；最终光锥将由对象坐标和红移生成。")
add_bullet(doc, "主动作：", "前后行走；距离就是回望时间，不再用菜单切换“层级”。")
add_bullet(doc, "主反馈：", "近处稀疏点逐步变成大尺度结构；切换“原始选择/质量筛选”后，点云发生可解释变化。")
add_bullet(doc, "数据基础：", "当前可先用 Q1 PHZ 样例约 4 万行的红移与目录字段制作原型；正式展项再接入匹配后的公开目录或官方 Flagship 模拟。")
add_bullet(doc, "声音策略：", "声音编码局部密度与红移层，不把亮度随意配成旋律；为视障观众保留可理解的节奏和方位信息。")
add_callout(doc, "为什么不是普通 3D 星空", "普通飞行展示的是“对象在哪里”；光锥展项展示“位置如何由观测、红移估计、质量筛选和统计共同构成”，让观众看见地图的不确定性与生产过程。")

new_page(doc)
add_h1(doc, "组合方式与取舍")
add_h2(doc, "推荐组合：一条体验线，而非三个展台")
add_bullet(doc, "入口（扫）：", "1–2 分钟，强动作、低门槛；建立“巡天是规则化测量”。")
add_bullet(doc, "核心（辨）：", "2–4 分钟，最具识别度；真实强透镜 + 人机协作，形成记忆点。")
add_bullet(doc, "出口（推）：", "2–5 分钟，沉浸与思考；把单个发现放回十亿星系的统计宇宙。")
add_h2(doc, "预算梯度")
add_bullet(doc, "基础版：", "三套大屏/触摸屏，保留统一视觉和数据链；适合先完成可用 Demo 与内容验证。")
add_bullet(doc, "标准版：", "墙地联动扫描 + 多人透镜桌 + 弧形光锥屏；硬件风险可控，已经明显区别于网页。")
add_bullet(doc, "标志版：", "位置追踪、实体控制环、候选墙、半透明幕/光纤与定向声场，形成可被拍摄传播的空间装置。")
add_h2(doc, "不建议独立成项")
add_bullet(doc, "科学图像四层查看器：", "保留为“巡天控制室”的反馈层，不单独作为展项。")
add_bullet(doc, "从像素到数据库浏览器：", "保留为“宇宙光锥”的对象回溯层，不让观众面对数百字段。")
add_bullet(doc, "普通缩放天图/3D 星空：", "若不呈现选择、误差和推断，只会重复已有数字星空产品。")
add_bullet(doc, "装饰性暗物质网：", "没有数据映射规则的灯光网不能宣称为暗物质分布。")
add_callout(doc, "优先级", "若只能先做一个高识别度展项，优先“暗物质侦探局”；它同时具备真实 Euclid 图像、公众参与、AI 协作、强视觉现象和明确科学问题。")

new_page(doc)
add_h1(doc, "实施与交付")
add_h2(doc, "Demo 阶段")
add_bullet(doc, "D1｜巡天控制室：", "完成四次抖动、缝隙/坏像素、均匀度评分和墙地双画面映射；验证 20 秒上手。")
add_bullet(doc, "D2｜暗物质侦探局：", "制作 30–50 个公开候选的分类包、伪影对照、AI 结果揭示和透镜质量模拟；明确图像授权与署名。")
add_bullet(doc, "D3｜宇宙光锥：", "从 PHZ/MER 字段生成 WebGL 点云，加入质量筛选、对象回溯和数据驱动声场；后续替换为匹配目录或官方模拟。")
add_h2(doc, "科研校验")
add_bullet(doc, "数据分层：", "所有画面标记“真实公开数据 / 本地样例 / 官方模拟 / 教学模拟”，不混用。")
add_bullet(doc, "误差表达：", "噪声、掩膜、PSF、选择函数和红移概率至少在一个交互节点可见。")
add_bullet(doc, "结论边界：", "不把漂亮图像等同于暗物质地图，不把单体椭率等同于弱透镜，不把 Q2 银河核球专项替代主河外巡天。")
add_bullet(doc, "可维护性：", "图片、目录与叙事脚本分离；未来 Q2/DR1 更新时替换数据包，不重做整套程序。")
add_h2(doc, "最终交付物")
add_bullet(doc, "数据源：", "`data/` 内的官方网页、论文、公开媒体、Q1/Q2 代表样例、清单与授权信息。")
add_bullet(doc, "报告：", "本布展建议及完整科研报告；前者用于决策，后者用于证据追溯。")
add_bullet(doc, "展项 Demo：", "三幕各一套可运行原型，并附数据来源、交互脚本、设备清单、科学风险和升级路径。")
add_h2(doc, "主要资料")
add_link(doc, "ESA Euclid", "https://www.esa.int/Science_Exploration/Space_Science/Euclid")
add_link(doc, "Euclid Q1 数据与文档", "https://euclid.esac.esa.int/dr/q1/")
add_link(doc, "ESA 强引力透镜图集", "https://www.esa.int/ESA_Multimedia/Images/2025/03/Strong_gravitational_lenses_captured_by_Euclid")
add_link(doc, "Exploratorium 数据展项方法", "https://annex.exploratorium.edu/new-media-studio/files/DatavisWorkshopSummary.pdf")

# Core properties and field refresh hint.
doc.core_properties.title = "Euclid 巡天布展建议"
doc.core_properties.subject = "Euclid 科研数据驱动展项方案"
doc.core_properties.keywords = "Euclid, 巡天, 暗物质, 数据可视化, 科学展览"
settings = doc.settings._element
if not settings.xpath("./w:updateFields"):
    update = OxmlElement("w:updateFields")
    update.set(qn("w:val"), "true")
    settings.append(update)

doc.save(OUT)
print(OUT)
print(sha256(OUT))
