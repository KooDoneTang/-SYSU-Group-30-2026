"""基于纯净中山大学空白母版生成 CN114169286B 7 页汇报 PPT 与独立 Markdown 演讲稿。"""

from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from PIL import Image

ROOT          = Path(__file__).resolve().parent.parent
TEMPLATE_PPTX = ROOT / "assets" / "sysu_template.pptx"
FIG_DIR       = ROOT / "附图提取"
OUT_PPTX      = ROOT / "CN114169286B_晶圆缺陷溯源_Group30.pptx"
OUT_MD        = ROOT / "CN114169286B_演讲稿_Group30_张彬.md"

# 中山大学翡翠绿配色体系
C_SYSU_DARK   = RGBColor(0x01, 0x47, 0x23)
C_SYSU_MID    = RGBColor(0x0E, 0x6B, 0x3D)
C_SYSU_LEAF   = RGBColor(0x5E, 0x9C, 0x2C)
C_MINT_BG     = RGBColor(0xEE, 0xF6, 0xF1)
C_MINT_DEEP   = RGBColor(0xE0, 0xF0, 0xE7)
C_AMBER_BG    = RGBColor(0xFD, 0xF6, 0xE9)
C_AMBER_ACC   = RGBColor(0xB8, 0x6B, 0x0C)
C_BLUE_BG     = RGBColor(0xED, 0xF4, 0xFB)
C_BLUE_ACC    = RGBColor(0x1B, 0x58, 0x91)
C_RED_ACC     = RGBColor(0xB5, 0x2E, 0x26)
C_RED_BG      = RGBColor(0xFC, 0xEE, 0xED)
C_WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
C_TEXT_DARK   = RGBColor(0x1D, 0x24, 0x20)
C_TEXT_BODY   = RGBColor(0x30, 0x38, 0x34)
C_MUTED       = RGBColor(0x5E, 0x69, 0x63)
C_BORDER      = RGBColor(0xD2, 0xDF, 0xD7)
C_DIVIDER     = RGBColor(0xE3, 0xEC, 0xE6)
C_GOLD_LIGHT  = RGBColor(0xE6, 0xF5, 0xEC)

FONT_CN = "微软雅黑"

NAV_TABS = ["专利与痛点", "整体流程", "关联与抗噪", "双路溯源", "权要与评价"]

# 演讲稿正文（总计约 1428 字符 / 约 1245 口语音节，正常汇报语速约 4:20–4:45，严格稳控在 5 分钟以内；不含 Q&A）
SCRIPTS = [
    # Slide 1 (~130 chars, ~0:22)
    (
        "各位老师、同学好，我是 Group 30 的张彬，组员有曾庆鸿、曾政豪、曾婷和我。\n"
        "今天解析长鑫存储的中国授权发明专利——《晶圆缺陷的溯源方法、装置、电子设备及计算机可读介质》，"
        "公告号 CN114169286B，今年 2 月刚刚授权。\n"
        "下面从产线痛点、核心算法及专利规范三方面汇报。"
    ),
    # Slide 2 (~232 chars, ~0:45)
    (
        "先看专利名片：2020 年 9 月申请，历时五年多实审于今年 2 月获权，同步布局 PCT 与美国同族；"
        "IPC 横跨 EDA 物理验证与晶圆测试。\n"
        "它瞄准 DRAM 良率痛点：微悬浮粒子或清洗不净产生表面缺陷，破坏字线、位线交叉的存储单元，"
        "诱发失效位元 Fail Bit；坏点超出备用电路修补上限，芯片直接报废。\n"
        "难在缺陷未必都致坏，整片晶圆粗统计又会淹没局部规律。看图 2、图 3，本专利把粒度细化至芯片、"
        "存储库 Bank 再到半存储库 Half-Bank，兼顾统计样本量与空间定位精度。"
    ),
    # Slide 3 (~259 chars, ~0:48)
    (
        "看图 1 六步主流程，构成“采集、聚合、归一化、溯源”闭环。\n"
        "S102 采光学检测缺陷数据，含坐标、面积、结构层 Layer 及新增标记 ADDR——"
        "专用于区分缺陷是当层新增还是上层遗留；S104 经 CP 探针接触晶粒焊盘，测出全部 Fail Bit 坐标。\n"
        "随后 S106、S108 逐个遍历 Half-Bank，累计块内缺陷总面积 DA 与坏点数 FBc，按图 5 流程打包成数据点入库。\n"
        "关键在 S110 的 DAR 面积归一化：不同晶圆缺陷影响区域 DAR 范围各异，直接比原值尺度失真；"
        "同除以 DAR 面积折算为 DA% 和 FBc%，让跨晶圆分析站在同一标尺。"
    ),
    # Slide 4 (~239 chars, ~0:46)
    (
        "图 4 直观呈现核心关联与抗噪机制。看右侧晶圆，外圈芯片 211 密密麻麻爆满坏点——"
        "晶圆边缘受工艺均匀性影响天然易损，并非表面缺陷直接导致，不剔除会把回归线严重拉偏。\n"
        "专利采用双重过滤：一是左图画水平虚线 41，设阈值 τ 小于二分之一 FBC%，"
        "把上方异常块 211 一刀滤除；二是按由内到外 A 至 E 同心分区，屏蔽最外圈 D、E 区边缘噪点。\n"
        "最终仅取虚线下方且 DA%、FBc% 均大于零的正常块 212 拟合回归线 42："
        "缺陷面积越大坏点越稳步上升；关联系数超 0.5，即定量实锤因果。"
    ),
    # Slide 5 (~247 chars, ~0:47)
    (
        "实锤因果后如何抓真凶？系统反查缺陷所处结构层 Layer 及对应制程步骤，双路排障。\n"
        "路径一查环境数据，对应从权 5：调取该工序机台与洁净室日志，核查空气微悬浮粒子是否超标，"
        "锁定颗粒沉降引发的突发良率滑坡。\n"
        "路径二查清洗工序，对应从权 6，构思巧妙：定义“缺陷清除率 DCR”，即未致坏点的缺陷占缺陷总数之比。"
        "清洗正常时粒子多被洗除、DCR 稳定；清洗失效则 DCR 显著偏离。"
        "系统用 3σ 经验法则评估——1σ 内正常，落入 2σ、3σ 判异常，精准锁定失效清洗步骤。\n"
        "最终由图 6 六大模块构成自动化闭环，替代人工经验排查。"
    ),
    # Slide 6 (~282 chars, ~0:51)
    (
        "最后从专利规范看权利要求布局与评价。\n"
        "亮点在 A 到 B 实审演变：公开文本 10 权，原独权 1 仅写面积与坏点关联，范围过宽易缺创造性；"
        "实审中将原从权 2 的“DAR 面积归一化”并入方法独权 1 与装置独权 7，终以 9 权授权——"
        "这是“先布梯队从权、精准收窄保授权”的典型范本。\n"
        "9 权递进：独权 1 守核心，权 2 至 6 叠加抗噪与双路溯源，权 7 至 9 覆盖装置、设备与介质。\n"
        "方案轻量易落地，但 0.5 与 3σ 阈值需依工艺标定；另原件可见 [0056] 误标图号、漏印 0 "
        "及图 5 拼写 data_piont 等笔误，提醒写专利须严把校对关。"
    ),
    # Slide 7 (~51 chars, ~0:09)
    (
        "以上就是 Group 30 对 CN114169286B 的技术与规范汇报，感谢各位老师和同学聆听，敬请指正！"
    ),
]


def set_font(run, size_pt, bold=False, color=C_TEXT_DARK, name=FONT_CN):
    run.font.name = name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", "zh-CN")
    rPr.set("altLang", "en-US")
    ea = rPr.find(qn("a:ea"))
    if ea is not None:
        ea.set("typeface", name)
    else:
        ea = parse_xml(
            f'<a:ea xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="{name}"/>'
        )
        latin = rPr.find(qn("a:latin"))
        if latin is not None:
            latin.addnext(ea)
        else:
            rPr.append(ea)


def set_para_kinsoku(p):
    """开启东亚避头尾禁则，避免行首出现孤立标点。"""
    pPr = p._p.get_or_add_pPr()
    pPr.set("eaLnBrk", "1")
    pPr.set("hangingPunct", "1")


def add_soft_shadow(shape, blur=50800, dist=19050, alpha=13000):
    spPr = shape._element.spPr
    old = spPr.find(qn("a:effectLst"))
    if old is not None:
        spPr.remove(old)
    eff = parse_xml(
        f'<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'  <a:outerShdw blurRad="{blur}" dist="{dist}" dir="5400000" algn="ctr" rotWithShape="0">'
        f'    <a:srgbClr val="0B2B1A"><a:alpha val="{alpha}"/></a:srgbClr>'
        f'  </a:outerShdw>'
        f'</a:effectLst>'
    )
    spPr.append(eff)


def add_translucent_rect(slide, x, y, w, h, rgb_hex="012A14", alpha_val=38000, rounded=False, radius=0.12):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        sh.adjustments[0] = radius
    sh.line.fill.background()
    spPr = sh._element.spPr
    for tag in ("a:solidFill", "a:noFill", "a:gradFill"):
        old = spPr.find(qn(tag))
        if old is not None:
            spPr.remove(old)
    fill_xml = parse_xml(
        f'<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'  <a:srgbClr val="{rgb_hex}"><a:alpha val="{alpha_val}"/></a:srgbClr>'
        f'</a:solidFill>'
    )
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        ln.addprevious(fill_xml)
    else:
        spPr.append(fill_xml)
    return sh


def remove_shape(shape):
    sp = shape._element
    sp.getparent().remove(sp)


def add_rect(slide, x, y, w, h, fill=C_WHITE, line_color=None, line_pt=1.0,
             rounded=False, radius=0.03, shadow=False):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        sh.adjustments[0] = radius
    if fill is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    else:
        sh.fill.background()
    if line_color is not None:
        sh.line.color.rgb = line_color
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    if shadow:
        add_soft_shadow(sh)
    return sh


def add_card(slide, x, y, w, h, fill=C_WHITE, accent=None, accent_pos="top",
             line_color=C_BORDER, line_pt=0.9, shadow=True):
    """绘制带细边框、柔和阴影与协调色条的现代卡片（避免直角叠圆角错位）。"""
    card = add_rect(slide, x, y, w, h, fill=fill, line_color=line_color, line_pt=line_pt,
                    rounded=False, shadow=shadow)
    if accent is not None:
        if accent_pos == "top":
            add_rect(slide, x, y, w, 0.065, fill=accent)
        elif accent_pos == "left":
            add_rect(slide, x, y, 0.085, h, fill=accent)
    return card


def add_pill(slide, x, y, w, h, text, size, fill, text_color=C_WHITE, bold=True,
             line_color=None, line_pt=0.8, radius=0.45):
    sh = add_rect(slide, x, y, w, h, fill=fill, line_color=line_color, line_pt=line_pt,
                  rounded=True, radius=radius)
    tf = sh.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.01)
    tf.margin_bottom = Inches(0.01)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    set_font(r, size, bold=bold, color=text_color)
    return sh


def add_arrow(slide, x, y, w, h, fill=C_SYSU_MID, direction="right"):
    stype = MSO_SHAPE.RIGHT_ARROW if direction == "right" else MSO_SHAPE.DOWN_ARROW
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.fill.background()
    return sh


def add_textbox(slide, x, y, w, h, text, size, bold=False, color=C_TEXT_DARK,
                align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, margin=0.02, line_sp=1.18):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin)
    tf.margin_bottom = Inches(margin)
    lines = text.split("\n")
    for idx, ln in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_sp
        set_para_kinsoku(p)
        r = p.add_run()
        r.text = ln
        set_font(r, size, bold=bold, color=color)
    return tb


def add_rich_bullets(slide, x, y, w, h, items, font_size=13.2, line_sp=1.26, space_after=7,
                     valign=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for i, segs in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = line_sp
        p.space_after = Pt(space_after if i < len(items) - 1 else 0)
        set_para_kinsoku(p)
        for seg_txt, is_bold, col in segs:
            r = p.add_run()
            r.text = seg_txt
            set_font(r, font_size, bold=is_bold, color=col)
    return tb


def add_pic_fit(slide, img_path: Path, box_x, box_y, box_w, box_h):
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / ih
    box_ratio = box_w / box_h
    if ratio > box_ratio:
        w = box_w
        h = box_w / ratio
    else:
        h = box_h
        w = box_h * ratio
    x = box_x + (box_w - w) / 2.0
    y = box_y + (box_h - h) / 2.0
    return slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))


def set_notes(slide, text: str):
    slide.notes_slide.notes_text_frame.text = text


def clean_content_slide(slide, tab_idx: int, sec_num_str: str, title_text: str, page_label: str):
    to_remove = []
    nav_boxes = []
    for sh in slide.shapes:
        if sh.top.inches >= 0.90:
            to_remove.append(sh)
        elif sh.has_text_frame and sh.text_frame.text.strip() in (
            "栏目一", "栏目二", "栏目三", "栏目四", "栏目五",
            "背景与痛点", "总体框架", "核心机制", "实验结果", "总结与启示",
            *NAV_TABS,
        ):
            nav_boxes.append(sh)
    for sh in to_remove:
        remove_shape(sh)

    nav_boxes.sort(key=lambda s: s.left.inches)
    for k, nb in enumerate(nav_boxes):
        if k < len(NAV_TABS):
            p = nb.text_frame.paragraphs[0]
            orig_color = None
            orig_size = 14.0
            orig_bold = (k == tab_idx)
            if p.runs:
                if p.runs[0].font.color and p.runs[0].font.color.type == 1:
                    orig_color = p.runs[0].font.color.rgb
                if p.runs[0].font.size:
                    orig_size = max(p.runs[0].font.size.pt, 14.0)
            p.clear()
            r = p.add_run()
            r.text = NAV_TABS[k]
            set_font(r, orig_size, bold=orig_bold, color=orig_color or C_WHITE)

    # 章节标题栏（字号放大至 21.5pt + 胶囊标签）
    add_rect(slide, 0.52, 1.03, 0.10, 0.36, fill=C_SYSU_DARK)
    add_textbox(slide, 0.70, 0.96, 9.25, 0.50, f"{sec_num_str}  {title_text}",
                size=21.5, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.LEFT)
    add_pill(slide, 10.12, 1.03, 2.69, 0.35, "CN114169286B · 长鑫存储",
             size=11.5, fill=C_MINT_DEEP, text_color=C_SYSU_DARK, bold=True, line_color=C_BORDER)
    add_rect(slide, 0.52, 1.50, 12.29, 0.016, fill=C_BORDER)

    # 页脚
    add_textbox(slide, 0.52, 7.11, 9.60, 0.28,
                "中山大学集成电路学院  |  Group 30（主讲：张彬 · 组员：曾庆鸿、曾政豪、曾婷、张彬）",
                size=10.5, bold=False, color=C_MUTED, align=PP_ALIGN.LEFT, margin=0.01)
    add_pill(slide, 11.75, 7.11, 1.06, 0.27, page_label,
             size=10.5, fill=C_MINT_DEEP, text_color=C_SYSU_DARK, bold=True)


def build() -> None:
    if not TEMPLATE_PPTX.exists():
        raise FileNotFoundError(f"未找到空白母版：{TEMPLATE_PPTX}")

    prs = Presentation(str(TEMPLATE_PPTX))
    prs.core_properties.author = "Group 30 (张彬)"
    prs.core_properties.last_modified_by = "Group 30"
    prs.core_properties.title = "晶圆缺陷的溯源方法、装置、电子设备及计算机可读介质（CN114169286B）"

    # =========================================================================
    # SLIDE 1: 封面（强化对比度与层次，字号升级）
    # =========================================================================
    s1 = prs.slides[0]
    for sh in list(s1.shapes)[5:]:
        remove_shape(sh)
    s1.shapes[2].left = Inches(2.25)
    s1.shapes[2].top  = Inches(6.08)
    s1.shapes[3].left = Inches(5.35)
    s1.shapes[3].top  = Inches(6.08)

    # 在牌坊绿色横幅上叠加轻薄深绿半透明衬底，确保白字高对比且保留校门建筑纹理
    add_translucent_rect(s1, 0.00, 2.38, 13.34, 3.15, rgb_hex="012A14", alpha_val=36000)
    add_textbox(s1, 0.70, 2.52, 11.93, 1.48,
                "晶圆缺陷的溯源方法、装置、\n电子设备及计算机可读介质",
                size=38, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, line_sp=1.18)
    add_translucent_rect(s1, 1.98, 4.10, 9.38, 0.48, rgb_hex="011E0E", alpha_val=48000, rounded=True, radius=0.45)
    add_textbox(s1, 2.08, 4.11, 9.18, 0.46,
                "中国授权发明专利 CN114169286B  ·  长鑫存储技术有限公司（2026.02 授权）",
                size=16.5, bold=True, color=C_GOLD_LIGHT, align=PP_ALIGN.CENTER)
    add_textbox(s1, 2.50, 4.76, 8.33, 0.44,
                "中山大学集成电路学院  |  Group 30",
                size=18.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_textbox(s1, 2.88, 6.11, 2.40, 0.46,
                "主讲人：张彬",
                size=17.0, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.LEFT)
    add_textbox(s1, 5.98, 6.11, 5.65, 0.46,
                "组员：曾庆鸿   曾政豪   曾婷   张彬",
                size=17.0, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.LEFT)
    set_notes(s1, SCRIPTS[0])

    # =========================================================================
    # SLIDE 2: 01 专利概览与背景痛点
    # =========================================================================
    s2 = prs.slides[1]
    clean_content_slide(s2, 0, "01", "专利概览与背景痛点：DRAM 良率如何精准找“真凶”？", "01 / 05")

    # 左上：专利著录名片
    add_card(s2, 0.52, 1.62, 6.38, 2.48, fill=C_WHITE, accent=C_SYSU_DARK, accent_pos="top")
    add_textbox(s2, 0.72, 1.75, 3.60, 0.36, "专利核心著录名片",
                size=15.0, bold=True, color=C_SYSU_DARK)
    add_pill(s2, 4.56, 1.77, 2.14, 0.32, "已授权有效 · Active",
             size=11.5, fill=C_SYSU_MID, text_color=C_WHITE, bold=True)
    add_rect(s2, 0.72, 2.18, 5.98, 0.012, fill=C_DIVIDER)

    meta_rows = [
        [("公告 / 申请：", True, C_SYSU_DARK), ("CN114169286B（2020.09 → ", False, C_TEXT_BODY), ("2026.02 授权", True, C_SYSU_MID), ("）", False, C_TEXT_BODY)],
        [("权属 / 发明：", True, C_SYSU_DARK), ("长鑫存储技术有限公司  ·  陈予郎", False, C_TEXT_BODY)],
        [("IPC 分类号：", True, C_SYSU_DARK), ("G06F 30/398（物理验证）· H01L 21/66（晶圆测试）", False, C_TEXT_BODY)],
        [("海外同族：", True, C_SYSU_DARK), ("PCT/CN2021/103716  ·  US17/475,628", False, C_TEXT_BODY)],
    ]
    add_rich_bullets(s2, 0.72, 2.28, 5.98, 1.70, meta_rows, font_size=13.2, line_sp=1.28, space_after=8, valign=MSO_ANCHOR.MIDDLE)

    # 左下：痛点因果链 + 切入点
    add_card(s2, 0.52, 4.24, 6.38, 2.76, fill=C_MINT_BG, accent=C_SYSU_LEAF, accent_pos="top")
    add_textbox(s2, 0.72, 4.37, 5.98, 0.36, "DRAM 良率失效链与本专利切入点",
                size=15.0, bold=True, color=C_SYSU_DARK)

    # 4 步视觉因果链条（微粒/清洗异常 → 表面缺陷 → Fail Bit → 超修补报废）
    cy = 4.81
    add_pill(s2, 0.72, cy, 1.44, 0.44, "微粒/清洗异常", size=11.5, fill=C_WHITE, text_color=C_TEXT_DARK, bold=True, line_color=C_BORDER, radius=0.25)
    add_arrow(s2, 2.20, cy + 0.12, 0.16, 0.20, fill=C_SYSU_LEAF, direction="right")
    add_pill(s2, 2.40, cy, 1.18, 0.44, "表面缺陷", size=12.0, fill=C_WHITE, text_color=C_TEXT_DARK, bold=True, line_color=C_BORDER, radius=0.25)
    add_arrow(s2, 3.62, cy + 0.12, 0.16, 0.20, fill=C_SYSU_LEAF, direction="right")
    add_pill(s2, 3.82, cy, 1.16, 0.44, "Fail Bit", size=12.0, fill=C_AMBER_BG, text_color=C_AMBER_ACC, bold=True, line_color=C_AMBER_ACC, radius=0.25)
    add_arrow(s2, 5.02, cy + 0.12, 0.16, 0.20, fill=C_RED_ACC, direction="right")
    add_pill(s2, 5.22, cy, 1.48, 0.44, "超修补报废", size=12.0, fill=C_RED_BG, text_color=C_RED_ACC, bold=True, line_color=C_RED_ACC, radius=0.25)

    pain_items = [
        [("• 因果难定量：", True, C_TEXT_DARK), ("并非每个缺陷都致坏，整片晶圆粗统计易淹没局部规律，难锁定真凶。", False, C_TEXT_BODY)],
        [("• 粒度精细化：", True, C_SYSU_DARK), ("切分至 DRAM ", False, C_TEXT_BODY), ("半存储库（Half-Bank）", True, C_SYSU_DARK), ("，兼顾统计样本量与空间定位精度。", False, C_TEXT_BODY)],
    ]
    add_rich_bullets(s2, 0.72, 5.38, 5.98, 1.50, pain_items, font_size=13.2, line_sp=1.30, space_after=8, valign=MSO_ANCHOR.MIDDLE)

    # 右侧：图 2 → 图 3
    add_card(s2, 7.10, 1.62, 5.71, 5.38, fill=C_WHITE, accent=C_SYSU_MID, accent_pos="top")
    add_textbox(s2, 7.30, 1.75, 5.32, 0.36, "分析粒度：晶圆（图 2）→ 芯片与存储块（图 3）",
                size=14.8, bold=True, color=C_SYSU_DARK)
    add_rect(s2, 7.30, 2.18, 5.32, 0.012, fill=C_DIVIDER)

    add_pic_fit(s2, FIG_DIR / "图2_晶圆示意图.png", 7.22, 2.26, 2.86, 3.44)
    add_arrow(s2, 10.12, 3.84, 0.32, 0.28, fill=C_SYSU_LEAF, direction="right")
    add_pic_fit(s2, FIG_DIR / "图3_芯片Bank与存储块示意图.png", 10.48, 2.26, 2.20, 3.44)

    add_rect(s2, 7.26, 5.84, 5.40, 0.96, fill=C_MINT_BG, line_color=C_BORDER, line_pt=0.8, rounded=True, radius=0.06)
    add_rich_bullets(s2, 7.38, 5.90, 5.18, 0.84, [
        [("四级层级：", True, C_SYSU_DARK), ("Wafer(20) → Chip(21) → Bank(30) → ", False, C_TEXT_BODY), ("Half-Bank(31)", True, C_SYSU_MID)],
        [("直觉观察：", True, C_AMBER_ACC), ("图 2 外圈黑点极密（边缘易损），需后续抗噪滤除。", False, C_TEXT_BODY)],
    ], font_size=11.8, line_sp=1.28, space_after=6, valign=MSO_ANCHOR.MIDDLE)
    set_notes(s2, SCRIPTS[1])

    # =========================================================================
    # SLIDE 3: 02 整体技术方案
    # =========================================================================
    s3 = prs.slides[2]
    clean_content_slide(s3, 1, "02", "整体技术方案：四阶段闭环与 DAR 面积归一化巧思", "02 / 05")

    # 左侧：图 1（贴合竖长比例，释放右侧宽度）
    add_card(s3, 0.52, 1.62, 3.74, 5.38, fill=C_WHITE, accent=C_SYSU_DARK, accent_pos="top")
    add_textbox(s3, 0.68, 1.75, 3.42, 0.36, "主流程图（图 1 · S102–S112）",
                size=14.2, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.CENTER)
    add_rect(s3, 0.68, 2.18, 3.42, 0.012, fill=C_DIVIDER)
    add_pic_fit(s3, FIG_DIR / "图1_溯源方法流程图.png", 0.66, 2.26, 3.46, 4.62)

    # 右侧上：阶段一
    add_card(s3, 4.46, 1.62, 8.35, 1.56, fill=C_WHITE, accent=C_SYSU_DARK, accent_pos="left")
    add_pill(s3, 4.70, 1.76, 0.46, 0.34, "01", size=12.5, fill=C_SYSU_DARK, text_color=C_WHITE, bold=True, radius=0.30)
    add_textbox(s3, 5.26, 1.74, 7.35, 0.38, "双源数据采集与对齐（S102 – S104）",
                size=15.0, bold=True, color=C_SYSU_DARK)
    add_rich_bullets(s3, 4.70, 2.20, 7.92, 0.88, [
        [("• 光学检测（AOI）：", True, C_TEXT_DARK), ("晶圆/芯片坐标、面积、结构层 ", False, C_TEXT_BODY), ("Layer", True, C_SYSU_MID), (" 及新增标记 ", False, C_TEXT_BODY), ("ADDR", True, C_SYSU_MID), ("（判当层新增）。", False, C_TEXT_BODY)],
        [("• 晶圆针测（CP）：", True, C_TEXT_DARK), ("微细探针接触晶粒焊盘测电性，记录全部 ", False, C_TEXT_BODY), ("Fail Bit", True, C_SYSU_DARK), (" 精确坐标。", False, C_TEXT_BODY)],
    ], font_size=13.3, line_sp=1.28, space_after=6, valign=MSO_ANCHOR.MIDDLE)

    # 右侧中：阶段二
    add_card(s3, 4.46, 3.30, 8.35, 1.46, fill=C_WHITE, accent=C_SYSU_MID, accent_pos="left")
    add_pill(s3, 4.70, 3.44, 0.46, 0.34, "02", size=12.5, fill=C_SYSU_MID, text_color=C_WHITE, bold=True, radius=0.30)
    add_textbox(s3, 5.26, 3.42, 7.35, 0.38, "存储块级定量聚合（S106 – S108 · 对应图 5 流水线）",
                size=15.0, bold=True, color=C_SYSU_MID)
    add_rich_bullets(s3, 4.70, 3.88, 7.92, 0.80, [
        [("• 逐块汇总：", True, C_TEXT_DARK), ("遍历每个 ", False, C_TEXT_BODY), ("Half-Bank", True, C_SYSU_DARK), ("，统计块内缺陷总面积 ", False, C_TEXT_BODY), ("DA", True, C_SYSU_DARK), (" 与失效位元数 ", False, C_TEXT_BODY), ("FBc", True, C_SYSU_DARK), ("。", False, C_TEXT_BODY)],
        [("• 数据入库：", True, C_TEXT_DARK), ("每块打包为独立 (DA, FBc, 位置) 数据点入库，遍历完毕触发关联分析。", False, C_TEXT_BODY)],
    ], font_size=13.3, line_sp=1.28, space_after=6, valign=MSO_ANCHOR.MIDDLE)

    # 右侧下：阶段三（核心创新高亮）
    add_card(s3, 4.46, 4.88, 8.35, 2.12, fill=C_MINT_BG, accent=C_SYSU_LEAF, accent_pos="top",
             line_color=C_SYSU_MID, line_pt=1.2)
    add_pill(s3, 4.70, 5.04, 0.46, 0.34, "03", size=12.5, fill=C_SYSU_LEAF, text_color=C_WHITE, bold=True, radius=0.30)
    add_textbox(s3, 5.26, 5.02, 7.40, 0.38, "核心创新：DAR 面积归一化（S110 · 授权独权 1 关键特征）",
                size=14.8, bold=True, color=C_SYSU_DARK)

    # 两个醒目公式卡片
    add_rect(s3, 4.70, 5.48, 3.84, 0.84, fill=C_WHITE, line_color=C_SYSU_MID, line_pt=0.9, rounded=True, radius=0.06)
    add_textbox(s3, 4.80, 5.51, 3.64, 0.32, "缺陷面积指标（DA%）", size=12.5, bold=True, color=C_MUTED, align=PP_ALIGN.CENTER)
    add_textbox(s3, 4.80, 5.83, 3.64, 0.42, "DA%  =  DA  ÷  DAR 面积", size=15.5, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.CENTER)

    add_rect(s3, 8.76, 5.48, 3.84, 0.84, fill=C_WHITE, line_color=C_SYSU_MID, line_pt=0.9, rounded=True, radius=0.06)
    add_textbox(s3, 8.86, 5.51, 3.64, 0.32, "失效位元指标（FBc%）", size=12.5, bold=True, color=C_MUTED, align=PP_ALIGN.CENTER)
    add_textbox(s3, 8.86, 5.83, 3.64, 0.42, "FBc%  =  FBc  ÷  DAR 面积", size=15.5, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.CENTER)

    add_rich_bullets(s3, 4.70, 6.40, 7.92, 0.52, [
        [("为何除以 DAR（缺陷影响区域）？", True, C_SYSU_DARK), ("消除不同晶圆缺陷范围差异，统一跨晶圆关联分析标尺。", False, C_TEXT_BODY)],
    ], font_size=13.0, line_sp=1.20, space_after=0, valign=MSO_ANCHOR.MIDDLE)
    set_notes(s3, SCRIPTS[2])

    # =========================================================================
    # SLIDE 4: 03 核心关联与抗噪
    # =========================================================================
    s4 = prs.slides[3]
    clean_content_slide(s4, 2, "03", "核心关联与抗噪：剔除边缘“爆坏点”干扰，精准拟合因果", "03 / 05")

    # 顶部大图展示区
    add_card(s4, 0.52, 1.62, 12.29, 3.30, fill=C_WHITE, accent=C_SYSU_DARK, accent_pos="top")
    add_textbox(s4, 0.72, 1.74, 11.88, 0.36,
                "关联分析与阈值过滤机制示意图（图 4 · 已摆正）：右→中→左演示异常剔除与有效块回归",
                size=14.2, bold=True, color=C_SYSU_DARK)
    add_rect(s4, 0.72, 2.15, 11.88, 0.012, fill=C_DIVIDER)
    add_pic_fit(s4, FIG_DIR / "图4_关联分析与阈值过滤示意图_已摆正.png", 0.78, 2.22, 11.77, 2.62)

    # 底部三张等宽卡片
    card_w, card_y, card_h = 3.95, 5.06, 1.94
    xs = [0.52, 4.69, 8.86]

    # 卡 1
    add_card(s4, xs[0], card_y, card_w, card_h, fill=C_RED_BG, accent=C_RED_ACC, accent_pos="top")
    add_textbox(s4, xs[0] + 0.18, card_y + 0.14, card_w - 0.36, 0.38, "① 滤除边缘异常块（211）",
                size=14.5, bold=True, color=C_RED_ACC)
    add_rich_bullets(s4, xs[0] + 0.18, card_y + 0.56, card_w - 0.36, 1.28, [
        [("• 边缘易损：", True, C_TEXT_DARK), ("外圈（D、E 区）易爆满坏点，如图中芯片 211。", False, C_TEXT_BODY)],
        [("• 防止拉偏：", True, C_TEXT_DARK), ("非缺陷直接致坏", True, C_RED_ACC), ("，直接回归会严重扭曲关联系数。", False, C_TEXT_BODY)],
    ], font_size=13.0, line_sp=1.28, space_after=7, valign=MSO_ANCHOR.MIDDLE)

    # 卡 2
    add_card(s4, xs[1], card_y, card_w, card_h, fill=C_AMBER_BG, accent=C_AMBER_ACC, accent_pos="top")
    add_textbox(s4, xs[1] + 0.18, card_y + 0.14, card_w - 0.36, 0.38, "② 双重抗噪过滤（虚线 41）",
                size=14.5, bold=True, color=C_AMBER_ACC)
    add_rich_bullets(s4, xs[1] + 0.18, card_y + 0.56, card_w - 0.36, 1.28, [
        [("• 指标阈值：", True, C_TEXT_DARK), ("设 ", False, C_TEXT_BODY), ("τ < ½ FBC%", True, C_AMBER_ACC), ("，一刀滤除虚线上方异常块。", False, C_TEXT_BODY)],
        [("• 分区屏蔽：", True, C_TEXT_DARK), ("按同心区 A–E 划分，直接忽略外圈 ", False, C_TEXT_BODY), ("D、E 区", True, C_TEXT_DARK), ("噪点。", False, C_TEXT_BODY)],
    ], font_size=13.0, line_sp=1.28, space_after=7, valign=MSO_ANCHOR.MIDDLE)

    # 卡 3
    add_card(s4, xs[2], card_y, card_w, card_h, fill=C_MINT_BG, accent=C_SYSU_DARK, accent_pos="top")
    add_textbox(s4, xs[2] + 0.18, card_y + 0.14, card_w - 0.36, 0.38, "③ 回归实锤因果（曲线 42）",
                size=14.5, bold=True, color=C_SYSU_DARK)
    add_rich_bullets(s4, xs[2] + 0.18, card_y + 0.56, card_w - 0.36, 1.28, [
        [("• 有效集合：", True, C_TEXT_DARK), ("仅取虚线下且 DA%>0、FBc%>0 的正常块 212。", False, C_TEXT_BODY)],
        [("• 异常判据：", True, C_TEXT_DARK), ("拟合曲线 42，", False, C_TEXT_BODY), ("关联系数 > 0.5", True, C_SYSU_DARK), (" 即实锤缺陷主因。", False, C_TEXT_BODY)],
    ], font_size=13.0, line_sp=1.28, space_after=7, valign=MSO_ANCHOR.MIDDLE)
    set_notes(s4, SCRIPTS[3])

    # =========================================================================
    # SLIDE 5: 04 双路根因溯源
    # =========================================================================
    s5 = prs.slides[4]
    clean_content_slide(s5, 3, "04", "双路根因溯源：锁定异常结构层，精准排查环境与清洗", "04 / 05")

    # 顶部四步因果链路
    chain_boxes = [
        (0.52, 2.78, C_SYSU_DARK, "关联系数 > 0.5", "实锤缺陷致坏因果"),
        (3.69, 2.78, C_SYSU_MID,  "反查结构层 Layer", "定位缺陷所属层级"),
        (6.86, 2.78, C_SYSU_MID,  "映射制程（权 4）", "追溯经历工艺机台"),
        (10.03, 2.78, C_SYSU_LEAF, "双路精准排障", "环境污染 vs 清洗失效"),
    ]
    for idx_b, (bx, bw, bfill, btitle, bsub) in enumerate(chain_boxes):
        add_rect(s5, bx, 1.66, bw, 0.96, fill=bfill, rounded=True, radius=0.08, shadow=True)
        add_textbox(s5, bx + 0.08, 1.73, bw - 0.16, 0.42, btitle, size=15.0, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        add_textbox(s5, bx + 0.08, 2.15, bw - 0.16, 0.38, bsub, size=12.0, bold=False, color=C_GOLD_LIGHT, align=PP_ALIGN.CENTER)
        if idx_b < 3:
            nxt_x = chain_boxes[idx_b + 1][0]
            add_arrow(s5, bx + bw + 0.07, 2.01, nxt_x - (bx + bw) - 0.14, 0.26, fill=C_SYSU_DARK, direction="right")

    # 中左：路径 A（制程环境排查）
    add_card(s5, 0.52, 2.82, 6.00, 3.12, fill=C_WHITE, accent=C_BLUE_ACC, accent_pos="top")
    add_pill(s5, 0.74, 2.98, 0.88, 0.34, "路径 A", size=12.0, fill=C_BLUE_ACC, text_color=C_WHITE, bold=True)
    add_textbox(s5, 1.72, 2.96, 4.58, 0.38, "制程环境数据排查（从权 5）",
                size=15.0, bold=True, color=C_BLUE_ACC)
    add_rect(s5, 0.74, 3.40, 5.56, 0.012, fill=C_DIVIDER)

    add_rich_bullets(s5, 0.74, 3.52, 5.56, 1.48, [
        [("1. 调取日志：", True, C_BLUE_ACC), ("追溯异常结构层对应机台与洁净室记录。", False, C_TEXT_BODY)],
        [("2. 粒子核查：", True, C_BLUE_ACC), ("核查", False, C_TEXT_BODY), ("空气微悬浮粒子", True, C_TEXT_DARK), ("浓度是否超安全阈值。", False, C_TEXT_BODY)],
        [("3. 快速维护：", True, C_BLUE_ACC), ("超标即锁定环境污染，及时触发机台维护。", False, C_TEXT_BODY)],
    ], font_size=13.3, line_sp=1.30, space_after=12, valign=MSO_ANCHOR.MIDDLE)

    add_rect(s5, 0.74, 5.14, 5.56, 0.60, fill=C_BLUE_BG, line_color=C_BORDER, line_pt=0.8, rounded=True, radius=0.08)
    add_textbox(s5, 0.86, 5.16, 5.32, 0.56, "适用场景：空气微悬浮颗粒沉降引发的突发良率滑坡",
                size=13.0, bold=True, color=C_BLUE_ACC, align=PP_ALIGN.CENTER)

    # 中右：路径 B（DCR + 3σ 验清洗）
    add_card(s5, 6.81, 2.82, 6.00, 3.12, fill=C_WHITE, accent=C_SYSU_DARK, accent_pos="top",
             line_color=C_SYSU_MID, line_pt=1.1)
    add_pill(s5, 7.03, 2.98, 0.88, 0.34, "路径 B", size=12.0, fill=C_SYSU_DARK, text_color=C_WHITE, bold=True)
    add_textbox(s5, 8.01, 2.96, 4.60, 0.38, "DCR + 3σ 验清洗（从权 6）",
                size=15.0, bold=True, color=C_SYSU_DARK)
    add_rect(s5, 7.03, 3.40, 5.56, 0.012, fill=C_DIVIDER)

    add_rect(s5, 7.03, 3.52, 5.56, 0.60, fill=C_MINT_BG, line_color=C_SYSU_MID, line_pt=0.9, rounded=True, radius=0.08)
    add_textbox(s5, 7.11, 3.54, 5.40, 0.56,
                "DCR  =  未致 Fail Bit 缺陷数  ÷  缺陷总数",
                size=14.5, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.CENTER)

    add_rich_bullets(s5, 7.03, 4.22, 5.56, 0.82, [
        [("• 物理直觉：", True, C_SYSU_DARK), ("清洗正常时多数粒子被洗除，DCR 稳定；一旦清洗失效，DCR 会显著偏离历史基线。", False, C_TEXT_BODY)],
    ], font_size=13.2, line_sp=1.28, space_after=0, valign=MSO_ANCHOR.MIDDLE)

    # 3σ 视觉判定条（与左侧底部高亮框严格水平对齐）
    add_pill(s5, 7.03, 5.14, 2.70, 0.60, "1σ 内（68%）→ 清洗正常",
             size=12.8, fill=C_MINT_DEEP, text_color=C_SYSU_DARK, bold=True, line_color=C_SYSU_MID, radius=0.14)
    add_pill(s5, 9.89, 5.14, 2.70, 0.60, "落入 2σ–3σ → 清洗异常",
             size=12.8, fill=C_RED_BG, text_color=C_RED_ACC, bold=True, line_color=C_RED_ACC, radius=0.14)

    # 底部工程闭环栏
    add_card(s5, 0.52, 6.10, 12.29, 0.90, fill=C_MINT_DEEP, accent=C_SYSU_LEAF, accent_pos="left")
    add_rich_bullets(s5, 0.78, 6.16, 11.82, 0.78, [
        [("图 6 六大模块闭环：", True, C_SYSU_DARK),
         ("缺陷数据(602) → 失效位元(604) → 面积统计(606) → 坏点统计(608) → 关联系数(610) → 缺陷溯源(612)", False, C_TEXT_BODY)],
        [("产线工程价值：", True, C_SYSU_MID),
         ("将依赖人工经验“大海捞针”的良率排查，升级为自动、可量化的源头诊断系统。", False, C_TEXT_BODY)],
    ], font_size=12.8, line_sp=1.26, space_after=4, valign=MSO_ANCHOR.MIDDLE)
    set_notes(s5, SCRIPTS[4])

    # =========================================================================
    # SLIDE 6: 05 权利要求布局与规范评价
    # =========================================================================
    s6 = prs.slides[5]
    clean_content_slide(s6, 4, "05", "权利要求布局、实审演变与专利规范评价", "05 / 05")

    # 左卡：A → B 实审演变
    add_card(s6, 0.52, 1.62, 6.00, 4.22, fill=C_WHITE, accent=C_SYSU_DARK, accent_pos="top")
    add_textbox(s6, 0.74, 1.75, 5.56, 0.36, "实审演变：公开文本（10 权）→ 授权文本（9 权）",
                size=14.8, bold=True, color=C_SYSU_DARK)
    add_rect(s6, 0.74, 2.16, 5.56, 0.012, fill=C_DIVIDER)

    add_rect(s6, 0.74, 2.28, 5.56, 1.08, fill=C_AMBER_BG, line_color=C_BORDER, line_pt=0.9, rounded=True, radius=0.06)
    add_rich_bullets(s6, 0.90, 2.34, 5.24, 0.96, [
        [("CN114169286A（2022-03-11 公开 · 10 项）", True, C_AMBER_ACC)],
        [("原独权 1 仅写面积与坏点关联，范围偏宽；", False, C_TEXT_BODY), ("DAR 归一化", True, C_TEXT_DARK), ("原单独置于从权 2。", False, C_TEXT_BODY)],
    ], font_size=12.8, line_sp=1.24, space_after=4, valign=MSO_ANCHOR.MIDDLE)

    add_arrow(s6, 0.96, 3.44, 0.38, 0.38, fill=C_SYSU_LEAF, direction="down")
    add_textbox(s6, 1.48, 3.43, 4.82, 0.40,
                "实审修改：原从权 2 并入独权 1 与装置独权 7",
                size=13.2, bold=True, color=C_SYSU_MID, align=PP_ALIGN.LEFT)

    add_rect(s6, 0.74, 3.92, 5.56, 1.12, fill=C_MINT_BG, line_color=C_SYSU_MID, line_pt=1.1, rounded=True, radius=0.06)
    add_rich_bullets(s6, 0.90, 3.98, 5.24, 1.00, [
        [("CN114169286B（2026-02-13 授权 · 9 项）", True, C_SYSU_DARK)],
        [("独权 1、7 补入 ", False, C_TEXT_BODY), ("DAR 面积归一化（DA%/FBc%）", True, C_SYSU_DARK), ("，精准收窄换取稳固创造性并获权。", False, C_TEXT_BODY)],
    ], font_size=12.8, line_sp=1.24, space_after=4, valign=MSO_ANCHOR.MIDDLE)

    add_textbox(s6, 0.74, 5.18, 5.56, 0.54,
                "实务启示：申请先布梯队从权，实审借优质从权稳保授权。",
                size=12.8, bold=True, color=C_MUTED, align=PP_ALIGN.LEFT)

    # 右卡：9 项权要立体结构
    add_card(s6, 6.81, 1.62, 6.00, 4.22, fill=C_WHITE, accent=C_SYSU_MID, accent_pos="top")
    add_textbox(s6, 7.03, 1.75, 5.56, 0.36, "最终 9 项授权权利要求的立体保护结构",
                size=14.8, bold=True, color=C_SYSU_DARK)
    add_rect(s6, 7.03, 2.16, 5.56, 0.012, fill=C_DIVIDER)

    tiers = [
        (2.28, 1.06, C_SYSU_DARK, C_MINT_BG, "第一层 · 核心方法独权（权 1）",
         "Half-Bank 存储块粒度 + DAR 面积归一化（DA%、FBc%）+ 关联系数溯源主流程。"),
        (3.46, 1.12, C_SYSU_MID, C_WHITE, "第二层 · 递进从权防线（权 2–6）",
         "权 2–3 阈值抗噪剔除；权 4 层级制程映射；权 5 环境粒子排查；权 6 DCR + 3σ 验清洗。"),
        (4.70, 1.02, C_BLUE_ACC, C_BLUE_BG, "第三层 · 全载体外延保护（权 7–9）",
         "权 7 六模块溯源装置（同步含 DAR 限定）；权 8 电子设备；权 9 计算机可读存储介质。"),
    ]
    for ty, th, accent, bgc, ttitle, tdesc in tiers:
        add_rect(s6, 7.03, ty, 5.56, th, fill=bgc, line_color=C_BORDER, line_pt=0.9, rounded=True, radius=0.05)
        add_rect(s6, 7.03, ty + 0.10, 0.085, th - 0.20, fill=accent)
        add_textbox(s6, 7.22, ty + 0.06, 5.24, 0.32, ttitle, size=13.8, bold=True, color=accent)
        add_textbox(s6, 7.22, ty + 0.40, 5.24, th - 0.46, tdesc, size=12.6, bold=False, color=C_TEXT_BODY,
                    valign=MSO_ANCHOR.TOP, line_sp=1.22)

    # 底部双栏分卡：工程评价 vs 规范细读（告别长横行）
    add_card(s6, 0.52, 6.00, 6.00, 1.00, fill=C_MINT_BG, accent=C_SYSU_DARK, accent_pos="left")
    add_rich_bullets(s6, 0.74, 6.06, 5.62, 0.88, [
        [("工程综合评价：", True, C_SYSU_DARK),
         ("方案轻量直观、无需黑箱即可落地 DRAM 产线；0.5 与 3σ 阈值仍需依工艺标定。", False, C_TEXT_BODY)],
    ], font_size=12.6, line_sp=1.28, space_after=0, valign=MSO_ANCHOR.MIDDLE)

    add_card(s6, 6.81, 6.00, 6.00, 1.00, fill=C_AMBER_BG, accent=C_AMBER_ACC, accent_pos="left")
    add_rich_bullets(s6, 7.03, 6.06, 5.62, 0.88, [
        [("专利规范细读：", True, C_AMBER_ACC),
         ("原件存在 [0056] 误标图 1、漏印 FBc%>0 中 0 及图 5 data_piont 笔误，撰写须严把校对关。", False, C_TEXT_BODY)],
    ], font_size=12.6, line_sp=1.28, space_after=0, valign=MSO_ANCHOR.MIDDLE)
    set_notes(s6, SCRIPTS[5])

    # =========================================================================
    # SLIDE 7: 致谢
    # =========================================================================
    s7 = prs.slides[6]
    for sh in list(s7.shapes)[5:]:
        remove_shape(sh)
    s7.shapes[0].left = Inches(2.25)
    s7.shapes[0].top  = Inches(6.08)
    s7.shapes[1].left = Inches(5.35)
    s7.shapes[1].top  = Inches(6.08)

    add_translucent_rect(s7, 0.00, 2.38, 13.34, 3.15, rgb_hex="012A14", alpha_val=36000)
    add_textbox(s7, 1.00, 2.74, 11.33, 1.08,
                "感谢聆听 · 敬请批评指正",
                size=40, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_translucent_rect(s7, 3.05, 3.96, 7.23, 0.48, rgb_hex="011E0E", alpha_val=48000, rounded=True, radius=0.45)
    add_textbox(s7, 3.15, 3.97, 7.03, 0.46,
                "中国授权发明专利 CN114169286B  ·  长鑫存储技术有限公司",
                size=16.5, bold=True, color=C_GOLD_LIGHT, align=PP_ALIGN.CENTER)
    add_textbox(s7, 2.50, 4.66, 8.33, 0.45,
                "中山大学集成电路学院  |  Group 30",
                size=18.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_textbox(s7, 2.88, 6.11, 2.40, 0.46,
                "主讲人：张彬",
                size=17.0, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.LEFT)
    add_textbox(s7, 5.98, 6.11, 5.65, 0.46,
                "组员：曾庆鸿   曾政豪   曾婷   张彬",
                size=17.0, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.LEFT)
    set_notes(s7, SCRIPTS[6])

    prs.save(str(OUT_PPTX))
    print(f"SAVED PPTX: {OUT_PPTX} ({OUT_PPTX.stat().st_size} bytes)")

    sec_names = ["封面", "01 专利与痛点", "02 整体流程", "03 关联与抗噪", "04 双路溯源", "05 权要与评价", "致谢"]
    timings   = ["0:00 – 0:22", "0:22 – 1:07", "1:07 – 1:55", "1:55 – 2:41", "2:41 – 3:31", "3:31 – 4:21", "4:21 – 4:30"]
    total_chars = sum(len(s.replace("\n", "")) for s in SCRIPTS)
    md_lines = [
        "# CN114169286B 专利汇报演讲稿（5 分钟以内）",
        "",
        "- **专利名称**：晶圆缺陷的溯源方法、装置、电子设备及计算机可读介质（`CN114169286B`，长鑫存储，2026-02-13 授权）",
        "- **汇报小组**：Group 30（组员：曾庆鸿、曾政豪、曾婷、张彬）",
        "- **主讲人**：张彬",
        f"- **总字数**：约 **{total_chars} 字**（按正常汇报语速 260–290 音节/分钟，预计 **4 分 20 秒 – 4 分 45 秒**，稳控在 5 分钟以内）",
        "",
        "---",
        "",
    ]
    for i, (sn, tm, sc) in enumerate(zip(sec_names, timings, SCRIPTS), 1):
        cc = len(sc.replace("\n", ""))
        md_lines.append(f"## 第 {i} 页 · {sn}（建议时长 {tm} · {cc} 字）")
        md_lines.append("")
        md_lines.append(sc)
        md_lines.append("")
    OUT_MD.write_text("\n".join(md_lines), encoding="utf-8")
    print(f"SAVED MD SCRIPT: {OUT_MD} (total spoken chars = {total_chars})")


if __name__ == "__main__":
    build()
