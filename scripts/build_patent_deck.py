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
C_SYSU_LEAF   = RGBColor(0x6E, 0xA8, 0x2E)
C_MINT_BG     = RGBColor(0xEE, 0xF6, 0xF1)
C_MINT_DEEP   = RGBColor(0xE0, 0xF0, 0xE7)
C_AMBER_BG    = RGBColor(0xFD, 0xF5, 0xE6)
C_AMBER_ACC   = RGBColor(0xC8, 0x7A, 0x12)
C_BLUE_BG     = RGBColor(0xEC, 0xF3, 0xFA)
C_BLUE_ACC    = RGBColor(0x1E, 0x5B, 0x94)
C_RED_ACC     = RGBColor(0xB8, 0x33, 0x2A)
C_RED_BG      = RGBColor(0xFC, 0xEE, 0xED)
C_WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
C_TEXT_DARK   = RGBColor(0x20, 0x25, 0x22)
C_TEXT_BODY   = RGBColor(0x33, 0x3A, 0x36)
C_MUTED       = RGBColor(0x66, 0x70, 0x6A)
C_BORDER      = RGBColor(0xD2, 0xDF, 0xD7)
C_GOLD_LIGHT  = RGBColor(0xE6, 0xF5, 0xEC)

FONT_CN = "微软雅黑"

NAV_TABS = ["专利与痛点", "整体流程", "关联与抗噪", "双路溯源", "权要与评价"]

# 演讲稿正文（总计约 1078 字符，正常语速约 4:10–4:35，稳控在 5 分钟以内；不含 Q&A）
SCRIPTS = [
    # Slide 1 (120 chars, ~0:20)
    (
        "各位老师、同学好，我是 Group 30 的张彬，组员有曾庆鸿、曾政豪、曾婷和我。\n"
        "今天解析长鑫存储的中国授权发明专利——《晶圆缺陷的溯源方法、装置、电子设备及计算机可读介质》，"
        "公告号 CN114169286B，2026 年 2 月刚刚授权。"
    ),
    # Slide 2 (185 chars, ~0:45)
    (
        "先看专利概览：2020 年 9 月申请，今年 2 月获权，同步布局 PCT 和美国同族，"
        "IPC 覆盖 EDA 物理验证与晶圆测试。\n"
        "它瞄准 DRAM 良率痛点：微悬浮粒子或清洗不净会产生表面缺陷，诱发失效位元；"
        "坏点超出备用电路修补上限芯片就报废，但产线很难定量判断到底哪类缺陷是真凶。\n"
        "看右边图 2、图 3，本专利把分析粒度从整片晶圆精细落到了半存储库 Half-Bank。"
    ),
    # Slide 3 (177 chars, ~0:42)
    (
        "看图 1 的六步主流程，核心是“采集、统计、归一化、溯源”。\n"
        "S102、S104 并行采集两路数据：光学检测的缺陷坐标、面积与结构层，以及 CP 针测的失效位元位置。\n"
        "S106、S108 按存储块逐块统计缺陷总面积 DA 和失效位元数 FBc。\n"
        "关键在 S110：除以缺陷影响区域面积 DAR，折算成 DA% 和 FBc%，让不同晶圆站在同一标尺上做关联分析。"
    ),
    # Slide 4 (202 chars, ~0:50)
    (
        "图 4 是全篇最直观的核心机制。看右边晶圆，最外圈芯片 211 密密麻麻爆满坏点——"
        "晶圆边缘本就易因边缘工艺受损，并非缺陷直接导致，不剔除会把回归线拉偏。\n"
        "所以看左边坐标系：专利画了水平虚线 41，设阈值 τ 小于二分之一 FBC%，并可忽略外圈 D、E 区，"
        "把虚线上方的异常块 211 一刀滤除。\n"
        "虚线下方的正常块 212 随缺陷面积增大、坏点稳步上升，拟合出回归线 42；关联系数超 0.5 即实锤因果。"
    ),
    # Slide 5 (153 chars, ~0:40)
    (
        "实锤因果后如何抓真凶？系统反查缺陷所处结构层 Layer 和对应制程步骤，双路排障。\n"
        "路径一查环境数据：核对空气微悬浮粒子是否超标，排查无尘室污染。\n"
        "路径二查清洗工序，很巧妙：定义缺陷清除率 DCR，即未致失效的缺陷占比，用 3σ 经验法则评估——"
        "1σ 内正常，落入 2σ、3σ 判异常，精准锁定失效清洗步骤。"
    ),
    # Slide 6 (204 chars, ~0:46)
    (
        "最后从专利规范看权利要求布局与评价。\n"
        "亮点在 A 到 B 实审演变：公开文本 10 权，2026 年授权缩为 9 权——申请人将原从权 2 的“DAR 面积归一化”"
        "并入方法独权 1 和装置独权 7，以适度收窄范围换取稳固创造性。\n"
        "9 权层层递进：独权 1 守核心，从权 2 到 6 叠加抗噪与双路溯源，权 7 到 9 覆盖装置、设备与介质。\n"
        "方案轻量易落地，但原稿也有图 5 拼写等小笔误，提醒写专利要严把校对关。"
    ),
    # Slide 7 (37 chars, ~0:10)
    (
        "以上就是 Group 30 的专利汇报，感谢各位老师和同学聆听，敬请指正！"
    ),
]


def set_font(run, size_pt, bold=False, color=C_TEXT_DARK, name=FONT_CN):
    run.font.name = name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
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


def remove_shape(shape):
    sp = shape._element
    sp.getparent().remove(sp)


def add_rect(slide, x, y, w, h, fill=C_WHITE, line_color=None, line_pt=1.0, rounded=False, radius=0.04):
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
    return sh


def add_arrow(slide, x, y, w, h, fill=C_SYSU_MID, direction="right"):
    stype = MSO_SHAPE.RIGHT_ARROW if direction == "right" else MSO_SHAPE.DOWN_ARROW
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.fill.background()
    return sh


def add_textbox(slide, x, y, w, h, text, size, bold=False, color=C_TEXT_DARK,
                align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, margin=0.03, line_sp=1.18):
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
        r = p.add_run()
        r.text = ln
        set_font(r, size, bold=bold, color=color)
    return tb


def add_rich_bullets(slide, x, y, w, h, items, font_size=12.5, line_sp=1.24, space_after=6, valign=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.03)
    tf.margin_right = Inches(0.03)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for i, segs in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = line_sp
        p.space_after = Pt(space_after if i < len(items) - 1 else 0)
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
            orig_size = 13.5
            orig_bold = (k == tab_idx)
            if p.runs:
                if p.runs[0].font.color and p.runs[0].font.color.type == 1:
                    orig_color = p.runs[0].font.color.rgb
                if p.runs[0].font.size:
                    orig_size = p.runs[0].font.size.pt
            p.clear()
            r = p.add_run()
            r.text = NAV_TABS[k]
            set_font(r, orig_size, bold=orig_bold, color=orig_color or C_WHITE)

    # 章节标题栏
    add_rect(slide, 0.55, 1.05, 0.09, 0.35, fill=C_SYSU_DARK)
    add_textbox(slide, 0.72, 0.99, 8.95, 0.48, f"{sec_num_str}  {title_text}",
                size=19.5, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.LEFT)
    add_textbox(slide, 9.65, 1.07, 3.13, 0.34, "CN114169286B · 长鑫存储",
                size=11.0, bold=True, color=C_MUTED, align=PP_ALIGN.RIGHT)
    add_rect(slide, 0.55, 1.50, 12.23, 0.015, fill=C_BORDER)

    # 页脚
    add_textbox(slide, 0.55, 7.14, 9.20, 0.28,
                "中山大学集成电路学院  |  Group 30（主讲：张彬 · 组员：曾庆鸿、曾政豪、曾婷、张彬）",
                size=9.5, bold=False, color=C_MUTED, align=PP_ALIGN.LEFT, margin=0.01)
    add_textbox(slide, 11.40, 7.14, 1.38, 0.28, page_label,
                size=10.0, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.RIGHT, margin=0.01)


def build() -> None:
    if not TEMPLATE_PPTX.exists():
        raise FileNotFoundError(f"未找到空白母版：{TEMPLATE_PPTX}")

    prs = Presentation(str(TEMPLATE_PPTX))
    prs.core_properties.author = "Group 30 (张彬)"
    prs.core_properties.last_modified_by = "Group 30"
    prs.core_properties.title = "晶圆缺陷的溯源方法、装置、电子设备及计算机可读介质（CN114169286B）"

    # SLIDE 1: 封面
    s1 = prs.slides[0]
    for sh in list(s1.shapes)[5:]:
        remove_shape(sh)
    s1.shapes[2].left = Inches(2.55)
    s1.shapes[2].top  = Inches(6.10)
    s1.shapes[3].left = Inches(5.65)
    s1.shapes[3].top  = Inches(6.10)

    add_textbox(s1, 0.80, 2.54, 11.73, 1.48,
                "晶圆缺陷的溯源方法、装置、\n电子设备及计算机可读介质",
                size=34, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, line_sp=1.18)
    add_textbox(s1, 0.80, 4.10, 11.73, 0.46,
                "中国授权发明专利 CN114169286B  ·  长鑫存储技术有限公司（2026.02 授权）",
                size=16.5, bold=False, color=C_GOLD_LIGHT, align=PP_ALIGN.CENTER)
    add_textbox(s1, 2.50, 4.74, 8.33, 0.44,
                "中山大学集成电路学院  |  Group 30",
                size=17, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_textbox(s1, 3.16, 6.13, 2.35, 0.45,
                "主讲人：张彬",
                size=15.5, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.LEFT)
    add_textbox(s1, 6.26, 6.13, 5.40, 0.45,
                "组员：曾庆鸿   曾政豪   曾婷   张彬",
                size=15.5, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.LEFT)
    set_notes(s1, SCRIPTS[0])

    # SLIDE 2: 01 专利概览与背景痛点
    s2 = prs.slides[1]
    clean_content_slide(s2, 0, "01", "专利概览与背景痛点：DRAM 晶圆良率如何精准找“真凶”？", "01 / 05")

    add_rect(s2, 0.55, 1.66, 6.35, 2.46, fill=C_WHITE, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.03)
    add_rect(s2, 0.55, 1.66, 6.35, 0.40, fill=C_SYSU_DARK)
    add_textbox(s2, 0.72, 1.67, 6.00, 0.38, "专利核心著录信息（已授权有效 · Active）",
                size=12.5, bold=True, color=C_WHITE)

    meta_rows = [
        [("公告号 / 申请号：", True, C_SYSU_DARK), ("CN114169286B（CN202010953000.9）", False, C_TEXT_BODY)],
        [("专利权人 / 发明人：", True, C_SYSU_DARK), ("长鑫存储技术有限公司  ·  陈予郎", False, C_TEXT_BODY)],
        [("审查时间轴：", True, C_SYSU_DARK), ("2020-09-11 申请 → 2022-03-11 公开 → ", False, C_TEXT_BODY), ("2026-02-13 授权", True, C_SYSU_MID)],
        [("IPC 分类号：", True, C_SYSU_DARK), ("G06F 30/398（EDA 物理验证）  ·  H01L 21/66（晶圆测试）", False, C_TEXT_BODY)],
        [("海外同族布局：", True, C_SYSU_DARK), ("PCT/CN2021/103716  ·  US17/475,628", False, C_TEXT_BODY)],
    ]
    add_rich_bullets(s2, 0.72, 2.14, 6.02, 1.90, meta_rows, font_size=11.5, line_sp=1.25, space_after=5)

    add_rect(s2, 0.55, 4.28, 6.35, 2.70, fill=C_MINT_BG, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.03)
    add_rect(s2, 0.55, 4.42, 0.10, 2.42, fill=C_SYSU_LEAF)
    add_textbox(s2, 0.78, 4.38, 5.95, 0.38, "半导体制造背景与核心卡点",
                size=13.5, bold=True, color=C_SYSU_DARK)

    pain_items = [
        [("• 缺陷诱发失效链：", True, C_TEXT_DARK), ("微悬浮粒子或清洗不彻底 → 表面缺陷（Defect）→ 失效位元（Fail Bit）→ 超出备用电路修补上限 → 芯片报废。", False, C_TEXT_BODY)],
        [("• 因果难定量判定：", True, C_TEXT_DARK), ("一个表面缺陷未必一定导致位元失效；仅凭肉眼或人工经验难以确认“哪层缺陷真正拉低了良率”。", False, C_TEXT_BODY)],
        [("• 本专利切入点：", True, C_SYSU_DARK), ("放弃整片晶圆粗统计，精细切分至 DRAM ", False, C_TEXT_BODY), ("半存储库（Half-Bank）", True, C_SYSU_DARK), (" 粒度，建立缺陷面积与坏点数量的定量因果桥梁。", False, C_TEXT_BODY)],
    ]
    add_rich_bullets(s2, 0.78, 4.82, 5.95, 2.08, pain_items, font_size=11.8, line_sp=1.26, space_after=6)

    add_rect(s2, 7.12, 1.66, 5.66, 5.32, fill=C_WHITE, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.03)
    add_rect(s2, 7.12, 1.66, 5.66, 0.40, fill=C_SYSU_MID)
    add_textbox(s2, 7.28, 1.67, 5.34, 0.38, "分析粒度拆解：晶圆（图 2）→ 芯片与存储块（图 3）",
                size=12.5, bold=True, color=C_WHITE)

    add_pic_fit(s2, FIG_DIR / "图2_晶圆示意图.png", 7.26, 2.18, 2.75, 3.60)
    add_arrow(s2, 10.04, 3.82, 0.36, 0.30, fill=C_SYSU_LEAF, direction="right")
    add_pic_fit(s2, FIG_DIR / "图3_芯片Bank与存储块示意图.png", 10.42, 2.18, 2.22, 3.60)

    add_rect(s2, 7.28, 5.92, 5.34, 0.90, fill=C_MINT_BG, line_color=C_BORDER, line_pt=0.8, rounded=True, radius=0.08)
    add_rich_bullets(s2, 7.42, 5.99, 5.06, 0.78, [
        [("四级物理层级：", True, C_SYSU_DARK), ("晶圆 Wafer (20) → 芯片 Chip (21) → 存储库 Bank (30) → ", False, C_TEXT_BODY), ("存储块 Half-Bank (31)", True, C_SYSU_MID)],
        [("直觉观察：", True, C_AMBER_ACC), ("图 2 外圈黑点极密（边缘工艺损毁），为后续“抗噪滤除”埋下伏笔。", False, C_TEXT_BODY)],
    ], font_size=11.0, line_sp=1.22, space_after=4, valign=MSO_ANCHOR.MIDDLE)
    set_notes(s2, SCRIPTS[1])

    # SLIDE 3: 02 整体技术方案
    s3 = prs.slides[2]
    clean_content_slide(s3, 1, "02", "整体技术方案：四阶段闭环与 DAR 面积归一化巧思", "02 / 05")

    add_rect(s3, 0.55, 1.66, 4.35, 5.32, fill=C_WHITE, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.03)
    add_rect(s3, 0.55, 1.66, 4.35, 0.40, fill=C_SYSU_DARK)
    add_textbox(s3, 0.70, 1.67, 4.05, 0.38, "专利主流程图（说明书图 1：S102–S112）",
                size=12.0, bold=True, color=C_WHITE)
    add_pic_fit(s3, FIG_DIR / "图1_溯源方法流程图.png", 0.72, 2.16, 4.00, 4.68)

    add_rect(s3, 5.14, 1.66, 7.64, 1.56, fill=C_WHITE, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.03)
    add_rect(s3, 5.14, 1.76, 0.10, 1.36, fill=C_SYSU_DARK)
    add_textbox(s3, 5.36, 1.72, 7.25, 0.36, "阶段一 · 双源数据采集与对齐（S102 – S104）",
                size=13.5, bold=True, color=C_SYSU_DARK)
    add_rich_bullets(s3, 5.36, 2.10, 7.25, 1.04, [
        [("• 缺陷数据（AOI 光学检测）：", True, C_TEXT_DARK), ("绝对/相对坐标、缺陷面积、种类、所在", False, C_TEXT_BODY), ("结构层（Layer）", True, C_SYSU_MID), ("及新增标记（ADDR，判断是否为当前层新缺陷）。", False, C_TEXT_BODY)],
        [("• 失效位元位置数据（CP 针测）：", True, C_TEXT_DARK), ("探针逐颗接触晶粒焊盘测试电性，记录所有不合格单元（Fail Bit）精确坐标。", False, C_TEXT_BODY)],
    ], font_size=11.5, line_sp=1.24, space_after=5)

    add_rect(s3, 5.14, 3.34, 7.64, 1.42, fill=C_WHITE, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.03)
    add_rect(s3, 5.14, 3.44, 0.10, 1.22, fill=C_SYSU_MID)
    add_textbox(s3, 5.36, 3.40, 7.25, 0.34, "阶段二 · 存储块级定量聚合（S106 – S108）",
                size=13.5, bold=True, color=C_SYSU_MID)
    add_rich_bullets(s3, 5.36, 3.78, 7.25, 0.90, [
        [("• 逐块汇总成数据点：", True, C_TEXT_DARK), ("遍历每个 Half-Bank 存储块，累计块内缺陷总面积 ", False, C_TEXT_BODY), ("DA", True, C_SYSU_DARK), (" 与失效位元总数 ", False, C_TEXT_BODY), ("FBc", True, C_SYSU_DARK), ("。", False, C_TEXT_BODY)],
        [("• 工程化流水线（图 5）：", True, C_TEXT_DARK), ("每块生成独立 (DA, FBc, 位置) 数据点入库，遍历完毕自动触发关联分析。", False, C_TEXT_BODY)],
    ], font_size=11.3, line_sp=1.22, space_after=5)

    add_rect(s3, 5.14, 4.90, 7.64, 2.08, fill=C_MINT_BG, line_color=C_SYSU_MID, line_pt=1.2, rounded=True, radius=0.03)
    add_rect(s3, 5.14, 4.90, 7.64, 0.38, fill=C_SYSU_LEAF)
    add_textbox(s3, 5.34, 4.91, 7.25, 0.36, "阶段三 · 核心创新（授权独权 1 关键特征）：DAR 面积归一化（S110）",
                size=12.5, bold=True, color=C_WHITE)

    add_rect(s3, 5.34, 5.40, 3.48, 0.80, fill=C_WHITE, line_color=C_BORDER, line_pt=0.9, rounded=True, radius=0.06)
    add_textbox(s3, 5.42, 5.43, 3.32, 0.32, "缺陷面积指标（DA%）", size=11.5, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.CENTER)
    add_textbox(s3, 5.42, 5.75, 3.32, 0.38, "存储块缺陷总面积  ÷  DAR 面积", size=12.0, bold=True, color=C_SYSU_MID, align=PP_ALIGN.CENTER)

    add_rect(s3, 9.04, 5.40, 3.54, 0.80, fill=C_WHITE, line_color=C_BORDER, line_pt=0.9, rounded=True, radius=0.06)
    add_textbox(s3, 9.12, 5.43, 3.38, 0.32, "失效位元指标（FBc%）", size=11.5, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.CENTER)
    add_textbox(s3, 9.12, 5.75, 3.38, 0.38, "存储块失效位元数量  ÷  DAR 面积", size=12.0, bold=True, color=C_SYSU_MID, align=PP_ALIGN.CENTER)

    add_rich_bullets(s3, 5.34, 6.28, 7.26, 0.62, [
        [("为什么要除以 DAR（缺陷影响区域面积）？", True, C_SYSU_DARK), ("统一不同晶圆、不同缺陷覆盖范围的缩放尺度，大幅提升跨晶圆关联分析的可比性与观察清晰度。", False, C_TEXT_BODY)],
    ], font_size=11.2, line_sp=1.20, space_after=0, valign=MSO_ANCHOR.MIDDLE)
    set_notes(s3, SCRIPTS[2])

    # SLIDE 4: 03 核心关联与抗噪
    s4 = prs.slides[3]
    clean_content_slide(s4, 2, "03", "核心关联与抗噪：剔除边缘“爆坏点”干扰，精准拟合因果", "03 / 05")

    add_rect(s4, 0.55, 1.64, 12.23, 3.34, fill=C_WHITE, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.025)
    add_rect(s4, 0.55, 1.64, 12.23, 0.36, fill=C_SYSU_DARK)
    add_textbox(s4, 0.72, 1.65, 11.90, 0.34,
                "关联分析与阈值过滤机制示意图（说明书图 4 · 已摆正）：右→中→左演示异常芯片剔除与有效块回归",
                size=11.8, bold=True, color=C_WHITE)
    add_pic_fit(s4, FIG_DIR / "图4_关联分析与阈值过滤示意图_已摆正.png", 0.85, 2.06, 11.63, 2.84)

    card_w, card_y, card_h = 3.92, 5.12, 1.88
    xs = [0.55, 4.705, 8.86]

    add_rect(s4, xs[0], card_y, card_w, card_h, fill=C_RED_BG, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.04)
    add_rect(s4, xs[0], card_y + 0.10, 0.10, card_h - 0.20, fill=C_RED_ACC)
    add_textbox(s4, xs[0] + 0.22, card_y + 0.08, card_w - 0.34, 0.34, "① 为何要滤除异常块（图 4 · 211）",
                size=12.5, bold=True, color=C_RED_ACC)
    add_rich_bullets(s4, xs[0] + 0.22, card_y + 0.46, card_w - 0.34, 1.32, [
        [("晶圆外圈（D、E 区）", True, C_TEXT_DARK), ("因边缘工艺易损，常出现整块爆满失效位元（如图中芯片 211）。", False, C_TEXT_BODY)],
        [("这类失效", False, C_TEXT_BODY), ("并非 Defect 直接造成", True, C_RED_ACC), ("，直接参与回归会严重拉偏关联系数。", False, C_TEXT_BODY)],
    ], font_size=11.2, line_sp=1.24, space_after=5)

    add_rect(s4, xs[1], card_y, card_w, card_h, fill=C_AMBER_BG, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.04)
    add_rect(s4, xs[1], card_y + 0.10, 0.10, card_h - 0.20, fill=C_AMBER_ACC)
    add_textbox(s4, xs[1] + 0.22, card_y + 0.08, card_w - 0.34, 0.34, "② 抗噪一刀切（图 4 · 虚线 41）",
                size=12.5, bold=True, color=C_AMBER_ACC)
    add_rich_bullets(s4, xs[1] + 0.22, card_y + 0.46, card_w - 0.34, 1.32, [
        [("• 指标阈值剔除：", True, C_TEXT_DARK), ("设区隔线 τ < ½ FBC%，剔除 FBc% > τ 或失效位元数超阈值的块。", False, C_TEXT_BODY)],
        [("• 区域剔除：", True, C_TEXT_DARK), ("按晶圆同心分区 A–E，可忽略最外圈（D、E 区）边缘噪点数据。", False, C_TEXT_BODY)],
    ], font_size=11.2, line_sp=1.24, space_after=5)

    add_rect(s4, xs[2], card_y, card_w, card_h, fill=C_MINT_BG, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.04)
    add_rect(s4, xs[2], card_y + 0.10, 0.10, card_h - 0.20, fill=C_SYSU_DARK)
    add_textbox(s4, xs[2] + 0.22, card_y + 0.08, card_w - 0.34, 0.34, "③ 回归定因果（图 4 · 曲线 42）",
                size=12.5, bold=True, color=C_SYSU_DARK)
    add_rich_bullets(s4, xs[2] + 0.22, card_y + 0.46, card_w - 0.34, 1.32, [
        [("• 有效拟合集合：", True, C_TEXT_DARK), ("仅取虚线 41 下方且 DA% > 0、FBc% > 0 的正常块（如芯片 212）。", False, C_TEXT_BODY)],
        [("• 显著异常判据：", True, C_TEXT_DARK), ("拟合回归线 42，", False, C_TEXT_BODY), ("关联系数 > 0.5", True, C_SYSU_DARK), (" 即实锤该缺陷是失效主因。", False, C_TEXT_BODY)],
    ], font_size=11.2, line_sp=1.24, space_after=5)
    set_notes(s4, SCRIPTS[3])

    # SLIDE 5: 04 双路根因溯源
    s5 = prs.slides[4]
    clean_content_slide(s5, 3, "04", "双路根因溯源：锁定异常结构层，精准排查环境与清洗工序", "04 / 05")

    chain_boxes = [
        (0.55, 2.45, C_SYSU_DARK, C_WHITE, "关联系数 > 0.5", "实锤缺陷与失效存在因果"),
        (3.45, 2.75, C_SYSU_MID,  C_WHITE, "反查结构层（Layer）", "利用缺陷数据定位所属层级"),
        (6.65, 2.85, C_SYSU_MID,  C_WHITE, "关联制程信息（权 4）", "追溯该层经历的制造步骤"),
        (9.95, 2.83, C_SYSU_LEAF, C_WHITE, "双路精准排障", "环境污染 vs. 清洗失效"),
    ]
    for idx_b, (bx, bw, bfill, btxt_c, btitle, bsub) in enumerate(chain_boxes):
        add_rect(s5, bx, 1.72, bw, 0.96, fill=bfill, rounded=True, radius=0.10)
        add_textbox(s5, bx + 0.08, 1.78, bw - 0.16, 0.40, btitle, size=13.5, bold=True, color=btxt_c, align=PP_ALIGN.CENTER)
        add_textbox(s5, bx + 0.08, 2.18, bw - 0.16, 0.40, bsub, size=10.5, bold=False, color=C_GOLD_LIGHT, align=PP_ALIGN.CENTER)
        if idx_b < 3:
            nxt_x = chain_boxes[idx_b + 1][0]
            add_arrow(s5, bx + bw + 0.06, 2.07, nxt_x - (bx + bw) - 0.12, 0.26, fill=C_SYSU_DARK, direction="right")

    add_rect(s5, 0.55, 2.94, 5.92, 2.96, fill=C_WHITE, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.03)
    add_rect(s5, 0.55, 2.94, 5.92, 0.44, fill=C_BLUE_ACC)
    add_textbox(s5, 0.74, 2.96, 5.54, 0.40, "溯源路径 A · 制程环境数据排查（从属权利要求 5）",
                size=13.0, bold=True, color=C_WHITE)

    add_rich_bullets(s5, 0.76, 3.48, 5.50, 1.66, [
        [("1. 调取环境日志：", True, C_BLUE_ACC), ("按异常结构层对应的制程信息，调取该步骤的机台与洁净室环境监测数据。", False, C_TEXT_BODY)],
        [("2. 超标阈值判定：", True, C_BLUE_ACC), ("重点核查", False, C_TEXT_BODY), ("空气微悬浮粒子浓度", True, C_TEXT_DARK), ("指标是否高于预设安全阈值。", False, C_TEXT_BODY)],
        [("3. 定位结论：", True, C_BLUE_ACC), ("一旦粒子指标超标，直接锁定环境洁净度异常，及时触发机台维护。", False, C_TEXT_BODY)],
    ], font_size=11.4, line_sp=1.22, space_after=6)

    add_rect(s5, 0.76, 5.24, 5.50, 0.50, fill=C_BLUE_BG, line_color=C_BORDER, line_pt=0.8, rounded=True, radius=0.08)
    add_textbox(s5, 0.90, 5.27, 5.22, 0.44, "核心针对场景：空气微悬浮颗粒沉降引发的突发性良率滑坡",
                size=11.0, bold=True, color=C_BLUE_ACC, align=PP_ALIGN.CENTER)

    add_rect(s5, 6.86, 2.94, 5.92, 2.96, fill=C_WHITE, line_color=C_SYSU_MID, line_pt=1.2, rounded=True, radius=0.03)
    add_rect(s5, 6.86, 2.94, 5.92, 0.44, fill=C_SYSU_DARK)
    add_textbox(s5, 7.05, 2.96, 5.54, 0.40, "溯源路径 B · 缺陷清除率 DCR + 3σ 验清洗（从属权利要求 6）",
                size=13.0, bold=True, color=C_WHITE)

    add_rect(s5, 7.06, 3.50, 5.52, 0.64, fill=C_MINT_BG, line_color=C_SYSU_MID, line_pt=0.9, rounded=True, radius=0.08)
    add_textbox(s5, 7.14, 3.53, 5.36, 0.58,
                "缺陷清除率  DCR  =  未造成 Fail Bit 的缺陷数量  ÷  缺陷总数量",
                size=12.2, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.CENTER)

    add_rich_bullets(s5, 7.06, 4.24, 5.52, 1.54, [
        [("• 物理直觉：", True, C_SYSU_DARK), ("很多缺陷若被后续清洗步骤洗掉，就不会留下 Fail Bit；一旦清洗失效，DCR 会显著偏离正常基线。", False, C_TEXT_BODY)],
        [("• 3σ 经验法则评估：", True, C_SYSU_DARK), ("正态分布下 68% / 95% / 99.7% 分别落入 1σ / 2σ / 3σ —— ", False, C_TEXT_BODY), ("1σ 内判正常，落入 2σ–3σ 判异常", True, C_RED_ACC), ("，精准揪出失效清洗步骤！", False, C_TEXT_BODY)],
    ], font_size=11.6, line_sp=1.26, space_after=6)

    add_rect(s5, 0.55, 6.10, 12.23, 0.88, fill=C_MINT_DEEP, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_rect(s5, 0.55, 6.10, 0.14, 0.88, fill=C_SYSU_LEAF)
    add_rich_bullets(s5, 0.84, 6.17, 11.75, 0.74, [
        [("工程闭环与系统落地（对应说明书图 6 六大模块）：", True, C_SYSU_DARK),
         ("缺陷数据模块(602) → 失效位元模块(604) → 缺陷面积统计(606) → 失效位元统计(608) → 关联系数模块(610) → 缺陷溯源模块(612)。", False, C_TEXT_BODY)],
        [("核心效益：", True, C_SYSU_MID),
         ("将依赖老师傅经验“大海捞针”的产线良率排查，升级为自动、可量化、可追溯的源头诊断闭环。", False, C_TEXT_BODY)],
    ], font_size=11.0, line_sp=1.22, space_after=3, valign=MSO_ANCHOR.MIDDLE)
    set_notes(s5, SCRIPTS[4])

    # SLIDE 6: 05 权利要求与评价
    s6 = prs.slides[5]
    clean_content_slide(s6, 4, "05", "权利要求布局、实审演变与专利规范评价", "05 / 05")

    add_rect(s6, 0.55, 1.66, 5.96, 4.18, fill=C_WHITE, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.03)
    add_rect(s6, 0.55, 1.66, 5.96, 0.42, fill=C_SYSU_DARK)
    add_textbox(s6, 0.74, 1.67, 5.58, 0.40, "实审演变亮点：公开文本（10 权）→ 授权文本（9 权）",
                size=12.5, bold=True, color=C_WHITE)

    add_rect(s6, 0.78, 2.24, 5.50, 1.06, fill=C_AMBER_BG, line_color=C_BORDER, line_pt=0.9, rounded=True, radius=0.06)
    add_rich_bullets(s6, 0.92, 2.30, 5.22, 0.94, [
        [("CN114169286A（2022-03-11 公开 · 共 10 项）", True, C_AMBER_ACC)],
        [("原独权 1 较宽泛：仅写“处理存储块缺陷面积与失效位元得关联系数”；", False, C_TEXT_BODY), ("DAR 面积归一化", True, C_TEXT_DARK), ("原本单独放在从权 2。", False, C_TEXT_BODY)],
    ], font_size=11.1, line_sp=1.24, space_after=4, valign=MSO_ANCHOR.MIDDLE)

    add_arrow(s6, 1.38, 3.38, 0.42, 0.42, fill=C_SYSU_LEAF, direction="down")
    add_textbox(s6, 1.92, 3.38, 4.32, 0.42,
                "实质审查修改：将原从权 2 并入独权 1 与装置独权 7",
                size=11.5, bold=True, color=C_SYSU_MID, align=PP_ALIGN.LEFT)

    add_rect(s6, 0.78, 3.88, 5.50, 1.12, fill=C_MINT_BG, line_color=C_SYSU_MID, line_pt=1.1, rounded=True, radius=0.06)
    add_rich_bullets(s6, 0.92, 3.94, 5.22, 1.00, [
        [("CN114169286B（2026-02-13 授权 · 共 9 项）", True, C_SYSU_DARK)],
        [("独权 1（及装置独权 7）正式补入 ", False, C_TEXT_BODY), ("DAR 面积归一化（DA% / FBc%）", True, C_SYSU_DARK), (" 限定，缩小保护范围换取稳固创造性，顺利过审授权！", False, C_TEXT_BODY)],
    ], font_size=11.2, line_sp=1.24, space_after=4, valign=MSO_ANCHOR.MIDDLE)

    add_textbox(s6, 0.78, 5.14, 5.50, 0.56,
                "实务启示：权利要求撰写的黄金策略——申请时先布局梯队防线，实审时靠优质从权并入稳保授权。",
                size=11.0, bold=True, color=C_MUTED, line_sp=1.22)

    add_rect(s6, 6.82, 1.66, 5.96, 4.18, fill=C_WHITE, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.03)
    add_rect(s6, 6.82, 1.66, 5.96, 0.42, fill=C_SYSU_MID)
    add_textbox(s6, 7.01, 1.67, 5.58, 0.40, "最终 9 项授权权利要求的立体保护结构",
                size=12.5, bold=True, color=C_WHITE)

    tiers = [
        (2.24, C_SYSU_DARK, C_MINT_BG, "第一层 · 核心方法独权（权 1）",
         "Half-Bank 存储块粒度 + DAR 面积归一化（DA%、FBc%）+ 关联系数溯源主流程。"),
        (3.40, C_SYSU_MID, C_WHITE, "第二层 · 递进从权防线（权 2 – 6）",
         "权 2–3：失效位元阈值剔除异常块；权 4：结构层制程映射；权 5：环境粒子分析；权 6：DCR + 3σ 清洗异常判定。"),
        (4.66, C_BLUE_ACC, C_BLUE_BG, "第三层 · 全载体外延保护（权 7 – 9）",
         "权 7：六模块溯源装置（同步含 DAR 限定）；权 8：电子设备；权 9：计算机可读存储介质。"),
    ]
    for ty, accent, bgc, ttitle, tdesc in tiers:
        th = 1.02 if "第二层" not in ttitle else 1.12
        add_rect(s6, 7.04, ty, 5.52, th, fill=bgc, line_color=C_BORDER, line_pt=0.9, rounded=True, radius=0.06)
        add_rect(s6, 7.04, ty + 0.10, 0.09, th - 0.20, fill=accent)
        add_textbox(s6, 7.24, ty + 0.06, 5.20, 0.30, ttitle, size=12.0, bold=True, color=accent)
        add_textbox(s6, 7.24, ty + 0.38, 5.20, th - 0.44, tdesc, size=11.0, bold=False, color=C_TEXT_BODY, valign=MSO_ANCHOR.TOP, line_sp=1.22)

    add_rect(s6, 0.55, 6.00, 12.23, 0.98, fill=C_MINT_BG, line_color=C_BORDER, line_pt=1.0, rounded=True, radius=0.05)
    add_rect(s6, 0.55, 6.00, 0.14, 0.98, fill=C_SYSU_DARK)
    add_rich_bullets(s6, 0.84, 6.07, 11.75, 0.84, [
        [("综合评价：", True, C_SYSU_DARK),
         ("方法轻量直观、无需复杂黑箱模型即可高效落地 DRAM 产线；局限在于关联阈值（0.5）与 3σ 基线仍需结合产线历史经验标定。", False, C_TEXT_BODY)],
        [("规范细读提示：", True, C_AMBER_ACC),
         ("原说明书中仍存在少量笔误（如 [0056] 段将图 2 误写为“图 1”、漏印“FBc%>0”中的 0，图 5 拼写为 data_piont），提示我们在专利撰写中务必严把终稿校对关。", False, C_TEXT_BODY)],
    ], font_size=11.0, line_sp=1.22, space_after=4, valign=MSO_ANCHOR.MIDDLE)
    set_notes(s6, SCRIPTS[5])

    # SLIDE 7: 致谢
    s7 = prs.slides[6]
    for sh in list(s7.shapes)[5:]:
        remove_shape(sh)
    s7.shapes[0].left = Inches(2.55)
    s7.shapes[0].top  = Inches(6.10)
    s7.shapes[1].left = Inches(5.65)
    s7.shapes[1].top  = Inches(6.10)

    add_textbox(s7, 1.20, 2.82, 10.93, 1.06,
                "感谢聆听 · 敬请批评指正",
                size=38, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_textbox(s7, 1.20, 4.02, 10.93, 0.48,
                "中国授权发明专利 CN114169286B  ·  长鑫存储技术有限公司",
                size=16.5, bold=False, color=C_GOLD_LIGHT, align=PP_ALIGN.CENTER)
    add_textbox(s7, 2.50, 4.66, 8.33, 0.45,
                "中山大学集成电路学院  |  Group 30",
                size=17, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_textbox(s7, 3.16, 6.13, 2.35, 0.45,
                "主讲人：张彬",
                size=15.5, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.LEFT)
    add_textbox(s7, 6.26, 6.13, 5.40, 0.45,
                "组员：曾庆鸿   曾政豪   曾婷   张彬",
                size=15.5, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.LEFT)
    set_notes(s7, SCRIPTS[6])

    prs.save(str(OUT_PPTX))
    print(f"SAVED PPTX: {OUT_PPTX} ({OUT_PPTX.stat().st_size} bytes)")

    sec_names = ["封面", "01 专利与痛点", "02 整体流程", "03 关联与抗噪", "04 双路溯源", "05 权要与评价", "致谢"]
    timings   = ["0:00 – 0:20", "0:20 – 1:05", "1:05 – 1:47", "1:47 – 2:37", "2:37 – 3:17", "3:17 – 4:03", "4:03 – 4:13"]
    total_chars = sum(len(s.replace("\n", "")) for s in SCRIPTS)
    md_lines = [
        "# CN114169286B 专利汇报演讲稿（5 分钟以内）",
        "",
        "- **专利名称**：晶圆缺陷的溯源方法、装置、电子设备及计算机可读介质（`CN114169286B`，长鑫存储，2026-02-13 授权）",
        "- **汇报小组**：Group 30（组员：曾庆鸿、曾政豪、曾婷、张彬）",
        "- **主讲人**：张彬",
        f"- **总字数**：约 **{total_chars} 字**（按正常舒缓语速 220–240 字/分钟，预计 **4 分 10 秒 – 4 分 35 秒**，稳控在 5 分钟以内）",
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
