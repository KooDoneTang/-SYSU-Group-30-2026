"""将汇报 PPT 每页与其备注栏演讲词生成 14 页“一页 PPT + 一页演讲稿”交替排版 PDF。

依赖环境：Windows + Microsoft PowerPoint（COM 自动化导出高清 PNG 与矢量 PDF）。
"""

import shutil
import subprocess
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml

ROOT       = Path(__file__).resolve().parent.parent
SRC_PPTX   = ROOT / "CN114169286B_晶圆缺陷溯源_Group30.pptx"
BUILD_DIR  = ROOT / "build"
PNG_DIR    = BUILD_DIR / "slides_png"
INTER_PPTX = BUILD_DIR / "interleaved_14.pptx"
OUT_PDF    = ROOT / "CN114169286B_Group30_张彬_PPT与演讲稿交替版.pdf"

C_BG        = RGBColor(0xF5, 0xF7, 0xF5)
C_SYSU_DARK = RGBColor(0x01, 0x47, 0x23)
C_SYSU_LEAF = RGBColor(0x6E, 0xA8, 0x2E)
C_MINT_TEXT = RGBColor(0xD7, 0xF5, 0xE2)
C_WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
C_TEXT_DARK = RGBColor(0x22, 0x22, 0x22)
C_MUTED     = RGBColor(0x6E, 0x6E, 0x6E)
C_BORDER    = RGBColor(0xD3, 0xDF, 0xD7)
FONT_CN     = "微软雅黑"

SECTION_NAMES = [
    "封面",
    "01 专利与痛点",
    "02 整体流程",
    "03 关联与抗噪",
    "04 双路溯源",
    "05 权要与评价",
    "致谢",
]

TIMING_HINTS = [
    "约 0:22",
    "约 0:45",
    "约 0:48",
    "约 0:46",
    "约 0:50",
    "约 0:50",
    "约 0:09",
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


def add_rect(slide, x, y, w, h, fill=C_WHITE, line_color=None, line_pt=1.0, rounded=False):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        sh.adjustments[0] = 0.03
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


def add_textbox(slide, x, y, w, h, text, size, bold=False, color=C_TEXT_DARK,
                align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, margin=0.02):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin)
    tf.margin_bottom = Inches(margin)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    set_font(r, size, bold=bold, color=color)
    return tb


def export_slides_png_via_ppt(src_pptx: Path, out_dir: Path) -> None:
    if out_dir.exists():
        shutil.rmtree(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    ps = (
        f'$ppt = New-Object -ComObject PowerPoint.Application; '
        f'try {{ '
        f'$pres = $ppt.Presentations.Open("{src_pptx}", $true, $false, $false); '
        f'for ($i = 1; $i -le $pres.Slides.Count; $i++) {{ '
        f'$pres.Slides.Item($i).Export("{out_dir}\\slide_$i.png", "PNG", 2400, 1350) '
        f'}}; '
        f'$pres.Close() '
        f'}} finally {{ '
        f'$ppt.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null '
        f'}}'
    )
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)


def export_pdf_via_ppt(src_pptx: Path, out_pdf: Path) -> None:
    ps = (
        f'$ppt = New-Object -ComObject PowerPoint.Application; '
        f'try {{ '
        f'$pres = $ppt.Presentations.Open("{src_pptx}", $true, $false, $false); '
        f'$pres.SaveAs("{out_pdf}", 32); '
        f'$pres.Close() '
        f'}} finally {{ '
        f'$ppt.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null '
        f'}}'
    )
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)


def build_interleaved_deck(src_pptx: Path, png_dir: Path, out_pptx: Path) -> None:
    src = Presentation(str(src_pptx))
    notes_list = []
    for sl in src.slides:
        raw = sl.notes_slide.notes_text_frame.text.strip() if (sl.has_notes_slide and sl.notes_slide.notes_text_frame) else ""
        notes_list.append(raw)

    out = Presentation()
    out.slide_width = Inches(13.333333)
    out.slide_height = Inches(7.5)
    out.core_properties.author = "Group 30 (张彬)"
    out.core_properties.title = "CN114169286B 专利汇报 PPT 与演讲稿交替版（Group 30 · 主讲：张彬）"
    blank_layout = out.slide_layouts[6]

    total = len(notes_list)
    for idx, note_txt in enumerate(notes_list):
        slide_num = idx + 1
        sec_name = SECTION_NAMES[idx] if idx < len(SECTION_NAMES) else f"第 {slide_num} 页"
        t_hint = TIMING_HINTS[idx] if idx < len(TIMING_HINTS) else ""
        png_path = png_dir / f"slide_{slide_num}.png"
        if not png_path.exists():
            raise FileNotFoundError(f"缺少渲染图：{png_path}")

        # 奇数页：高清 PPT 原图
        s_ppt = out.slides.add_slide(blank_layout)
        s_ppt.shapes.add_picture(str(png_path), Inches(0), Inches(0), width=out.slide_width, height=out.slide_height)

        # 偶数页：演讲稿排版页
        s_txt = out.slides.add_slide(blank_layout)
        s_txt.background.fill.solid()
        s_txt.background.fill.fore_color.rgb = C_BG

        add_rect(s_txt, 0.0, 0.0, 13.3333, 0.86, fill=C_SYSU_DARK)
        add_rect(s_txt, 0.0, 0.86, 13.3333, 0.06, fill=C_SYSU_LEAF)
        label_suffix = f"{sec_name} · {t_hint}" if t_hint else sec_name
        add_textbox(
            s_txt, 0.60, 0.14, 8.80, 0.58,
            f"演讲稿  ·  对应第 {slide_num} / {total} 页 PPT（{label_suffix}）",
            size=19.0, bold=True, color=C_WHITE, align=PP_ALIGN.LEFT,
        )
        add_textbox(
            s_txt, 9.40, 0.16, 3.33, 0.54,
            "Group 30  ·  主讲：张彬",
            size=14.0, bold=True, color=C_MINT_TEXT, align=PP_ALIGN.RIGHT,
        )

        add_rect(s_txt, 0.60, 1.16, 12.13, 5.74, fill=C_WHITE, line_color=C_BORDER, line_pt=1.0, rounded=True)
        add_rect(s_txt, 0.60, 1.32, 0.10, 5.42, fill=C_SYSU_DARK)

        paragraphs = [ln.strip() for ln in note_txt.splitlines() if ln.strip()]
        n_chars = len(note_txt.replace("\n", ""))
        if n_chars <= 80:
            font_sz, l_sp, p_after = 24.0, 1.55, 20
        elif n_chars <= 155:
            font_sz, l_sp, p_after = 21.5, 1.52, 18
        elif n_chars <= 235:
            font_sz, l_sp, p_after = 20.0, 1.48, 16
        elif n_chars <= 295:
            font_sz, l_sp, p_after = 19.0, 1.44, 14
        else:
            font_sz, l_sp, p_after = 17.5, 1.40, 12

        tb = s_txt.shapes.add_textbox(Inches(0.98), Inches(1.34), Inches(11.45), Inches(5.38))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.04)
        tf.margin_right = Inches(0.04)
        tf.margin_top = Inches(0.04)
        tf.margin_bottom = Inches(0.04)

        for p_i, para_txt in enumerate(paragraphs):
            p = tf.paragraphs[0] if p_i == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.LEFT
            p.line_spacing = l_sp
            p.space_after = Pt(p_after if p_i < len(paragraphs) - 1 else 0)
            pPr = p._p.get_or_add_pPr()
            pPr.set("eaLnBrk", "1")
            pPr.set("hangingPunct", "1")
            r = p.add_run()
            r.text = para_txt
            set_font(r, font_sz, bold=False, color=C_TEXT_DARK)

        add_textbox(
            s_txt, 0.60, 7.04, 9.20, 0.34,
            f"CN114169286B（长鑫存储） |  组员：曾庆鸿、曾政豪、曾婷、张彬  |  内容与第 {slide_num} 页 PPT 备注一致",
            size=10.5, bold=False, color=C_MUTED, align=PP_ALIGN.LEFT, margin=0.01,
        )
        add_textbox(
            s_txt, 10.60, 7.04, 2.13, 0.34,
            f"第 {slide_num * 2} / {total * 2} 页",
            size=11.0, bold=True, color=C_SYSU_DARK, align=PP_ALIGN.RIGHT, margin=0.01,
        )
        print(f"Built Slide {slide_num} + Script Page {slide_num * 2} ({n_chars} chars, {font_sz}pt)")

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    out.save(str(out_pptx))


def main() -> None:
    if not SRC_PPTX.exists():
        raise FileNotFoundError(f"未找到源 PPT：{SRC_PPTX}，请先运行 scripts/build_patent_deck.py")
    export_slides_png_via_ppt(SRC_PPTX, PNG_DIR)
    build_interleaved_deck(SRC_PPTX, PNG_DIR, INTER_PPTX)
    export_pdf_via_ppt(INTER_PPTX, OUT_PDF)
    print(f"SAVED PDF: {OUT_PDF} ({OUT_PDF.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
