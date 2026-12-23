"""从官方公开说明书 PDF 按 300 DPI 提取并裁剪 7 张说明书附图（图 4 自动顺时针摆正）。"""

import shutil
import subprocess
from pathlib import Path
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
PDF_PATH = ROOT / "CN114169286A_晶圆缺陷的溯源方法_长鑫存储.pdf"
FIG_DIR = ROOT / "附图提取"
TMP_DIR = ROOT / "build" / "figs_300"


def auto_crop(img: Image.Image, pad: int = 30, thresh: int = 245) -> Image.Image:
    gray = img.convert("L")
    w, h = gray.size
    mask = gray.point(lambda p: 255 if p < thresh else 0)
    bbox = mask.getbbox()
    if not bbox:
        return img
    x0, y0, x1, y1 = bbox
    return img.crop((max(0, x0 - pad), max(0, y0 - pad), min(w, x1 + pad), min(h, y1 + pad)))


def crop_region(
    img_path: Path,
    top_frac: float = 0.075,
    bot_frac: float = 0.90,
    left_frac: float = 0.04,
    right_frac: float = 0.96,
    rotate_cw: bool = False,
) -> Image.Image:
    with Image.open(img_path) as im:
        w, h = im.size
        sub = im.crop((int(w * left_frac), int(h * top_frac), int(w * right_frac), int(h * bot_frac)))
        sub = auto_crop(sub, pad=36)
        if rotate_cw:
            sub = sub.rotate(-90, expand=True)
        return sub.copy()


def main() -> None:
    if not PDF_PATH.exists():
        raise FileNotFoundError(f"未找到专利原文 PDF：{PDF_PATH}")
    if shutil.which("pdftoppm") is None:
        raise EnvironmentError("未检测到 pdftoppm，请先安装 Poppler 并加入 PATH。")

    FIG_DIR.mkdir(parents=True, exist_ok=True)
    TMP_DIR.mkdir(parents=True, exist_ok=True)

    subprocess.run(
        ["pdftoppm", "-png", "-r", "300", "-f", "14", "-l", "19", str(PDF_PATH), str(TMP_DIR / "p")],
        check=True,
    )

    # 第 14 页：图 1
    crop_region(TMP_DIR / "p-14.png", top_frac=0.075, bot_frac=0.62).save(FIG_DIR / "图1_溯源方法流程图.png")
    # 第 15 页：图 2（上）、图 3（下）
    crop_region(TMP_DIR / "p-15.png", top_frac=0.072, bot_frac=0.455).save(FIG_DIR / "图2_晶圆示意图.png")
    crop_region(TMP_DIR / "p-15.png", top_frac=0.465, bot_frac=0.885).save(FIG_DIR / "图3_芯片Bank与存储块示意图.png")
    # 第 16 页：图 4（原件横印，去掉底部“图4”字样后顺时针摆正）
    crop_region(TMP_DIR / "p-16.png", top_frac=0.075, bot_frac=0.855, rotate_cw=True).save(
        FIG_DIR / "图4_关联分析与阈值过滤示意图_已摆正.png"
    )
    # 第 17 页：图 5
    crop_region(TMP_DIR / "p-17.png", top_frac=0.075, bot_frac=0.68).save(FIG_DIR / "图5_工程数据流流程图.png")
    # 第 18 页：图 6
    crop_region(TMP_DIR / "p-18.png", top_frac=0.075, bot_frac=0.56).save(FIG_DIR / "图6_溯源装置框图.png")
    # 第 19 页：图 7
    crop_region(TMP_DIR / "p-19.png", top_frac=0.075, bot_frac=0.52).save(FIG_DIR / "图7_电子设备计算机系统框图.png")

    print(f"已提取 7 张高清附图至：{FIG_DIR}")
    for f in sorted(FIG_DIR.glob("*.png")):
        with Image.open(f) as im:
            print(f"  {f.name}: {im.size[0]}x{im.size[1]} ({f.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
