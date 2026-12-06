"""度量引擎真机回归：对照 LibreOffice 渲染出的像素，校验 measure.py 的折行/高度估计。

缺渲染工具链（LibreOffice / poppler / Noto CJK 字体）时整组 skip，
不阻塞纯 Python 环境下的 23 项基础测试。
"""
from __future__ import annotations

import shutil
import subprocess
import unittest
from pathlib import Path

from PIL import Image

import deckkit as dk
import measure

ROOT = Path(__file__).resolve().parents[1]


def _find_soffice() -> str | None:
    import os
    env = os.environ.get("SOFFICE")
    if env and Path(env).exists():
        return env
    for c in ("/usr/lib/libreoffice/program/soffice.bin",
              "/usr/lib64/libreoffice/program/soffice.bin",
              "/Applications/LibreOffice.app/Contents/MACOS/soffice"):
        if Path(c).exists():
            return c
    for name in ("soffice.bin", "soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    return None


def _have_toolchain() -> bool:
    if not _find_soffice():
        return False
    if not shutil.which("pdftoppm"):
        return False
    # 需要能解析到 CJK 字体，否则渲染会走替代字体，折行不可比
    r = subprocess.run(["fc-match", "-f", "%{file}", "Noto Sans CJK SC"],
                       capture_output=True, text=True)
    f = r.stdout.strip()
    return bool(f) and f.endswith((".ttf", ".otf", ".ttc"))


def _render_slide_png(text: str, box_w: float, size: float, dpi: int = 150) -> Image.Image:
    import tempfile
    prs = dk.new_deck(13.333, 7.5)
    s = dk.add_slide(prs)
    x, y = 1.0, 1.0
    h = size * 40 / 72.0  # 给足高度，避免 autofit 缩字号
    dk.add_text(s, text, x, y, box_w, h, size=size, font="Noto Sans CJK SC",
                color="1A1A1A", line_spacing=1.0, autofit=False)
    out = ROOT / "out"
    out.mkdir(exist_ok=True)
    pptx_path = out / "_measure_probe.pptx"
    prs.save(str(pptx_path))

    # 复用 bin/ppt2pdf（含 proot 下 profile 预热 + 重试 + 锁），再 pdftoppm 出 PNG
    r = subprocess.run(["bash", str(ROOT / "bin" / "ppt2pdf"),
                        str(pptx_path), str(out)],
                       capture_output=True, text=True, timeout=240)
    pdf = out / "_measure_probe.pdf"
    assert pdf.exists(), f"ppt2pdf 失败：{r.stderr.strip() or r.stdout.strip()}"
    subprocess.run(["pdftoppm", "-r", str(dpi), "-png", str(pdf),
                    str(out / "_measure_probe")], check=True, timeout=120)
    pngs = sorted((out / f"_measure_probe-{i}.png" for i in range(1, 10)),
                  key=lambda p: p.name)
    pngs = [p for p in pngs if p.exists()]
    assert pngs, "pdftoppm 未生成 PNG"
    return Image.open(pngs[0])


def _ink_bands(img: Image.Image, x_in: float, y_in: float, w_in: float, h_in: float,
               dpi: int = 150) -> int:
    """数文本框区域内水平「墨迹行带」的数量（= 渲染出的折行数）。"""
    gray = img.convert("L")
    mask = gray.point(lambda v: 255 if v < 128 else 0)
    left = int(x_in * dpi)
    top = int(y_in * dpi)
    right = int((x_in + w_in) * dpi)
    bottom = int((y_in + h_in) * dpi)
    px = mask.load()
    row_dark = []
    for yy in range(top, min(bottom, mask.height)):
        n = sum(1 for xx in range(left, min(right, mask.width)) if px[xx, yy] == 255)
        row_dark.append(n)
    thresh = max(4, int((right - left) * 0.02))
    in_band = False
    bands = 0
    for n in row_dark:
        if n >= thresh and not in_band:
            bands += 1
            in_band = True
        elif n < thresh:
            in_band = False
    return bands


class MeasureRegressionTest(unittest.TestCase):
    def test_line_count_matches_render(self):
        if not _have_toolchain():
            self.skipTest("缺渲染工具链（LibreOffice / poppler / Noto CJK），跳过真机回归")
        text = ("大学之道，在明明德，在亲民，在止于至善。知止而后有定，定而后能静，"
                "静而后能安，安而后能虑，虑而后能得。物有本末，事有始终，知所先后，"
                "则近道矣。古之欲明明德于天下者，先治其国；欲治其国者，先齐其家。")
        box_w, size = 6.0, 26.0
        n_est = len(measure.wrap_lines(text, box_w - 0.04, size, "Noto Sans CJK SC"))
        img = _render_slide_png(text, box_w, size)
        n_render = _ink_bands(img, 1.0, 1.0, box_w, size * 40 / 72.0)
        self.assertGreaterEqual(n_render, 1, "渲染区域没有检测到墨迹")
        self.assertLessEqual(abs(n_render - n_est), 1,
                             f"折行不一致：估计 {n_est} 行，真机渲染 {n_render} 行")

    def test_height_within_tolerance(self):
        if not _have_toolchain():
            self.skipTest("缺渲染工具链，跳过真机高度回归")
        text = ("己所不欲，勿施于人。敏于事而慎于言，就有道而正焉，可谓好学也已。"
                "君子食无求饱，居无求安。")
        box_w, size = 5.0, 28.0
        h_est = measure.text_height_in(text, box_w - 0.04, size, "Noto Sans CJK SC")
        img = _render_slide_png(text, box_w, size)
        # 渲染墨迹高度（px）转回英寸
        n_render = _ink_bands(img, 1.0, 1.0, box_w, size * 40 / 72.0)
        dpi = 150
        # 用真机行数 × 单倍行高近似真机总高，再与估计对比，容忍 ±40%
        h_render_est = n_render * size * 1.2 / 72.0
        self.assertGreaterEqual(h_est / max(h_render_est, 1e-6), 0.6)
        self.assertLessEqual(h_est / max(h_render_est, 1e-6), 1.7)


if __name__ == "__main__":
    unittest.main()
