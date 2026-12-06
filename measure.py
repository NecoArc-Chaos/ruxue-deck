"""measure — 文本度量引擎（从 deckkit 抽出的可调参数层）。

为什么单独成模块：deckkit 的职责是「生成可编辑 PPTX + 质检」，
而"一段中文在这个宽度下要占多高、会折几行"依赖三个可调参数：

  * REF_PX        字体光栅化参考尺寸（度量比例基准）
  * LINE_FACTOR   单倍行高的保守估计（CJK 实际行高约 1.16em，
                  我们用 1.22 留投影余量；偏小会预测「不溢出、
                  实际溢出」，偏大则排版过松）
  * CJK_BREAK_AFTER 允许在这些字符后断行的字符集（模拟 PPT 换行）

三者都可以用环境变量覆盖，便于对照真机渲染结果校准：

  DECK_REF_PX        默认 100
  DECK_LINE_FACTOR   默认 1.22
  DECK_CJK_BREAK_AFTER 默认「，。、；：？！）】》”’%」

tests/test_measure_regression.py 会对照 LibreOffice 真机渲染的
像素高度回归校验这三个参数（缺渲染工具链时自动 skip）。
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
from pathlib import Path

from PIL import ImageFont

# ---------------------------------------------------------------- 可调参数

REF_PX = int(os.environ.get("DECK_REF_PX", "100"))
LINE_FACTOR = float(os.environ.get("DECK_LINE_FACTOR", "1.22"))
CJK_BREAK_AFTER = os.environ.get(
    "DECK_CJK_BREAK_AFTER", "，。、；：？！）】》”’%")

# ---------------------------------------------------------------- 字体解析

# 每个角色按优先级尝试；实际字形由系统里能装到的那个决定。
FONT_STACKS = {
    "sans": ["Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Micro Hei",
             "Microsoft YaHei", "PingFang SC", "Heiti SC", "DejaVu Sans"],
    "serif": ["Noto Serif CJK SC", "Source Han Serif SC", "Songti SC",
              "SimSun", "DejaVu Serif"],
    "latin": ["Liberation Sans", "Arial", "Helvetica", "DejaVu Sans"],
}

_fc_cache: dict = {}
_font_cache: dict = {}
_warned: set = set()


def _fc_match(family: str) -> str | None:
    """用 fontconfig 找字体文件；找不到或没装 fc-match 时返回 None。"""
    if family in _fc_cache:
        return _fc_cache[family]
    path = None
    if shutil.which("fc-match"):
        try:
            out = subprocess.run(["fc-match", "-f", "%{file}", family],
                                 capture_output=True, text=True, timeout=5).stdout.strip()
            if out and Path(out).exists():
                path = out
        except Exception:
            pass
    _fc_cache[family] = path
    return path


def _face_index(path: str, family: str) -> int:
    """在 .ttc 里挑出名字匹配的那一面；不匹配则回退到第 0 面。"""
    try:
        for i in range(10):
            name = ImageFont.truetype(path, 12, index=i).getname()[0]
            if name == family:
                return i
    except Exception:
        pass
    return 0


def resolve_font(kind: str = "sans", bold: bool = False) -> tuple[str, str]:
    """返回 (字体文件, 家族名)。顺序：环境变量 → 候选栈 → fc-match 兜底。"""
    env = os.environ.get("PPTX_FONT_FILE")
    if env and Path(env).exists():
        return env, Path(env).stem

    for family in FONT_STACKS.get(kind, FONT_STACKS["sans"]):
        path = _fc_match(family)
        if path and path.endswith((".ttc", ".ttf", ".otf")):
            # fc-match 对粗体只返回常规面时，尝试同目录的 Bold 文件
            if bold and "Bold" not in path:
                cand = path.replace("Regular", "Bold")
                if Path(cand).exists():
                    path = cand
            return path, family
    if "no-font" not in _warned:
        _warned.add("no-font")
        print("警告：未找到 CJK 字体，中文将按 fallback 字体度量，结果可能偏小。"
              "请安装 fonts-noto-cjk 或设置 PPTX_FONT_FILE。", file=sys.stderr)
    return "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "DejaVu Sans"


def _measure_font(name: str, bold: bool) -> ImageFont.FreeTypeFont:
    key = (name, bold, REF_PX)
    if key in _font_cache:
        return _font_cache[key]
    # 先按名字精确找，找不到再走候选栈
    for kind in ("sans", "serif", "latin"):
        for family in FONT_STACKS[kind]:
            if family == name:
                path = _fc_match(family)
                if path:
                    _font_cache[key] = ImageFont.truetype(path, REF_PX, index=_face_index(path, family))
                    return _font_cache[key]
    path, fam = resolve_font("sans", bold)
    _font_cache[key] = ImageFont.truetype(path, REF_PX, index=_face_index(path, fam))
    return _font_cache[key]


# ---------------------------------------------------------------- 文本度量

def _tokens(text: str) -> list[str]:
    """按 CJK 逐字、拉丁按词切分，避免中文被当成一个不可断的长词。"""
    out: list[str] = []
    buf = ""
    for ch in text:
        if ch == " ":
            if buf:
                out.append(buf)
                buf = ""
            out.append(" ")
        elif ord(ch) > 0x2E80 or ch in CJK_BREAK_AFTER:
            if buf:
                out.append(buf)
                buf = ""
            out.append(ch)
        else:
            buf += ch
    if buf:
        out.append(buf)
    return out


def text_width_in(text: str, size_pt: float, font: str = "Noto Sans CJK SC", bold: bool = False) -> float:
    """文本宽度（英寸）。含换行时取最宽的一行。"""
    f = _measure_font(font, bold)
    return max((f.getlength(line) for line in str(text).split("\n")), default=0) / REF_PX * size_pt / 72.0


def wrap_lines(text: str, width_in: float, size_pt: float,
               font: str = "Noto Sans CJK SC", bold: bool = False) -> list[str]:
    """模拟 PowerPoint 的自动换行，返回每行文本。"""
    if not text:
        return [""]
    if "\n" in text:                      # 显式换行：逐行排，不要把换行符喂给字体引擎
        out: list[str] = []
        for part in text.split("\n"):
            out.extend(wrap_lines(part, width_in, size_pt, font, bold))
        return out
    limit = width_in * 72.0 / size_pt * REF_PX
    f = _measure_font(font, bold)
    lines: list[str] = []
    cur = ""
    for tok in _tokens(text):
        cand = cur + tok
        if f.getlength(cand) <= limit or not cur.strip():
            if f.getlength(cand) > limit and not cur.strip():
                piece = ""            # 单个超长 token（长英文词 / URL）：按字符硬切
                for ch in tok:
                    if f.getlength(piece + ch) > limit and piece:
                        lines.append(piece)
                        piece = ch
                    else:
                        piece += ch
                cur = piece
            else:
                cur = cand
        else:
            lines.append(cur.rstrip())
            cur = tok.lstrip()
    lines.append(cur.rstrip())
    return lines


def text_height_in(text: str, width_in: float, size_pt: float,
                   font: str = "Noto Sans CJK SC", bold: bool = False,
                   line_spacing: float = 1.0) -> float:
    n = len(wrap_lines(text, width_in, size_pt, font, bold))
    return n * size_pt * LINE_FACTOR * line_spacing / 72.0


def fit_size(text: str, width_in: float, height_in: float, max_pt: float, min_pt: float = 10,
             font: str = "Noto Sans CJK SC", bold: bool = False, line_spacing: float = 1.0) -> float:
    """返回在给定框内不溢出的最大字号（整数 pt）。"""
    size = int(max_pt)
    while size > min_pt:
        if text_height_in(text, width_in, size, font, bold, line_spacing) <= height_in:
            return size
        size -= 1
    return min_pt
