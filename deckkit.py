"""deckkit — 用代码生成、渲染并质检可编辑的 PowerPoint。

设计目标只有三个：

1. **原生可编辑**：输出的是真正的 DrawingML 形状与文本，不是图片拼贴，拿到手还能改。
2. **不靠目测**：文字按真实字体度量预估换行与高度，字号自动收缩到不溢出。
3. **可交付前自检**：`qa()` 报出越界与文字溢出，渲染成 PNG 后再看一遍真图。

依赖：python-pptx、Pillow。渲染（PPTX→PDF/PNG）需要 LibreOffice 与 poppler，见 bin/。
"""
from __future__ import annotations

import argparse
import sys
from dataclasses import dataclass
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

__version__ = "0.1.0"

# ---------------------------------------------------------------- 文本度量
# 度量引擎与全部可调参数（REF_PX / LINE_FACTOR / CJK_BREAK_AFTER）在
# measure.py。这里重新导出，保持 `dk.text_height_in` 等既有 API 不变。
from measure import (  # noqa: F401
    CJK_BREAK_AFTER, FONT_STACKS, LINE_FACTOR, REF_PX,
    fit_size, resolve_font, text_height_in, text_width_in, wrap_lines,
)


# ---------------------------------------------------------------- 建稿

def new_deck(width_in: float = 13.333, height_in: float = 7.5) -> Presentation:
    """新建一份 16:9（默认）演示文稿。"""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(width_in), Inches(height_in)
    return prs


def add_slide(prs: Presentation, background: str | None = None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # 空白版式
    if background:
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor.from_string(background)
    return slide


def set_font(run, name: str = "Noto Sans CJK SC", size: float | None = None,
             bold: bool | None = None, color=None, italic: bool | None = None) -> None:
    """同时写 latin / ea / cs 三个 typeface。

    python-pptx 的 `run.font.name` 只写 <a:latin>，中文会回退到主题的东亚字体
    （Windows 上通常是宋体），所以必须补 <a:ea>，顺便把 <a:cs> 也写一致。
    """
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color) if isinstance(color, str) else color
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if size is not None:
        run.font.size = Pt(size)
    run.font.name = name
    rPr = run.font._rPr
    latin = rPr.find(qn("a:latin"))
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            if tag == "a:ea":
                latin.addnext(el)
            else:
                rPr.find(qn("a:ea")).addnext(el)
        el.set("typeface", name)


def style_paragraph(p, align=PP_ALIGN.LEFT, space_before: float = 0,
                    space_after: float = 0, line_spacing: float = 1.0) -> None:
    p.alignment = align
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    p.line_spacing = line_spacing


def add_text(slide, text: str, x: float, y: float, w: float, h: float, *,
             size: float = 18, font: str = "Noto Sans CJK SC", bold: bool = False,
             color: str = "1A1A1A", align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
             line_spacing: float = 1.0, margins: tuple = (0.1, 0.05, 0.1, 0.05),
             autofit: bool = True, min_size: float = 10):
    """添加文本框；autofit=True 时按真实字体度量自动缩字号，保证不溢出。"""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    ml, mt, mr, mb = margins
    tf.margin_left, tf.margin_top = Inches(ml), Inches(mt)
    tf.margin_right, tf.margin_bottom = Inches(mr), Inches(mb)
    tf.vertical_anchor = anchor

    if autofit:
        size = fit_size(text, w - ml - mr, h - mt - mb, size, min_size, font, bold, line_spacing)

    for i, line in enumerate(str(text).split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        style_paragraph(p, align=align, line_spacing=line_spacing)
        run = p.add_run()
        run.text = line
        set_font(run, font, size, bold, color)
    return box


def add_bullets(slide, items: list[str], x: float, y: float, w: float, h: float, *,
                size: float = 18, font: str = "Noto Sans CJK SC", color: str = "333333",
                bullet_color: str | None = None, gap: float = 10, line_spacing: float = 1.0,
                autofit: bool = True, min_size: float = 10):
    """项目符号列表，带悬挂缩进（换行后与正文左缘对齐），支持自动缩字号。"""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.margin_left = tf.margin_right = Inches(0.1)
    tf.margin_top = tf.margin_bottom = Inches(0.05)
    tf.vertical_anchor = MSO_ANCHOR.TOP

    if autofit:
        while size > min_size:
            need = sum(text_height_in("• " + t, w - 0.2, size, font, False, line_spacing) for t in items)
            need += gap / 72.0 * max(0, len(items) - 1)
            if need <= h - 0.1:
                break
            size -= 1

    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        style_paragraph(p, line_spacing=line_spacing, space_before=0 if i == 0 else gap)
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(int(0.26 * 914400)))
        pPr.set("indent", str(int(-0.26 * 914400)))
        r1 = p.add_run()
        r1.text = "• "
        set_font(r1, font, size, True, bullet_color or color)
        r2 = p.add_run()
        r2.text = item
        set_font(r2, font, size, False, color)
    return box


def add_table(slide, data, x: float, y: float, w: float, h: float, *,
              size: float = 14, font: str = "Noto Sans CJK SC",
              header_fill: str = "0F6E5C", header_color: str = "FFFFFF",
              body_color: str = "1B1B1F", band_fill: str | None = "F4F2ED",
              body_fill: str = "FFFFFF",
              col_widths: list | None = None, first_col_bold: bool = False):
    """添加表格并套用统一的浅色样式（关掉 Office 默认的蓝色条纹主题）。"""
    rows, cols = len(data), len(data[0])
    shape = slide.shapes.add_table(rows, cols, Inches(x), Inches(y), Inches(w), Inches(h))
    table = shape.table
    tblPr = shape._element.graphic.graphicData.tbl.tblPr
    tblPr.set("bandRow", "0")
    tblPr.set("firstRow", "1")
    tblPr.set("firstCol", "0")

    if col_widths:
        for c, cw in enumerate(col_widths):
            table.columns[c].width = Inches(cw)

    for r, row in enumerate(data):
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.text = ""
            cell.margin_left = cell.margin_right = Inches(0.1)
            cell.margin_top = cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            run = p.add_run()
            run.text = str(val)
            is_head = (r == 0)
            set_font(run, font, size, bold=is_head or (first_col_bold and c == 0),
                     color=header_color if is_head else body_color)
            cell.fill.solid()
            if is_head:
                cell.fill.fore_color.rgb = RGBColor.from_string(header_fill)
            elif band_fill and r % 2 == 0:
                cell.fill.fore_color.rgb = RGBColor.from_string(band_fill)
            else:
                cell.fill.fore_color.rgb = RGBColor.from_string(body_fill)
    return shape


def add_bar(slide, x: float, y: float, w: float, h: float, color: str):
    """纯色矩形：色条、分隔线、色块。"""
    from pptx.enum.shapes import MSO_SHAPE
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = RGBColor.from_string(color)
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def add_picture(slide, path: str, x: float, y: float, w: float, h: float, mode: str = "cover"):
    """插图。mode='cover' 按短边裁切填满（不变形），'contain' 完整放入。"""
    from PIL import Image
    with Image.open(path) as im:
        iw, ih = im.size
    box_ratio, img_ratio = w / h, iw / ih
    pic = slide.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(w), Inches(h))
    if mode == "cover" and abs(box_ratio - img_ratio) > 1e-3:
        if img_ratio > box_ratio:          # 图更宽：裁左右
            crop = (1 - box_ratio / img_ratio) / 2
            pic.crop_left = pic.crop_right = crop
        else:                               # 图更高：裁上下
            crop = (1 - img_ratio / box_ratio) / 2
            pic.crop_top = pic.crop_bottom = crop
    return pic


# ---------------------------------------------------------------- 质检

@dataclass
class Issue:
    slide: int
    kind: str
    detail: str

    def __str__(self) -> str:
        return f"第 {self.slide} 页 [{self.kind}] {self.detail}"


def _paragraph_size(p) -> float:
    sizes = [r.font.size.pt for r in p.runs if r.font.size is not None]
    return max(sizes) if sizes else 18.0


def iter_runs(shape):
    """遍历形状里的所有 run，包含表格单元格里的文字。"""
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                for p in cell.text_frame.paragraphs:
                    for r in p.runs:
                        yield r
    elif shape.has_text_frame:
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                yield r


def slide_text(shape) -> str:
    if getattr(shape, "has_table", False) and shape.has_table:
        return "".join(c.text for row in shape.table.rows for c in row.cells)
    return shape.text_frame.text if shape.has_text_frame else ""


def qa(path, tol_in: float = 0.02, min_pt: float | None = None,
       max_chars: int | None = None, footer_top: float | None = None) -> list[Issue]:
    """检查越界、文字溢出、字号过小、压页脚与整页字数。

    min_pt: 最小字号，低于它的 run 会被报出来（投影场景通常要求 ≥24）。
    max_chars: 单页字符上限，超过说明这一页塞太满。
    footer_top: 页脚上沿（英寸）。正文形状越过它就会压住页脚，
        说明这一页排满了——投影上看着脏，该删字或拆页。
    """
    prs = Presentation(str(path))
    W, H = prs.slide_width / 914400, prs.slide_height / 914400
    issues: list[Issue] = []
    for idx, slide in enumerate(prs.slides, 1):
        total = 0
        for shp in slide.shapes:
            total += len(slide_text(shp).strip())

            if shp.left is None:
                continue
            x, y = shp.left / 914400, shp.top / 914400
            w, h = (shp.width or 0) / 914400, (shp.height or 0) / 914400
            if x < -tol_in or y < -tol_in or x + w > W + tol_in or y + h > H + tol_in:
                issues.append(Issue(idx, "越界", f"形状 {shp.shape_id} 超出画布 ({x:.2f},{y:.2f},{w:.2f}x{h:.2f})"))

            # 压页脚：正文块的下沿伸进页脚带，投影时会和页脚叠在一起
            if footer_top and y < footer_top - 0.02 and y + h > footer_top:
                txt = slide_text(shp).strip()[:16]
                issues.append(Issue(idx, "压页脚",
                                    f"「{txt}…」下沿 {y + h:.2f}in，压到页脚（{footer_top:.2f}in）"))

            if min_pt:
                small = [r.font.size.pt for r in iter_runs(shp)
                         if r.font.size is not None and r.font.size.pt < min_pt]
                if small:
                    txt = slide_text(shp).strip()[:16]
                    issues.append(Issue(idx, "字号过小",
                                        f"「{txt}…」有 {len(small)} 处 {min(small):.0f}pt，低于 {min_pt:.0f}pt"))

            # 表格：逐格检查文字是否放得下（表格不参与文本框溢出逻辑）
            if getattr(shp, "has_table", False) and shp.has_table:
                tb = shp.table
                widths = [c.width / 914400 for c in tb.columns]
                row_hs = [r.height / 914400 for r in tb.rows]
                for ri, row in enumerate(tb.rows):
                    for ci, cell in enumerate(row.cells):
                        txt = cell.text.strip()
                        if not txt:
                            continue
                        size = max((r.font.size.pt for p_ in cell.text_frame.paragraphs
                                    for r in p_.runs if r.font.size), default=18.0)
                        avail_w = widths[ci] - (cell.margin_left + cell.margin_right) / 914400
                        avail_h = row_hs[ri] - (cell.margin_top + cell.margin_bottom) / 914400
                        need = text_height_in(txt, avail_w, size, "Noto Sans CJK SC")
                        if need > avail_h + 0.02:
                            issues.append(Issue(idx, "表格溢出",
                                                f"第 {ri + 1} 行第 {ci + 1} 列「{txt[:12]}…」需要 {need:.2f}in，行高 {avail_h:.2f}in"))
                continue

            if not shp.has_text_frame or not shp.text_frame.text.strip():
                continue
            tf = shp.text_frame
            inner_w = w - (tf.margin_left + tf.margin_right) / 914400
            inner_h = h - (tf.margin_top + tf.margin_bottom) / 914400
            needed = 0.0
            for p in tf.paragraphs:
                text = "".join(r.text for r in p.runs)
                if not text:
                    continue
                size = _paragraph_size(p)
                ls = p.line_spacing if isinstance(p.line_spacing, float) else 1.0
                needed += text_height_in(text, inner_w, size, "Noto Sans CJK SC", False, ls)
                if p.space_before is not None:
                    needed += p.space_before.pt / 72.0
                if p.space_after is not None:
                    needed += p.space_after.pt / 72.0
            if needed > inner_h + 0.02:
                issues.append(Issue(idx, "文字溢出",
                                    f"形状 {shp.shape_id}「{tf.text[:18]}…」需要 {needed:.2f}in 高，实际 {inner_h:.2f}in"))

        if max_chars and total > max_chars:
            issues.append(Issue(idx, "文字过密", f"整页 {total} 字，超过上限 {max_chars} 字，大屏上会看不清"))
    return issues


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="deckkit", description="PPTX 版面质检：越界与文字溢出")
    ap.add_argument("file", help="要检查的 .pptx")
    ap.add_argument("--tol", type=float, default=0.02, help="越界容差（英寸），默认 0.02")
    ap.add_argument("--min-pt", type=float, default=None, help="最小字号，例如 24")
    ap.add_argument("--max-chars", type=int, default=None, help="单页字符上限")
    ap.add_argument("--footer-top", type=float, default=None, help="页脚上沿（英寸），正文越过即「压页脚」")
    args = ap.parse_args(argv)
    issues = qa(args.file, args.tol, args.min_pt, args.max_chars, args.footer_top)
    if not issues:
        print(f"PASS  {args.file} 未发现越界或文字溢出")
        return 0
    for i in issues:
        print("FAIL", i)
    print(f"\n共 {len(issues)} 个问题")
    return 1


if __name__ == "__main__":
    sys.exit(main())
