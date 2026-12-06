"""P2 特征化：锁定纵向结构，防止新增页面类型时悄悄撞页脚 / 漂移。

不依赖 LibreOffice，纯 python：构建 ruxue，读回 PPTX，断言
  * 所有形状都在画布内；
  * 内容页（有标题栏）的朱砂标题线在 HEADER_RULE_Y；
  * 页脚（n / total）在 FOOTER_Y；
  * 除页脚外的任何形状下沿都不越过 FOOTER_TOP（新增版式撞页脚的护栏）。
改了 theme 的纵向节奏常量后，这份快照会立刻暴露输出变化。
"""
import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import build
import deckkit as dk
import theme


def _build_ruxue():
    spec = json.loads((ROOT / "content" / "ruxue.json").read_text(encoding="utf-8"))
    prs = dk.new_deck(theme.W, theme.H)
    theme.render(prs, spec)
    return prs


def _in(v):
    return v / 914400.0


class LayoutCharacterizationTest(unittest.TestCase):
    def test_ruxue_vertical_structure(self):
        prs = _build_ruxue()
        W, H = _in(prs.slide_width), _in(prs.slide_height)
        tol = 0.03

        n_content = 0
        for idx, slide in enumerate(prs.slides, 1):
            shapes = list(slide.shapes)
            # 1) 全部形状在画布内
            for shp in shapes:
                if shp.left is None:
                    continue
                x, y = _in(shp.left), _in(shp.top)
                w, h = _in(shp.width or 0), _in(shp.height or 0)
                self.assertGreaterEqual(x, -tol, f"P{idx} 形状 {shp.shape_id} 左越界")
                self.assertGreaterEqual(y, -tol, f"P{idx} 形状 {shp.shape_id} 上越界")
                self.assertLessEqual(x + w, W + tol, f"P{idx} 形状 {shp.shape_id} 右越界")
                self.assertLessEqual(y + h, H + tol, f"P{idx} 形状 {shp.shape_id} 下越界")

            # 2) 页脚带：所有上沿落在 FOOTER_Y 附近的形状（标题 label + 页码）
            footers = [shp for shp in shapes
                       if shp.has_text_frame and shp.top is not None
                       and abs(_in(shp.top) - theme.FOOTER_Y) <= 0.05]
            # 3) 标题线（HEADER_RULE_Y 处高 ≤0.1in 的细条）：内容页才有
            rules = [shp for shp in shapes
                     if shp.top is not None
                     and _in(shp.height or 0) <= 0.10
                     and abs(_in(shp.top) - theme.HEADER_RULE_Y) <= 0.05]
            is_content = bool(rules)
            if is_content:
                n_content += 1
                self.assertTrue(footers, f"P{idx} 内容页缺页脚")
                for f in footers:
                    self.assertAlmostEqual(_in(f.top), theme.FOOTER_Y, delta=0.05,
                                          msg=f"P{idx} 页脚不在 FOOTER_Y")

            # 4) 页脚带之外的形状，下沿不得越过 FOOTER_TOP（撞页脚护栏）
            for shp in shapes:
                if shp in footers:
                    continue
                if shp.top is None:
                    continue
                bottom = _in(shp.top) + _in(shp.height or 0)
                self.assertLessEqual(bottom, theme.FOOTER_TOP + 0.05,
                                     f"P{idx} 形状 {shp.shape_id} 下沿 {bottom:.2f}in 越过 "
                                     f"FOOTER_TOP={theme.FOOTER_TOP}in（撞页脚）")

        # ruxue 有 1 个封面 + 13 个带标题栏的内容页（末页 rows 也有 header，无 end 页）
        self.assertEqual(n_content, 13, f"内容页数 {n_content} ≠ 13，纵向结构可能变了")

    def test_new_type_footer_guard(self):
        """构造一个故意压到 6.9in 的自定义内容，确认 qa() 的 footer_top 护栏会报压页脚。"""
        import deckkit as dk
        prs = dk.new_deck(theme.W, theme.H)
        s = dk.add_slide(prs)
        # 一个下沿到 6.9in（越过 FOOTER_TOP=6.80）的正文块
        dk.add_text(s, "压页脚探针", 0.95, 5.0, 8.0, 1.9, size=24, color="1C1B19")
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "probe.pptx"
            prs.save(p)
            issues = dk.qa(p, footer_top=theme.FOOTER_TOP)
        self.assertTrue(any(i.kind == "压页脚" for i in issues),
                        "footer_top 护栏失效：压页脚没有被报出来")


if __name__ == "__main__":
    unittest.main()
