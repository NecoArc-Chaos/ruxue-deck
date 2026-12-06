"""回归测试：不需要 LibreOffice，纯 python 可跑。

    python -m unittest discover -s tests -v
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


def load(name):
    return json.loads((ROOT / "content" / name).read_text(encoding="utf-8"))


class ValidateTest(unittest.TestCase):
    def test_template_and_example_are_valid(self):
        build.validate(load("_template.json"))
        build.validate(load("quanxue.json"))

    def test_unknown_type(self):
        with self.assertRaises(build.SpecError):
            build.validate({"slides": [{"type": "timeline"}]})

    def test_missing_field(self):
        with self.assertRaises(build.SpecError):
            build.validate({"slides": [{"type": "hints", "title": "学习提示"}]})

    def test_too_many_hints(self):
        spec = {"slides": [{"type": "hints", "title": "t",
                            "items": [{"point": f"p{i}", "detail": "d"} for i in range(4)]}]}
        with self.assertRaises(build.SpecError):
            build.validate(spec)

    def test_table_column_mismatch(self):
        spec = {"slides": [{"type": "table", "title": "t", "header": ["a", "b"],
                            "rows": [["1", "2", "3"]]}]}
        with self.assertRaises(build.SpecError):
            build.validate(spec)

    def test_empty_slides(self):
        with self.assertRaises(build.SpecError):
            build.validate({"slides": []})


class BuildTest(unittest.TestCase):
    def test_example_builds_and_passes_qa(self):
        spec = load("quanxue.json")
        prs = dk.new_deck(theme.W, theme.H)
        theme.render(prs, spec)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "deck.pptx"
            prs.save(path)
            issues = dk.qa(path, min_pt=theme.MIN_PT, max_chars=theme.MAX_CHARS)
            self.assertEqual([str(i) for i in issues], [])

    def test_all_fonts_at_least_24(self):
        spec = load("quanxue.json")
        prs = dk.new_deck(theme.W, theme.H)
        theme.render(prs, spec)
        sizes = []
        for slide in prs.slides:
            for shp in slide.shapes:
                for run in dk.iter_runs(shp):
                    if run.font.size is not None:
                        sizes.append(run.font.size.pt)
        self.assertTrue(sizes)
        self.assertGreaterEqual(min(sizes), theme.MIN_PT)

    def test_qa_flags_small_font(self):
        prs = dk.new_deck(theme.W, theme.H)
        s = dk.add_slide(prs)
        dk.add_text(s, "小字", 1, 1, 4, 0.6, size=18, autofit=False)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "small.pptx"
            prs.save(path)
            issues = dk.qa(path, min_pt=24)
            self.assertTrue(any(i.kind == "字号过小" for i in issues), issues)

    def test_qa_flags_dense_slide(self):
        prs = dk.new_deck(theme.W, theme.H)
        s = dk.add_slide(prs)
        dk.add_text(s, "字" * 260, 0.9, 1.2, 11.4, 4.5, size=24)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "dense.pptx"
            prs.save(path)
            self.assertTrue(any(i.kind == "文字过密" for i in dk.qa(path, max_chars=220)))

    def test_palette_ink(self):
        spec = dict(load("quanxue.json"), palette="ink")
        prs = dk.new_deck(theme.W, theme.H)
        theme.render(prs, spec)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "ink.pptx"
            prs.save(path)
            self.assertEqual(dk.qa(path, min_pt=theme.MIN_PT), [])

    def test_notes_are_written(self):
        spec = {"slides": [{"type": "cover", "title": "测试", "notes": "备注内容"}]}
        prs = dk.new_deck(theme.W, theme.H)
        theme.render(prs, spec)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "notes.pptx"
            prs.save(path)
            from pptx import Presentation
            slide = Presentation(str(path)).slides[0]
            self.assertTrue(slide.has_notes_slide)
            self.assertEqual(slide.notes_slide.notes_text_frame.text, "备注内容")

    def test_original_marks_require_exact_phrase(self):
        ok = {"slides": [{"type": "original", "title": "原文", "text": "研习中，注意论述之巧。",
                          "marks": [{"phrase": "论述之巧", "label": "巧"}]}]}
        build.validate(ok)
        bad = {"slides": [{"type": "original", "title": "原文", "text": "研习中，注意论述之巧。",
                           "marks": [{"phrase": "论述巧妙", "label": "巧"}]}]}
        with self.assertRaises(build.SpecError):
            build.validate(bad)

    def test_original_renders_with_underline(self):
        spec = {"palette": "ink", "slides": [{
            "type": "original", "title": "课本上是这样写的",
            "text": "研习中，注意这些经典篇章在论述道理方面的巧妙之处；思考作用。",
            "marks": [{"phrase": "注意这些经典篇章在论述道理方面的巧妙之处", "label": "论述之巧"}]}]}
        prs = dk.new_deck(theme.W, theme.H)
        theme.render(prs, spec)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "orig.pptx"
            prs.save(path)
            self.assertEqual([str(i) for i in dk.qa(path, min_pt=theme.MIN_PT)], [])
            from pptx import Presentation
            runs = [r for sh in Presentation(str(path)).slides[0].shapes
                    for r in dk.iter_runs(sh) if r.font.underline]
            self.assertEqual(len(runs), 1)
            self.assertIn("巧妙之处", runs[0].text)

    def test_chain_list_renders(self):
        spec = {"palette": "ink", "slides": [{
            "type": "chain", "layout": "list", "title": "四步",
            "nodes": [{"label": "第一步", "detail": "先设一个场景。"},
                      {"label": "第二步", "detail": "再排掉三种解释。"}],
            "anchor": "先给场景，再排解释。"}]}
        prs = dk.new_deck(theme.W, theme.H)
        theme.render(prs, spec)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "chain.pptx"
            prs.save(path)
            self.assertEqual([str(i) for i in dk.qa(path, min_pt=theme.MIN_PT)], [])

    def test_chain_rejects_too_many_nodes(self):
        spec = {"slides": [{"type": "chain", "title": "t",
                            "nodes": [{"label": f"n{i}"} for i in range(6)]}]}
        with self.assertRaises(build.SpecError):
            build.validate(spec)

    def test_table_row_height_follows_content(self):
        # 单行短文本不该被撑成两行高度；长文本该自己长高，且不超内容区
        spec = {"palette": "ink", "slides": [
            {"type": "table", "title": "短", "header": ["A", "B"],
             "rows": [["甲", "乙"], ["丙", "丁"]]},
            {"type": "table", "title": "长", "header": ["A", "B"],
             "lead": "一句背景说明。",
             "rows": [["很长的文字" * 6, "另一段很长的文字" * 6]]},
        ]}
        prs = dk.new_deck(theme.W, theme.H)
        theme.render(prs, spec)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "tbl.pptx"
            prs.save(path)
            self.assertEqual([str(i) for i in dk.qa(path, min_pt=theme.MIN_PT)], [])

    def test_qa_detects_table_overflow(self):
        # 手动造一个行高过小的表格，qa 应报「表格溢出」
        prs = dk.new_deck(theme.W, theme.H)
        s = dk.add_slide(prs)
        shape = dk.add_table(s, [["表头"], ["很长很长的一段文字，一行绝对放不下，必须报错"]],
                             0.95, 1.8, 5.0, 0.5, size=24)
        shape.table.rows[1].height = dk.Inches(0.4)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "bad-tbl.pptx"
            prs.save(path)
            issues = dk.qa(path, min_pt=theme.MIN_PT)
            self.assertTrue(any(i.kind == "表格溢出" for i in issues), issues)

    def test_unknown_palette(self):
        with self.assertRaises(ValueError):
            theme.palette({"palette": "rainbow"})

    def test_pages_filter_builds_selected_slides(self):
        import os
        with tempfile.TemporaryDirectory() as tmp:
            rc = build.main(["content/ruxue.json", "--pages", "1,2,3,4",
                             "--out", tmp, "--name", "probe4"])
            self.assertEqual(rc, 0)
            from pptx import Presentation
            prs = Presentation(os.path.join(tmp, "probe4.pptx"))
            slides = list(prs.slides)
            self.assertEqual(len(slides), 4)
            # 页脚总数按过滤后的 4 页重算：末页（columns）应有「4 / 4」
            last_text = " ".join(sh.text_frame.text for sh in slides[-1].shapes
                                 if sh.has_text_frame)
            self.assertIn("4 / 4", last_text)

    def test_max_chars_flag_is_wired(self):
        # 上限收紧到 10 字必然报「文字过密」；放宽到 9999 则应通过，说明 --max-chars 确实接线
        with tempfile.TemporaryDirectory() as tmp:
            tight = build.main(["content/ruxue.json", "--max-chars", "10",
                                "--out", tmp, "--name", "tight"])
            self.assertEqual(tight, 1)
            loose = build.main(["content/ruxue.json", "--max-chars", "9999",
                                "--out", tmp, "--name", "loose"])
            self.assertEqual(loose, 0)

    def test_pages_out_of_range_errors(self):
        with tempfile.TemporaryDirectory() as tmp:
            rc = build.main(["content/ruxue.json", "--pages", "1,99",
                             "--out", tmp, "--name", "bad"])
            self.assertEqual(rc, 2)


class MeasureTest(unittest.TestCase):
    def test_multiline_text_does_not_crash(self):
        # 曾经把 "\n" 直接喂给字体引擎，PIL 会抛 raqm_layout() failed
        self.assertGreater(dk.text_width_in("第一行\n第二行", 24), 0)
        self.assertEqual(len(dk.wrap_lines("第一行\n第二行", 3.0, 24)), 2)

    def test_height_grows_with_lines(self):
        one = dk.text_height_in("短句", 6, 26)
        two = dk.text_height_in("一个需要换行的长句子" * 3, 3, 26)
        self.assertGreater(two, one)


class ReportTest(unittest.TestCase):
    """发布用的 report.json：Release 说明全靠它，格式不能漂。"""

    def test_report_matches_spec(self):
        spec = load("_template.json")
        rep = build.report(spec, Path("out/_template.pptx"))
        self.assertEqual(len(rep["pages"]), len(spec["slides"]))
        self.assertEqual([p["n"] for p in rep["pages"]], list(range(1, len(spec["slides"]) + 1)))
        self.assertEqual(rep["title"], spec["meta"]["title"])
        lo, hi = rep["chars"]
        self.assertLessEqual(lo, hi)
        self.assertEqual(rep["pt"], [theme.MIN_PT, max(theme.SIZE.values())])
        self.assertEqual(len(rep["checks"]), 6)

    def test_page_titles_are_non_empty(self):
        # 封面用 title，其余页面也必须有可读的标题，否则 Release 说明里就是空行
        rep = build.report(load("_template.json"), Path("out/x.pptx"))
        for p in rep["pages"]:
            self.assertTrue(p["title"].strip(), f"第 {p['n']} 页没有标题")


if __name__ == "__main__":
    unittest.main()
