#!/usr/bin/env python3
"""build — 读一份内容 JSON，生成课前演讲 PPT，并做交付前自检。

    python build.py content/quanxue.json              # 生成 + 质检
    python build.py content/quanxue.json --render      # 再渲染逐页 PNG
    python build.py content/quanxue.json --out out --dpi 110

退出码：0 通过；1 质检不通过；2 内容格式有误。
"""
from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path

import deckkit as dk
import theme

ROOT = Path(__file__).resolve().parent

# 每种页面必须提供的字段
REQUIRED = {
    "cover": ["title"],
    "quote": ["text"],
    "rows": ["title", "items"],
    "hints": ["title", "items"],
    "read": ["title", "text"],
    "original": ["title", "text"],
    "chain": ["title", "nodes"],
    "columns": ["title", "columns"],
    "table": ["title", "header", "rows"],
    "ask": ["title", "questions"],
    "notes": ["title", "items"],
    "end": [],
    "compare": ["title", "columns"],
    "quote_rows": ["title", "quote", "items"],
}
LIMITS = {"hints": ("items", 3), "rows": ("items", 4), "columns": ("columns", 3),
          "quote_rows": ("items", 5),
          "ask": ("questions", 3), "read": ("gloss", 3), "chain": ("nodes", 5), "notes": ("items", 4)}


class SpecError(Exception):
    pass


def validate(spec: dict) -> None:
    if not isinstance(spec, dict):
        raise SpecError("顶层必须是一个对象")
    if not spec.get("slides"):
        raise SpecError("slides 不能为空")

    for i, d in enumerate(spec["slides"], 1):
        kind = d.get("type")
        if kind not in theme.BUILDERS:
            raise SpecError(f"第 {i} 页：类型 {kind!r} 不认识，可选 {'、'.join(theme.BUILDERS)}")
        for field in REQUIRED[kind]:
            if not d.get(field):
                raise SpecError(f"第 {i} 页（{kind}）：缺少字段 {field}")
        if kind in LIMITS:
            field, cap = LIMITS[kind]
            if len(d[field]) > cap:
                raise SpecError(f"第 {i} 页（{kind}）：{field} 最多 {cap} 条，现有 {len(d[field])} 条，请拆成两页")
        if kind == "chain":
            for j, nd in enumerate(d["nodes"], 1):
                if not nd.get("label"):
                    raise SpecError(f"第 {i} 页第 {j} 个节点：缺少 label")
        if kind == "original":
            for j, m in enumerate(d.get("marks", []), 1):
                for f in ("phrase", "label"):
                    if not m.get(f):
                        raise SpecError(f"第 {i} 页第 {j} 个标画：缺少 {f}")
                if m["phrase"] not in d["text"]:
                    raise SpecError(f"第 {i} 页第 {j} 个标画：原文里找不到「{m['phrase']}」，请逐字核对")
        if kind == "read":
            for j, g in enumerate(d.get("gloss", []), 1):
                for f in ("key", "text"):
                    if not g.get(f):
                        raise SpecError(f"第 {i} 页第 {j} 条批注：缺少 {f}")
        if kind == "notes":
            for j, it in enumerate(d.get("items", []), 1):
                for f in ("key", "text"):
                    if not it.get(f):
                        raise SpecError(f"第 {i} 页记笔记页第 {j} 条：缺少 {f}")
        if kind in ("rows", "hints"):
            for j, it in enumerate(d["items"], 1):
                if not (it.get("point") or it.get("quote")):
                    raise SpecError(f"第 {i} 页第 {j} 条：缺少 point 或 quote")
        if kind == "compare":
            for j, c in enumerate(d["columns"][:2], 1):
                for f in ("title", "quote", "note"):
                    if not c.get(f):
                        raise SpecError(f"第 {i} 页第 {j} 栏：缺少 {f}")
        if kind == "quote_rows":
            for j, it in enumerate(d["items"], 1):
                for f in ("key", "text"):
                    if not it.get(f):
                        raise SpecError(f"第 {i} 页第 {j} 条：缺少 {f}")
        if kind == "columns":
            for j, c in enumerate(d["columns"], 1):
                for f in ("title", "text"):
                    if not c.get(f):
                        raise SpecError(f"第 {i} 页第 {j} 栏：缺少 {f}")
        if kind == "table":
            width = len(d["header"])
            for j, row in enumerate(d["rows"], 1):
                if len(row) != width:
                    raise SpecError(f"第 {i} 页表头 {width} 列，第 {j} 行有 {len(row)} 列")


# 不上屏的字段：type/notes 是元数据；其余是排版参数（数值/列表），都不占屏上字数
_OFFSCREEN = ("type", "notes", "spacing", "size", "layout", "key_width",
              "label_size", "detail_size", "row_height", "col_widths")


def _text_len(d: dict) -> int:
    """一页里真正会上屏的字数（不含字段名）。

    两处易错口径，和 deckkit.qa（按 PPTX 实际文本 run 统计）对齐：
    1. 排版参数（spacing/size/col_widths…）不上屏，不计入；
    2. marks[].phrase 是正文 text 的子串（构建时已校验逐字一致），
       渲染时只是给原文画下划线、并不重复上屏，只计 label——避免双计。
    """
    total = 0
    body = d.get("text", "")
    for k, v in d.items():
        if k in _OFFSCREEN:
            continue
        if isinstance(v, str):
            total += len(v)
        elif isinstance(v, list):
            for it in v:
                if isinstance(it, dict):
                    for xk, xv in it.items():
                        if not isinstance(xv, str) or not xv:
                            continue
                        if xk == "phrase" and xv in body:
                            continue  # 正文里已计过一遍
                        total += len(xv)
                elif isinstance(it, list):
                    total += sum(len(str(x)) for x in it)
                else:
                    total += len(str(it))
    return total


def summarize(spec: dict) -> str:
    slides = spec["slides"]
    chars = [_text_len(d) for d in slides]
    sizes = [theme.SIZE[k] for k in ("small", "body", "lead", "title", "hero")]
    return (f"{len(slides)} 页 · 单页 {min(chars)}–{max(chars)} 字 · "
            f"字号 {theme.MIN_PT}–{max(sizes)}pt")


def report(spec: dict, path: Path) -> dict:
    """生成一份机器可读的交付摘要，供 Release 说明与页面清单使用。"""
    slides = spec["slides"]
    pages = []
    for i, d in enumerate(slides, 1):
        pages.append({
            "n": i,
            "type": d.get("type"),
            "title": d.get("title") or d.get("subtitle") or d.get("kicker") or "",
            "chars": _text_len(d),
        })
    chars = [p["chars"] for p in pages]
    return {
        "title": spec.get("meta", {}).get("title") or path.stem,
        "file": path.name,
        "palette": spec.get("palette", "paper"),
        "pages": pages,
        "chars": [min(chars), max(chars)],
        "pt": [theme.MIN_PT, max(theme.SIZE.values())],
        "checks": ["越界", "文字溢出", "表格溢出", "字号过小", "文字过密", "压页脚"],
    }


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="生成高中语文课前演讲 PPT")
    ap.add_argument("content", help="内容 JSON 路径")
    ap.add_argument("--out", default=str(ROOT / "out"), help="输出目录，默认 out/")
    ap.add_argument("--name", help="输出文件名（不含扩展名），默认取 JSON 文件名")
    ap.add_argument("--render", action="store_true", help="生成后渲染逐页 PNG 便于复核")
    ap.add_argument("--dpi", type=int, default=110)
    ap.add_argument("--max-chars", type=int, default=theme.MAX_CHARS,
                    help=f"单页字数上限，默认 {theme.MAX_CHARS}；短稿可放宽，字号仍不许降")
    ap.add_argument("--pages", default="",
                    help="只保留这些页码（1 起，按给定顺序出页，页脚总数随之重算），"
                         "如 --pages 1,2,7,11,4,13 出 5 分钟精简版")
    args = ap.parse_args(argv)

    src = Path(args.content)
    try:
        spec = json.loads(src.read_text(encoding="utf-8"))
    except FileNotFoundError:
        print(f"找不到内容文件：{src}", file=sys.stderr)
        return 2
    except json.JSONDecodeError as e:
        print(f"JSON 语法错误：第 {e.lineno} 行第 {e.colno} 列 {e.msg}", file=sys.stderr)
        return 2

    if args.pages:
        try:
            keep = [int(x) for x in args.pages.split(",") if x.strip()]
        except ValueError:
            print(f"--pages 需要逗号分隔的整数页码：{args.pages!r}", file=sys.stderr)
            return 2
        slides = spec.get("slides", [])
        bad = [i for i in keep if not 1 <= i <= len(slides)]
        if bad:
            print(f"--pages 越界：{bad}（本稿共 {len(slides)} 页，页码 1–{len(slides)}）",
                  file=sys.stderr)
            return 2
        spec["slides"] = [slides[i - 1] for i in keep]

    try:
        validate(spec)
    except SpecError as e:
        print(f"内容有误：{e}", file=sys.stderr)
        return 2

    prs = dk.new_deck(theme.W, theme.H)
    theme.render(prs, spec)

    outdir = Path(args.out)
    outdir.mkdir(parents=True, exist_ok=True)
    stem = args.name or src.stem
    path = outdir / f"{stem}.pptx"
    prs.save(path)

    print(f"{spec.get('meta', {}).get('title', stem)} · {summarize(spec)}")
    issues = dk.qa(path, min_pt=theme.MIN_PT, max_chars=args.max_chars,
                   footer_top=theme.FOOTER_TOP)
    if issues:
        print(f"\n自检未通过（{len(issues)} 项）：")
        for i in issues:
            print("  ✗", i)
        print("\n改内容：删字、拆页，或调整标题长度，不要调小字号。")
        return 1

    print(f"  ✓ 自检通过：无越界、无溢出、不压页脚、字号均 ≥{theme.MIN_PT}pt、单页 ≤{args.max_chars} 字")
    print(f"  → {path}")

    # 交付摘要：Release 说明与页面清单都读它，避免 CI 里再解析终端输出
    (outdir / f"{stem}.report.json").write_text(
        json.dumps(report(spec, path), ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    if args.render:
        r = subprocess.run([str(ROOT / "bin" / "ppt2png"), str(path), str(outdir / "preview"), str(args.dpi)],
                           capture_output=True, text=True)
        if r.returncode != 0:
            print("渲染失败：" + (r.stderr.strip().splitlines() or ["未知错误"])[-1], file=sys.stderr)
            return 1
        n = len(list((outdir / "preview").glob("slide-*.png")))
        print(f"  → {outdir / 'preview'}（{n} 张预览图）")
        # PDF 挪到 out/ 根目录，和 pptx 并排，方便随 Release 一起发
        for pdf in (outdir / "preview").glob("*.pdf"):
            shutil.move(str(pdf), str(outdir / pdf.name))
    return 0


if __name__ == "__main__":
    sys.exit(main())
