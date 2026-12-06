"""theme — 高中语文课前演讲的版式主题。

针对「教室大屏 + 课前 5 分钟」一个场景：
- 最小字号 24pt（最后一排也要看清），全篇只有 5 档字号
- 16:9，左右边距 0.95in，内容区 11.4 × 4.9in
- 每页一个意思，整页 ≤220 字，超出就拆页而不是缩字
- 宣纸底 + 墨色字 + 朱砂强调，投影不刺眼、对比够强

排版不靠手写坐标：每块内容的框高都按真实字形度量算出来，
再把剩余空间平分做间距（`_distribute`）。内容多了会挤，挤了就报错，逼你改内容。
"""
from __future__ import annotations

import deckkit as dk
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

# ---------------------------------------------------------------- 硬约束

MIN_PT = 24          # 大屏可读下限，任何文字都不得低于它
MAX_CHARS = 220      # 单页字符上限

W, H = 13.333, 7.5
MARGIN = 0.95
CONTENT_W = W - MARGIN * 2      # 11.433
CONTENT_TOP = 1.76
CONTENT_BOTTOM = 6.34      # 内容区下界；LibreOffice 渲染表格行高会略大于计算值，留足余量
FOOTER_TOP = 6.80          # 页脚基线（qa() 的护栏：正文块越过它即报「压页脚」）

# ---- 纵向节奏：全部允许的纵向锚点，集中在此，别在 builder 里写裸 y 字面量 ----
# 新增页面类型时：块高一律用 _block_h/_distribute 量出，起点只能从 CONTENT_TOP 往下排、
# 以 FOOTER_TOP 为上界；需要固定锚点时加到这一节并在 test_layout_characterization 里锁定。
HEADER_TITLE_Y = 0.50     # 内页标题上沿
HEADER_KICKER_Y = 0.76    # 右上栏目标签
HEADER_RULE_Y = 1.56      # 标题下朱砂短线
FOOTER_Y = 6.86           # 页脚（课题 + 页码）上沿，落在 FOOTER_TOP 之下
COVER_TOP = 1.62          # 封面信息块起点
END_TOP = 1.95            # 结尾大字起点
END_BAR_H = 2.3           # 结尾左侧竖条高度

SIZE = {
    "hero": 64,      # 封面主标题
    "title": 40,     # 内页标题
    "lead": 28,      # 小标题 / 观点句
    "body": 26,      # 正文
    "small": 24,     # 注释、页码、出处
}
LINE = 1.30          # 行距：投影比印刷松一档

PALETTES = {
    "paper": {"bg": "FDFCF7", "ink": "1C1B19", "muted": "47463F",
              "accent": "9E2B25", "rule": "DCD7C9", "band": "F4F0E4"},
    "ink": {"bg": "17181B", "ink": "F4F1E8", "muted": "C0BBB0",
            "accent": "E08573", "rule": "3C3D42", "band": "232429"},
}
FONT = "Noto Sans CJK SC"

# 三层标画用的三档强调色：朱砂 / 靛青 / 苔绿。
# 只在「原文分层标画」一页出现，其它页面仍只用 accent 一个强调色。
LAYER_COLORS = ("9E2B25", "2C4A6B", "4C6247")


def palette(spec: dict) -> dict:
    name = spec.get("palette", "paper")
    if name not in PALETTES:
        raise ValueError(f"未知配色 {name!r}，可选：{'、'.join(PALETTES)}")
    return PALETTES[name]


# ---------------------------------------------------------------- 度量与排版工具

def _lh(size: float, spacing: float = LINE) -> float:
    """一行文字占的高度（英寸）。单行元素的框高都按它算，不拍脑袋。"""
    return size * 1.22 * spacing / 72.0


def _block_h(text: str, width: float, size: float, spacing: float = LINE,
             bold: bool = False) -> float:
    """一段文字在给定宽度下实际需要的高度。"""
    return dk.text_height_in(text, width - 0.04, size, FONT, bold, spacing) + 0.06


def _distribute(heights: list, top: float, bottom: float, min_gap: float = 0.12):
    """按各块的内容高度排布，剩余空间平分做间距。内容过多时保持最小间距并让质检报错。"""
    n = len(heights)
    if n == 1:
        return [top], 0.0
    gap = max(min_gap, (bottom - top - sum(heights)) / (n - 1))
    ys, y = [], top
    for h in heights:
        ys.append(y)
        y += h + gap
    return ys, gap


def _text(s, text, x, y, w, h, size, pal, *, bold=False, color=None,
          align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=LINE):
    """统一出口：字号不低于 MIN_PT，且超长时只在 24pt 以上自动收缩。"""
    size = max(size, MIN_PT)
    return dk.add_text(s, text, x, y, w, h, size=size, font=FONT, bold=bold,
                       color=color or pal["ink"], align=align, anchor=anchor,
                       line_spacing=spacing, margins=(0.02, 0.02, 0.02, 0.02),
                       autofit=True, min_size=MIN_PT)


def _rule(s, pal, x, y, w, h=0.03, color=None):
    dk.add_bar(s, x, y, w, h, color or pal["rule"])


def _bg(slide, pal):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(pal["bg"])


def _header(s, title, pal, kicker=None):
    """内页标题：左标题 + 右侧栏目标签 + 朱砂短线。

    标签按实际字宽占位，标题让出空间；标签最多两行，不压标题。
    """
    if kicker:
        kick_w = min(4.6, dk.text_width_in(kicker, SIZE["small"], FONT, True) + 0.35)
        _text(s, kicker, W - MARGIN - kick_w, HEADER_KICKER_Y, kick_w,
              _block_h(kicker, kick_w, SIZE["small"], bold=True),
              SIZE["small"], pal, color=pal["accent"], bold=True, align=PP_ALIGN.RIGHT)
        title_w = CONTENT_W - kick_w - 0.35
    else:
        title_w = CONTENT_W
    _text(s, title, MARGIN, HEADER_TITLE_Y, title_w, _lh(SIZE["title"]) + 0.10,
          SIZE["title"], pal, bold=True)
    _rule(s, pal, MARGIN, HEADER_RULE_Y, 1.15, 0.06, pal["accent"])


def _footer(s, pal, page, total, label=""):
    y, h = FOOTER_Y, _lh(SIZE["small"]) + 0.08
    if label:
        _text(s, label, MARGIN, y, 8.0, h, SIZE["small"], pal, color=pal["muted"])
    _text(s, f"{page} / {total}", W - MARGIN - 1.6, y, 1.6, h, SIZE["small"],
          pal, color=pal["muted"], align=PP_ALIGN.RIGHT)


# ---------------------------------------------------------------- 页面类型

def slide_cover(prs, d, pal, ctx):
    """封面：竖条 + 栏目标签 + 主标题（可手动断行）+ 副题 + 教材信息 + 日期。

    标题字号按「宽放得下、整块不越页脚」两条件择优（64→40）；版面紧时先省日期行，
    绝不压页脚。全部先量后排，竖条高度按实际内容收尾。
    """
    s = dk.add_slide(prs)
    _bg(s, pal)
    top = COVER_TOP
    tw = CONTENT_W - 0.7
    lines = str(d["title"]).split("\n")
    info = " · ".join(x for x in [d.get("presenter"), d.get("class_name"), d.get("date")] if x)

    def block_height(size, with_info):
        h = sum(_block_h(l, tw, size, bold=True) for l in lines) + 0.06 * (len(lines) - 1)
        y = top + 0.62 + h + 0.24
        if d.get("subtitle"):
            y += _lh(SIZE["lead"]) + 0.28
        if d.get("textbook"):
            y += _lh(SIZE["small"]) + 0.30
        y += 0.22                                        # 横线到日期的间距
        if with_info and info:
            y += _lh(SIZE["small"])
        return y - top

    size, keep_info = 40, True
    for cand in (SIZE["hero"], 56, 50, 46, 44, 42, 40):
        wide = max(dk.text_width_in(l, cand, FONT, True) for l in lines) <= tw - 0.1
        if wide and top + block_height(cand, True) <= FOOTER_TOP - 0.10:
            size, keep_info = cand, True
            break
        if wide and top + block_height(cand, False) <= FOOTER_TOP - 0.10:
            size, keep_info = cand, False
            break

    bar_h = block_height(size, keep_info) + 0.16
    dk.add_bar(s, MARGIN, top, 0.14, bar_h, pal["accent"])

    _text(s, d.get("kicker", "高中语文 · 课前演讲"), MARGIN + 0.45, top, 8.0,
          _lh(SIZE["small"]) + 0.06, SIZE["small"], pal, color=pal["muted"])

    y = top + 0.62
    th = sum(_block_h(l, tw, size, bold=True) for l in lines) + 0.06 * (len(lines) - 1)
    _text(s, d["title"], MARGIN + 0.45, y, tw, th, size, pal, bold=True)
    y += th + 0.24
    if d.get("subtitle"):
        _text(s, d["subtitle"], MARGIN + 0.5, y, CONTENT_W - 0.9, _lh(SIZE["lead"]) + 0.08,
              SIZE["lead"], pal, color=pal["accent"])
        y += _lh(SIZE["lead"]) + 0.28
    if d.get("textbook"):
        _text(s, d["textbook"], MARGIN + 0.5, y, CONTENT_W - 1.0, _lh(SIZE["small"]) + 0.06,
              SIZE["small"], pal, color=pal["muted"])
        y += _lh(SIZE["small"]) + 0.30
    _rule(s, pal, MARGIN + 0.5, y + 0.06, 3.2, 0.03)
    if keep_info and info:
        _text(s, info, MARGIN + 0.5, y + 0.24, CONTENT_W - 1.0, _lh(SIZE["small"]) + 0.06,
              SIZE["small"], pal, color=pal["muted"])
    return s


def slide_quote(prs, d, pal, ctx):
    """名句页：一句话占满一页。遇到对偶句（分号）自动断成两行，读起来更整齐。"""
    s = dk.add_slide(prs)
    _bg(s, pal)
    raw = d["text"]
    if "\n" not in raw and "；" in raw and len(raw) > 12:   # 已手动断行就别再插
        raw = raw.replace("；", "；\n", 1)
    text = "「" + raw + "」"
    box_w = CONTENT_W - 0.9

    def height_of(size):
        return sum(_block_h(l, box_w, size, bold=True) for l in text.split("\n"))

    def lines_of(size):
        return sum(len(dk.wrap_lines(l, box_w - 0.04, size, FONT, True)) for l in text.split("\n"))

    candidates = [min(d.get("size", SIZE["hero"]), SIZE["hero"]), SIZE["hero"], 56, 50, 44, 40]
    size = SIZE["small"]
    for c in candidates:
        if lines_of(c) <= 3 and height_of(c) <= 3.9:
            size = c
            break
    h = height_of(size)

    if d.get("kicker"):
        _text(s, d["kicker"], MARGIN, 0.95, 8, _lh(SIZE["small"]) + 0.06, SIZE["small"],
              pal, color=pal["accent"], bold=True)

    # 整块（引文 + 出处 + 注解）在内容区里居中，而不是从页顶往下排：
    # 这样注解长一行的时侯往上顶，不会压到页脚。
    src_h = _lh(SIZE["body"]) + 0.06 if d.get("source") else 0.0
    note_h = _block_h(d["note"], box_w - 0.2, SIZE["body"]) + 0.20 if d.get("note") else 0.0
    block_h = h + (0.26 + src_h + 0.24 if src_h else 0.0) + note_h
    top = CONTENT_TOP + max(0.0, (CONTENT_BOTTOM - CONTENT_TOP - block_h) / 2)

    dk.add_bar(s, MARGIN, top + 0.08, 0.12, min(h - 0.12, 3.2), pal["accent"])
    _text(s, text, MARGIN + 0.55, top, box_w, h, size, pal, bold=True, spacing=1.24)
    y = top + h + 0.26
    if d.get("source"):
        _text(s, "—— " + d["source"], MARGIN + 0.6, y, box_w - 0.2, src_h,
              SIZE["body"], pal, color=pal["muted"])
        y += src_h + 0.24
    if d.get("note"):
        _rule(s, pal, MARGIN + 0.6, y, 2.4, 0.03)
        y += 0.20
        _text(s, d["note"], MARGIN + 0.6, y, box_w - 0.2, note_h - 0.20,
              SIZE["body"], pal, color=pal["muted"])
    return s


def slide_rows(prs, d, pal, ctx):
    """编号行：01/02/03 + 小标题 + 说明。行高按内容计算，不越过内容区下界。"""
    s = dk.add_slide(prs)
    _bg(s, pal)
    _header(s, d["title"], pal, d.get("kicker"))
    items = d["items"][:4]
    num_w = 0.95
    body_w = CONTENT_W - num_w
    heights = []
    for it in items:
        h = _block_h(it["point"], body_w, SIZE["lead"], bold=True)
        if it.get("detail"):
            h += _block_h(it["detail"], body_w, SIZE["body"])
        heights.append(h)
    ys, gap = _distribute(heights, CONTENT_TOP + 0.04, FOOTER_TOP - 0.14, min_gap=0.10)
    for i, it in enumerate(items):
        y, h = ys[i], heights[i]
        _text(s, f"{i + 1:02d}", MARGIN, y, num_w, _lh(SIZE["small"]) + 0.06, SIZE["small"],
              pal, color=pal["accent"], bold=True)
        head_h = _block_h(it["point"], body_w, SIZE["lead"], bold=True)
        _text(s, it["point"], MARGIN + num_w, y - 0.03, body_w, head_h, SIZE["lead"], pal, bold=True)
        if it.get("detail"):
            _text(s, it["detail"], MARGIN + num_w, y + head_h + 0.02, body_w,
                  _block_h(it["detail"], body_w, SIZE["body"]), SIZE["body"], pal, color=pal["muted"])
        if i < len(items) - 1:
            _rule(s, pal, MARGIN + num_w, y + h + gap / 2, body_w)
    return s


def slide_hints(prs, d, pal, ctx):
    """学习提示 / 要点三条。

    item 写 `point` 是自己的概括；写 `quote` 则是教材原句（自动加「」），
    引文用 26pt、注解用 24pt，一行一条读起来才不挤。
    """
    s = dk.add_slide(prs)
    _bg(s, pal)
    _header(s, d["title"], pal, d.get("kicker", "教材 · 学习提示"))
    items = d["items"][:3]
    has_quote = any(it.get("quote") for it in items)
    p_size = SIZE["body"] if has_quote else SIZE["lead"]      # 26 / 28
    d_size = SIZE["small"] if has_quote else SIZE["body"]     # 24 / 26

    label_w = 1.30
    body_w = CONTENT_W - label_w
    heights = []
    for it in items:
        head = ("「" + it["quote"] + "」") if it.get("quote") else it["point"]
        h = _block_h(head, body_w, p_size, bold=not it.get("quote"))
        if it.get("detail"):
            h += _block_h(it["detail"], body_w, d_size)
        heights.append(h)
    ys, gap = _distribute(heights, CONTENT_TOP + 0.02, CONTENT_BOTTOM)
    for i, it in enumerate(items):
        y, h = ys[i], heights[i]
        is_quote = bool(it.get("quote"))
        head = ("「" + it["quote"] + "」") if is_quote else it["point"]
        head_h = _block_h(head, body_w, p_size, bold=not is_quote)
        dk.add_bar(s, MARGIN, y + 0.04, 0.085, min(h - 0.06, 1.9), pal["accent"])
        _text(s, it.get("label", f"提示{'一二三四'[i]}"), MARGIN + 0.22, y, 1.05,
              _lh(SIZE["small"]) + 0.06, SIZE["small"], pal, color=pal["accent"], bold=True)
        _text(s, head, MARGIN + label_w, y - 0.03, body_w, head_h, p_size, pal,
              bold=not is_quote, color=pal["ink"] if is_quote else None)
        if it.get("detail"):
            _text(s, it["detail"], MARGIN + label_w, y + head_h + 0.02, body_w,
                  _block_h(it["detail"], body_w, d_size), d_size, pal, color=pal["muted"])
        if i < len(items) - 1:
            _rule(s, pal, MARGIN + label_w, y + h + gap / 2, body_w)
    return s


def _run_para(tf, segs, size, pal, spacing, colors=None, first=False,
              underline=True, plain_color=None):
    """把 [(文字, 是否高亮, 序号)] 写进一个段落；高亮段加粗上色并画下划线。"""
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.line_spacing = spacing
    p.space_before = dk.Pt(0)
    for text, hot, idx in segs:
        run = p.add_run()
        run.text = text
        if hot:
            color = plain_color or (colors or LAYER_COLORS)[idx % len(colors or LAYER_COLORS)]
            dk.set_font(run, FONT, size, True, color)
            if underline:
                run.font.underline = True
        else:
            dk.set_font(run, FONT, size, False, pal["ink"])
    return p


def _slide_original_stack(s, d, pal):
    """分层标画：原文按「；」拆成三层，每层一行，左侧 ①②③，关键词组上色加下划线。

    三层用的是同一段原文，一个字没删（build.py 已校验 marks 是 text 的子串），
    只是换了排法：从「一大段里划三处」改成「三行各划一处」，讲的时候手指能落到行上。

    纵向是「先量后排」：先按行距/行间算总高，放不下就依次收紧（行距 1.30→1.12、
    行间 0.20→0.10），仍放不下才交给 qa 报错——绝不让底部过渡句压到页脚。
    """
    marks = d.get("marks", [])[:3]
    size = d.get("size", SIZE["body"])

    # 原文按分号切句：每一层正好是一个分句
    clauses = [c + "；" for c in d["text"].split("；")[:-1]] + [d["text"].split("；")[-1]]
    clauses = [c.strip() for c in clauses if c.strip()]
    lead = d.get("lead", "")
    if lead and clauses and clauses[0].startswith(lead):
        clauses[0] = clauses[0][len(lead):].strip()

    top = CONTENT_TOP + 0.04
    if d.get("subtitle"):
        sub_h = _block_h(d["subtitle"], CONTENT_W, SIZE["lead"])
        _text(s, d["subtitle"], MARGIN, top, CONTENT_W, sub_h, SIZE["lead"],
              pal, color=pal["accent"])
        top += sub_h + 0.18
    if lead:
        _text(s, lead, MARGIN, top, CONTENT_W, _lh(SIZE["body"]) + 0.06, SIZE["body"],
              pal, color=pal["muted"])
        top += _lh(SIZE["body"]) + 0.16

    num_w, gap = 0.46, 0.30
    body_w = CONTENT_W - num_w - gap

    # 每层切成 [(文字, 是否高亮, 序号)]
    layers = []
    for i, clause in enumerate(clauses):
        phrase = marks[i]["phrase"] if i < len(marks) else ""
        pos = clause.find(phrase) if phrase else -1
        if pos >= 0:
            layers.append([(clause[:pos], False, i), (phrase, True, i),
                           (clause[pos + len(phrase):], False, i)])
        else:
            layers.append([(clause, False, i)])

    bottom = FOOTER_TOP - 0.14
    sum_h = _block_h(d["summary"], CONTENT_W, SIZE["body"]) + 0.24 if d.get("summary") else 0.0

    def plan(spacing, row_gap):
        hs = [dk.text_height_in("".join(t for t, _, _ in segs), body_w - 0.06,
                                size, FONT, False, spacing) + 0.08 for segs in layers]
        return hs, sum(hs) + row_gap * (len(hs) - 1) + sum_h

    spacing, row_gap = d.get("spacing", 1.30), d.get("row_gap", 0.20)
    hs, need = plan(spacing, row_gap)
    for sp, rg in ((spacing, row_gap), (1.22, 0.16), (1.14, 0.12), (1.10, 0.10)):
        hs, need = plan(sp, rg)
        if need <= bottom - top:
            spacing, row_gap = sp, rg
            break

    y = top
    for i, segs in enumerate(layers):
        _text(s, "①②③"[i], MARGIN, y + 0.02, num_w, _lh(size) + 0.06, size,
              pal, color=LAYER_COLORS[i % 3], bold=True)
        box = s.shapes.add_textbox(dk.Inches(MARGIN + num_w + gap), dk.Inches(y),
                                   dk.Inches(body_w), dk.Inches(hs[i]))
        tf = box.text_frame
        tf.word_wrap = True
        tf.auto_size = None
        tf.margin_left = tf.margin_right = dk.Inches(0.02)
        tf.margin_top = tf.margin_bottom = dk.Inches(0.04)
        _run_para(tf, segs, size, pal, spacing, first=True)
        y += hs[i] + row_gap
    return y - row_gap


def slide_original(prs, d, pal, ctx):
    """教材原文页：整段原文照录，关键词组加下划线并编号，底部给图例。

    marks 里每条 {"phrase": 原文片段, "label": 图例短语}：
    phrase 必须是 text 的子串（build.py 会校验），渲染时自动加 ①②③ 并在页底列出。
    summary 可选：一句过渡话，单独加短线放在图例之下，不与原文混排。
    layout = "stack" 时按「；」拆成三行分层展示（三层各用一种强调色）。
    """
    s = dk.add_slide(prs)
    _bg(s, pal)
    _header(s, d["title"], pal, d.get("kicker", "教材原文"))

    if d.get("layout") == "stack":
        y = _slide_original_stack(s, d, pal)
        return _original_tail(s, d, pal, y, flow=True)

    text = d["text"]
    marks = d.get("marks", [])[:3]
    circles = "①②③"

    # 切段：偶数段普通、奇数段标画（按 phrase 出现顺序切）
    segs, cursor = [], 0
    for i, m in enumerate(marks):
        pos = text.find(m["phrase"], cursor)
        if pos < 0:
            continue
        if pos > cursor:
            segs.append((text[cursor:pos], None))
        segs.append((m["phrase"], i))
        cursor = pos + len(m["phrase"])
    if cursor < len(text):
        segs.append((text[cursor:], None))

    size = max(d.get("size", 28), SIZE["small"])
    spacing = d.get("spacing", 1.55)
    plain = "".join((circles[i] if i is not None else "") + t for t, i in segs)
    h = dk.text_height_in(plain, CONTENT_W - 0.1, size, FONT, False, spacing) + 0.12

    top = CONTENT_TOP + 0.04
    box = s.shapes.add_textbox(dk.Inches(MARGIN), dk.Inches(top),
                               dk.Inches(CONTENT_W), dk.Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.margin_left = tf.margin_right = dk.Inches(0.02)
    tf.margin_top = tf.margin_bottom = dk.Inches(0.04)
    para = tf.paragraphs[0]
    para.line_spacing = spacing
    para.space_before = dk.Pt(0)
    for t, idx in segs:
        if idx is not None:
            num = para.add_run()
            num.text = circles[idx]
            dk.set_font(num, FONT, size, True, pal["accent"])
        run = para.add_run()
        run.text = t
        if idx is not None:
            dk.set_font(run, FONT, size, False, pal["accent"])
            run.font.underline = True
        else:
            dk.set_font(run, FONT, size, False, pal["ink"])

    return _original_tail(s, d, pal, top + h + 0.22)


def _original_tail(s, d, pal, y, flow=False):
    """原文页下半部分：图例 / 过渡句 / 出处。

    flow=True（分层排法）时 y 是正文最后一行的下沿，接着往下排；
    否则 y 是图例起点，过渡句贴页脚上沿放。
    """
    circles = "①②③"
    marks = d.get("marks", [])[:3]
    if not d.get("legend", True):      # 分层排法三行已各带编号，不再重复图例
        marks = []
    if marks:
        col_w = CONTENT_W / 3
        for i, m in enumerate(marks):
            _text(s, f"{circles[i]} {m['label']}", MARGIN + i * col_w, y, col_w - 0.2,
                  _lh(SIZE["small"]) + 0.06, SIZE["small"], pal, color=pal["accent"])
        y += _lh(SIZE["small"]) + 0.16

    if d.get("summary"):
        sh = _block_h(d["summary"], CONTENT_W, SIZE["body"])
        # 分层排法接着正文往下排；整段排法则贴底，正文再长也不会推过页脚
        if flow:                       # 分层排法：横线与上一行拉开 0.34in，别贴成下划线
            rule_y, sum_y = y + 0.34, y + 0.56
        else:
            sum_y = FOOTER_TOP - 0.16 - sh
            rule_y = sum_y - 0.24
        _rule(s, pal, MARGIN, rule_y, CONTENT_W, 0.02, pal["accent"])
        _text(s, d["summary"], MARGIN, sum_y, CONTENT_W, sh, SIZE["body"],
              pal, color=pal["ink"])
        y = sum_y + sh

    if d.get("source"):
        _rule(s, pal, MARGIN, y + 0.10, CONTENT_W, 0.02)
        _text(s, d["source"], MARGIN, y + 0.20, CONTENT_W,
              _block_h(d["source"], CONTENT_W, SIZE["small"]), SIZE["small"],
              pal, color=pal["muted"])
    return s


def slide_chain(prs, d, pal, ctx):
    """行文逻辑链：讲「作者是怎么一步步推下来的」。

    layout:
      "row"（默认）— 节点横排，箭头相连，适合 3–5 个短节点
      "list"       — 节点竖排成行，左标签右说明，能容纳长句
    anchor 放在内容区最低处，节点区严格止于 anchor 之上，二者不会重叠。
    """
    s = dk.add_slide(prs)
    _bg(s, pal)
    _header(s, d["title"], pal, d.get("kicker"))

    nodes = d["nodes"][:5]
    n = len(nodes)
    anchor = d.get("anchor")
    label_size = d.get("label_size", 26)
    detail_size = d.get("detail_size", SIZE["body"])

    # 先定 anchor 的位置与占高，再让节点区止于其上方
    anchor_y = None
    if anchor:
        ah = _block_h(anchor, CONTENT_W, SIZE["body"])
        anchor_y = FOOTER_TOP - 0.18 - ah
        nodes_bottom = anchor_y - 0.34           # 留出横线与呼吸
    else:
        nodes_bottom = CONTENT_BOTTOM

    if d.get("layout") == "list":
        top = CONTENT_TOP + 0.10
        key_w = d.get("key_width", 3.30)
        txt_w = CONTENT_W - key_w - 0.55
        heights = [max(_block_h(nd["label"], key_w, label_size, bold=True),
                       _block_h(nd.get("detail", ""), txt_w, detail_size)) for nd in nodes]
        total = sum(heights)
        gap = (nodes_bottom - top - total) / max(1, n - 1)
        gap = max(0.10, min(gap, 0.42))          # 间距上限，避免拉得过散
        ys, y = [], top
        for h in heights:
            ys.append(y)
            y += h + gap
        for i, nd in enumerate(nodes):
            y, h = ys[i], heights[i]
            _text(s, f"{i + 1:02d}", MARGIN, y + 0.02, 0.62, _lh(SIZE["small"]) + 0.05,
                  SIZE["small"], pal, color=pal["accent"], bold=True)
            _text(s, nd["label"], MARGIN + 0.66, y - 0.02, key_w,
                  _block_h(nd["label"], key_w, label_size, bold=True), label_size, pal, bold=True)
            if nd.get("detail"):
                _text(s, nd["detail"], MARGIN + 0.66 + key_w, y, txt_w,
                      _block_h(nd["detail"], txt_w, detail_size), detail_size, pal, color=pal["muted"])
            if i < n - 1:
                ly = y + h + gap / 2
                _rule(s, pal, MARGIN, ly, CONTENT_W, 0.02,
                      pal["accent"] if i == 2 else None)
                _text(s, "▼", MARGIN + 0.16, ly - 0.20, 0.5,
                      _lh(SIZE["small"]) + 0.04, SIZE["small"], pal, color=pal["accent"])
    else:
        gap = 0.40 if n >= 5 else 0.55
        node_w = (CONTENT_W - gap * (n - 1)) / n
        top = CONTENT_TOP + 0.16
        for i, nd in enumerate(nodes):
            x = MARGIN + i * (node_w + gap)
            _text(s, f"{i + 1:02d}", x, top, node_w, _lh(SIZE["small"]) + 0.05,
                  SIZE["small"], pal, color=pal["accent"], bold=True)
            lh = _block_h(nd["label"], node_w - 0.06, label_size, bold=True) + 0.10
            _text(s, nd["label"], x, top + 0.40, node_w, lh, label_size, pal, bold=True, spacing=1.15)
            _rule(s, pal, x, top + 0.40 + lh + 0.06, node_w - 0.10, 0.03,
                  pal["accent"] if i == n - 1 else None)
            if nd.get("detail"):
                _text(s, nd["detail"], x, top + 0.40 + lh + 0.14, node_w,
                      _block_h(nd["detail"], node_w, detail_size), detail_size,
                      pal, color=pal["muted"])
            if i < n - 1:
                _text(s, "→", x + node_w + 0.02, top + 0.40, gap - 0.04,
                      _lh(SIZE["lead"]) + 0.06, SIZE["lead"], pal,
                      color=pal["accent"], align=PP_ALIGN.CENTER)

    if anchor:
        _rule(s, pal, MARGIN, anchor_y - 0.16, CONTENT_W, 0.02)
        _text(s, anchor, MARGIN, anchor_y, CONTENT_W,
              _block_h(anchor, CONTENT_W, SIZE["body"]), SIZE["body"], pal)
    return s


def slide_columns(prs, d, pal, ctx):
    """三栏并列：结构梳理 / 对比。可加一句 summary 收束，避免下半页空荡。"""
    s = dk.add_slide(prs)
    _bg(s, pal)
    _header(s, d["title"], pal, d.get("kicker"))
    cols = d["columns"][:3]
    n = len(cols)
    gap = 0.55
    col_w = (CONTENT_W - gap * (n - 1)) / n
    body_size = d.get("body_size", SIZE["body"])
    summary = d.get("summary")
    # 归纳句先定位：从内容区下界往上量，正文块的下界再让出它的位置。
    # 这样 summary 写成一行还是两行，都不会压到页脚。
    if summary:
        sum_h = _block_h(summary, CONTENT_W, SIZE["body"])
        sum_y = CONTENT_BOTTOM - 0.02 - sum_h - 0.18
        bottom = sum_y - 0.20
    else:
        sum_h, sum_y, bottom = 0.0, 0.0, CONTENT_BOTTOM

    # 标题可能折成两行：按最高的一栏量，短横线与正文才会横向对齐
    title_h = max(_block_h(c["title"], col_w, SIZE["lead"], bold=True) for c in cols)
    rule_y = 0.46 + title_h + 0.16
    body_h = max(_block_h(c["text"], col_w, body_size) for c in cols)
    # 内容多时不许压到底部归纳句：先压缩横线与正文间距，再贴底
    lead_gap = 0.24 if CONTENT_TOP + rule_y + 0.10 + body_h + 0.30 <= bottom else 0.12
    block = rule_y + lead_gap + body_h
    top = CONTENT_TOP + max(0.06, min((bottom - CONTENT_TOP - block) * 0.45,
                                      bottom - CONTENT_TOP - block))
    # 内容比预期高时，归纳句跟着内容走，不硬贴在页脚上（否则两栏会叠在一起）
    if summary and top + block > sum_y - 0.10:
        sum_y = top + block + 0.26
    for i, c in enumerate(cols):
        x = MARGIN + i * (col_w + gap)
        _text(s, c.get("label", f"0{i + 1}"), x, top, col_w, _lh(SIZE["small"]) + 0.06,
              SIZE["small"], pal, color=pal["accent"], bold=True)
        _text(s, c["title"], x, top + 0.46, col_w, title_h, SIZE["lead"], pal, bold=True)
        _rule(s, pal, x, top + rule_y, col_w, 0.03)
        _text(s, c["text"], x, top + rule_y + lead_gap, col_w, body_h,
              body_size, pal, color=pal["muted"])

    if summary:
        _rule(s, pal, MARGIN, sum_y, CONTENT_W, 0.02, pal["accent"])
        _text(s, summary, MARGIN, sum_y + 0.18, CONTENT_W, sum_h,
              SIZE["body"], pal, color=pal["ink"])
    return s


def slide_read(prs, d, pal, ctx):
    """选句精读：一句原句放大，下面逐条批注（引文片段 | 说明同一行）。"""
    s = dk.add_slide(prs)
    _bg(s, pal)
    _header(s, d["title"], pal, d.get("kicker", "选句精读"))

    text = "「" + d["text"] + "」"
    size = max(d.get("size", 34), SIZE["small"])
    h = _block_h(text, CONTENT_W, size, bold=True, spacing=1.22)
    y = CONTENT_TOP + 0.02
    _text(s, text, MARGIN, y, CONTENT_W, h, size, pal, bold=True, spacing=1.22)
    y += h + 0.02
    if d.get("source"):
        _text(s, "—— " + d["source"], MARGIN, y, CONTENT_W,
              _lh(SIZE["small"]) + 0.06, SIZE["small"], pal, color=pal["muted"])
        y += _lh(SIZE["small"]) + 0.18
    _rule(s, pal, MARGIN, y, CONTENT_W, 0.02, pal["accent"])
    y += 0.20

    # 批注：左「引文片段」，右「说明」，同一行，行高按两列中高者取
    gloss = d.get("gloss", [])[:3]
    key_w = 2.55
    txt_w = CONTENT_W - key_w
    heights = [max(_block_h(g["key"], key_w, SIZE["lead"], bold=True),
                   _block_h(g["text"], txt_w, SIZE["body"])) for g in gloss]
    ys, gap = _distribute(heights, y, CONTENT_BOTTOM - 0.06, min_gap=0.12)
    for i, g in enumerate(gloss):
        _text(s, g["key"], MARGIN, ys[i], key_w,
              _block_h(g["key"], key_w, SIZE["lead"], bold=True), SIZE["lead"],
              pal, bold=True, color=pal["accent"])
        _text(s, g["text"], MARGIN + key_w, ys[i], txt_w,
              _block_h(g["text"], txt_w, SIZE["body"]), SIZE["body"], pal)
        if i < len(gloss) - 1:
            _rule(s, pal, MARGIN, ys[i] + heights[i] + gap / 2, CONTENT_W)
    return s


def slide_table(prs, d, pal, ctx):
    """表格：可选 lead 一句背景/说明，列宽可自定义，行高按内容自动计算。

    行高不再写死：每行取「该行所有单元格按真实字宽度量所需高度的最大值」，
    再按可用纵向空间等比压缩（压不动就交给 qa 报「表格溢出」）。
    """
    s = dk.add_slide(prs)
    _bg(s, pal)
    _header(s, d["title"], pal, d.get("kicker"))

    top = CONTENT_TOP
    lead = d.get("lead")
    if lead:
        lh = _block_h(lead, CONTENT_W, SIZE["body"])
        _text(s, lead, MARGIN, top - 0.02, CONTENT_W, lh, SIZE["body"], pal, color=pal["muted"])
        top += lh + 0.16

    header, rows = d["header"], d["rows"]
    n_rows = len(rows) + 1
    size = d.get("size", SIZE["body"])
    pad = 0.13                                   # 单元格上下留白合计

    widths = d.get("col_widths") or [CONTENT_W / len(header)] * len(header)
    scale = CONTENT_W / sum(widths)              # 列宽总和归一到内容区
    widths = [w * scale for w in widths]

    def need(row):
        h = 0.0
        for txt, w in zip(row, widths):
            h = max(h, dk.text_height_in(str(txt), w - 0.20, size, FONT, False, 1.0))
        return h + pad

    heights = [need(header)] + [need(r) for r in rows]
    bottom = CONTENT_BOTTOM
    summary = d.get("summary")
    if summary:                                  # 底部归纳句：先占位，表格再贴着它排
        sh = _block_h(summary, CONTENT_W, SIZE["body"])
        sum_y = FOOTER_TOP - 0.20 - sh
        _rule(s, pal, MARGIN, sum_y - 0.26, CONTENT_W, 0.02, pal["accent"])
        _text(s, summary, MARGIN, sum_y, CONTENT_W, sh, SIZE["body"], pal, color=pal["ink"])
        bottom = sum_y - 0.32
    avail = bottom - top
    if sum(heights) > avail:                     # 空间不够：等比压缩，压到最小行高为止
        k = avail / sum(heights)
        heights = [max(h * k, 0.52) for h in heights]

    shape = dk.add_table(s, [header] + rows, MARGIN, top, CONTENT_W, sum(heights),
                         size=size, font=FONT, header_fill=pal["accent"],
                         header_color=pal["bg"], body_color=pal["ink"],
                         band_fill=pal["band"], body_fill=pal["bg"],
                         first_col_bold=True, col_widths=widths)
    from pptx.util import Inches
    for r, h in enumerate(heights):
        shape.table.rows[r].height = Inches(h)
    return s


def slide_notes(prs, d, pal, ctx):
    """记笔记页：演讲收尾停在这页，让学生把证据层抄下来。

    items: [{key, text}]——key 是左栏词（朱砂加粗），text 是要抄的内容。
    lead:  页首提示（怎么抄）。
    hold:  内容区最底部一行朱砂提示（「停 N 秒：动笔」），压住全场节奏。
    """
    s = dk.add_slide(prs)
    _bg(s, pal)
    _header(s, d["title"], pal, d.get("kicker"))
    y = CONTENT_TOP
    lead = d.get("lead")
    if lead:
        lh = _block_h(lead, CONTENT_W, SIZE["body"])
        _text(s, lead, MARGIN, y, CONTENT_W, lh, SIZE["body"], pal, color=pal["muted"])
        y += lh + 0.14
    items = d["items"][:4]
    key_w = 1.40
    txt_w = CONTENT_W - key_w - 0.40
    heights = [max(_block_h(it["key"], key_w, SIZE["lead"], bold=True),
                   _block_h(it["text"], txt_w, SIZE["body"])) for it in items]
    hold = d.get("hold")
    hold_h = _lh(SIZE["lead"]) + 0.10 if hold else 0.0
    bottom = (FOOTER_TOP - 0.18 - hold_h) if hold else CONTENT_BOTTOM
    ys, gap = _distribute(heights, y, bottom, min_gap=0.16)
    for i, it in enumerate(items):
        yy = ys[i]
        _text(s, it["key"], MARGIN, yy + 0.02, key_w,
              _block_h(it["key"], key_w, SIZE["lead"], bold=True),
              SIZE["lead"], pal, bold=True, color=pal["accent"])
        _text(s, it["text"], MARGIN + key_w + 0.40, yy, txt_w,
              _block_h(it["text"], txt_w, SIZE["body"]), SIZE["body"], pal)
        if i < len(items) - 1:
            _rule(s, pal, MARGIN + key_w + 0.40, ys[i] + heights[i] + gap / 2, txt_w)
    if hold:
        hy = FOOTER_TOP - 0.14 - hold_h
        _rule(s, pal, MARGIN, hy - 0.12, CONTENT_W, 0.02, pal["accent"])
        _text(s, hold, MARGIN, hy, CONTENT_W, hold_h, SIZE["lead"], pal,
              bold=True, color=pal["accent"])
    return s


def slide_ask(prs, d, pal, ctx):
    """讨论题：2~3 个问题，留白充足，方便同学现场回答。"""
    s = dk.add_slide(prs)
    _bg(s, pal)
    _header(s, d["title"], pal, d.get("kicker", "想一想"))
    qs = d["questions"][:3]
    q_w = CONTENT_W - 1.1
    heights = [_block_h(q, q_w, SIZE["lead"] if len(q) < 40 else SIZE["body"]) for q in qs]
    ys, gap = _distribute(heights, CONTENT_TOP + 0.10, CONTENT_BOTTOM)
    for i, q in enumerate(qs):
        size = SIZE["lead"] if len(q) < 40 else SIZE["body"]
        _text(s, f"Q{i + 1}", MARGIN, ys[i], 1.0, _lh(SIZE["small"]) + 0.06, SIZE["small"],
              pal, color=pal["accent"], bold=True)
        _text(s, q, MARGIN + 1.05, ys[i] - 0.04, q_w, heights[i], size, pal)
    return s


def slide_end(prs, d, pal, ctx):
    s = dk.add_slide(prs)
    _bg(s, pal)
    top = END_TOP
    title = d.get("title", "谢谢")
    tw = CONTENT_W - 0.7
    # 标题按宽度逐档缩字号（64→40），一行放得下就用它；仍放不下才允许折行
    size = SIZE["hero"]
    for cand in (SIZE["hero"], 56, 48, 44, 40):
        if dk.text_width_in(title, cand, FONT, True) <= tw - 0.1:
            size = cand
            break
    th = _block_h(title, tw, size, bold=True)
    bar_h = max(END_BAR_H, th + 0.30)
    dk.add_bar(s, MARGIN, top, 0.14, bar_h, pal["accent"])
    _text(s, title, MARGIN + 0.5, top - 0.05, tw, th, size, pal, bold=True)
    y = top + th + 0.28
    if d.get("text"):
        _text(s, d["text"], MARGIN + 0.5, y, CONTENT_W - 1.1,
              _block_h(d["text"], CONTENT_W - 1.1, SIZE["lead"]), SIZE["lead"], pal, color=pal["muted"])
        y += _block_h(d["text"], CONTENT_W - 1.1, SIZE["lead"]) + 0.30
    if d.get("next"):
        _rule(s, pal, MARGIN + 0.5, y, 2.6, 0.03)
        _text(s, d["next"], MARGIN + 0.5, y + 0.22, CONTENT_W - 1.1,
              _lh(SIZE["body"]) + 0.06, SIZE["body"], pal, color=pal["accent"])
    return s



def slide_compare(prs, d, pal, ctx):
    """两栏原文对照：每栏 = 标签 + 小标题 + 原文（朱砂）+ 分析（灰）。

    为「同一问下两篇的写法对照」准备：栏内只放一句要害原文，分析不超过两句，
    这样 24pt 也排得下；要放第二段原文，就在 quote 里用换行分两段。
    """
    s = dk.add_slide(prs)
    _bg(s, pal)
    _header(s, d["title"], pal, d.get("kicker"))

    cols = d["columns"][:2]
    n = len(cols)
    gap = d.get("gap", 0.62)
    ws = d.get("widths")
    if ws and len(ws) == n:
        k = (CONTENT_W - gap * (n - 1)) / sum(ws)
        widths = [w * k for w in ws]
    else:
        widths = [(CONTENT_W - gap * (n - 1)) / n] * n
    q_size = d.get("quote_size", SIZE["body"])
    n_size = d.get("note_size", SIZE["small"])
    spacing = d.get("spacing", 1.22)

    def quote_h(c, w):
        return sum(dk.text_height_in("「" + q + "」", w - 0.34, q_size, FONT, True, spacing) + 0.06
                   for q in str(c["quote"]).split("\n"))

    blocks = max(_block_h(c["title"], widths[i], SIZE["lead"], bold=True) + 0.18
                 + quote_h(c, widths[i]) + 0.18
                 + _block_h(c["note"], widths[i], n_size) for i, c in enumerate(cols))
    bottom = FOOTER_TOP - 0.18
    if d.get("summary"):
        bottom -= _block_h(d["summary"], CONTENT_W, SIZE["body"]) + 0.34
    top = CONTENT_TOP + 0.04

    x = MARGIN
    for i, c in enumerate(cols):
        col_w = widths[i]
        if c.get("label"):
            _text(s, c["label"], x, top, col_w, _lh(SIZE["small"]) + 0.06, SIZE["small"],
                  pal, color=pal["accent"], bold=True)
            top_off = 0.40
        else:
            top_off = 0.0
        th = _block_h(c["title"], col_w, SIZE["lead"], bold=True)
        _text(s, c["title"], x, top + top_off, col_w, th, SIZE["lead"], pal, bold=True)
        y = top + top_off + th + 0.12
        _rule(s, pal, x, y, col_w, 0.03, pal["accent"])
        y += 0.16
        for q in str(c["quote"]).split("\n"):
            qh = _block_h("「" + q + "」", col_w - 0.34, q_size, bold=True)
            box = s.shapes.add_textbox(dk.Inches(x + 0.14), dk.Inches(y),
                                       dk.Inches(col_w - 0.14), dk.Inches(qh))
            tf = box.text_frame
            tf.word_wrap = True
            tf.auto_size = None
            tf.margin_left = tf.margin_right = dk.Inches(0.02)
            tf.margin_top = tf.margin_bottom = dk.Inches(0.02)
            _run_para(tf, [("「", True, i), (q, True, i), ("」", True, i)],
                      q_size, pal, spacing, first=True, underline=False,
                      plain_color=pal["ink"])
            dk.add_bar(s, x, y + 0.02, 0.05, qh - 0.06, pal["accent"])
            y += qh + 0.06
        y += 0.12
        _text(s, c["note"], x, y, col_w, _block_h(c["note"], col_w, n_size), n_size,
              pal, color=pal["muted"])
        x += col_w + gap

    if d.get("summary"):
        sh = _block_h(d["summary"], CONTENT_W, SIZE["body"])
        sum_y = FOOTER_TOP - 0.18 - sh
        _rule(s, pal, MARGIN, sum_y - 0.26, CONTENT_W, 0.02, pal["accent"])
        _text(s, d["summary"], MARGIN, sum_y, CONTENT_W, sh, SIZE["body"], pal, color=pal["ink"])
    return s


def slide_quote_rows(prs, d, pal, ctx):
    """原文 + 逐条拆解：上方一段原文（朱砂），下面每条「小标题 | 说明」。

    讲「这段话为什么能说服人」时用：原文整段照录在上，拆解在下一行一条，
    学生一眼能把「哪句话在干什么」对上。
    """
    s = dk.add_slide(prs)
    _bg(s, pal)
    _header(s, d["title"], pal, d.get("kicker"))

    q_size = d.get("quote_size", SIZE["body"] + 1)
    spacing = d.get("spacing", 1.20)
    quote = str(d["quote"])
    qh = dk.text_height_in("「" + quote + "」", CONTENT_W - 0.5, q_size, FONT, False, spacing) + 0.22

    top = CONTENT_TOP + 0.02
    dk.add_bar(s, MARGIN, top + 0.04, 0.06, qh - 0.08, pal["accent"])
    box = s.shapes.add_textbox(dk.Inches(MARGIN + 0.26), dk.Inches(top),
                               dk.Inches(CONTENT_W - 0.26), dk.Inches(qh))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.margin_left = tf.margin_right = dk.Inches(0.04)
    tf.margin_top = tf.margin_bottom = dk.Inches(0.04)
    _run_para(tf, [("「", True, 0), (quote, True, 0), ("」", True, 0)],
              q_size, pal, spacing, first=True, underline=False, plain_color=pal["ink"])

    y = top + qh + 0.22
    items = d["items"][:5]
    key_w = d.get("key_width", 1.75)
    txt_w = CONTENT_W - key_w - 0.30
    heights = [max(_block_h(it["key"], key_w, SIZE["small"], bold=True),
                   _block_h(it["text"], txt_w, SIZE["small"])) for it in items]
    anchor = d.get("anchor")
    bottom = FOOTER_TOP - 0.16
    anchor_h = 0.0
    if anchor:
        anchor_h = _block_h(anchor, CONTENT_W, SIZE["body"]) + 0.34
        bottom -= anchor_h
    gap = max(0.08, min(0.22, (bottom - y - sum(heights)) / max(1, len(items) - 1)))
    for i, it in enumerate(items):
        h = heights[i]
        _text(s, it["key"], MARGIN, y + 0.02, key_w,
              _block_h(it["key"], key_w, SIZE["small"], bold=True), SIZE["small"],
              pal, color=pal["accent"], bold=True)
        _text(s, it["text"], MARGIN + key_w, y, txt_w,
              _block_h(it["text"], txt_w, SIZE["small"]), SIZE["small"], pal, color=pal["ink"])
        if i < len(items) - 1:
            _rule(s, pal, MARGIN + key_w, y + h + gap / 2, txt_w)
        y += h + gap

    if anchor:
        ah = _block_h(anchor, CONTENT_W, SIZE["body"])
        ay = FOOTER_TOP - 0.16 - ah
        _rule(s, pal, MARGIN, ay - 0.22, CONTENT_W, 0.02, pal["accent"])
        _text(s, anchor, MARGIN, ay, CONTENT_W, ah, SIZE["body"], pal, color=pal["ink"])
    return s


BUILDERS = {
    "cover": slide_cover,
    "quote": slide_quote,
    "rows": slide_rows,
    "hints": slide_hints,
    "read": slide_read,
    "original": slide_original,
    "chain": slide_chain,
    "columns": slide_columns,
    "table": slide_table,
    "ask": slide_ask,
    "notes": slide_notes,
    "end": slide_end,
    "compare": slide_compare,
    "quote_rows": slide_quote_rows,
}


# ---------------------------------------------------------------- 编排

def render(prs, spec: dict):
    pal = palette(spec)
    meta = spec.get("meta", {})
    slides = spec.get("slides", [])
    if not slides:
        raise ValueError("spec 里没有任何 slides")

    for i, d in enumerate(slides, 1):
        kind = d.get("type")
        if kind not in BUILDERS:
            raise ValueError(f"第 {i} 页的类型 {kind!r} 不认识，可选：{'、'.join(BUILDERS)}")
        if kind in ("cover", "end"):
            d = {**{k: meta.get(k) for k in ("textbook", "presenter", "class_name", "date")}, **d}
        s = BUILDERS[kind](prs, d, pal, {"page": i, "total": len(slides), "meta": meta})
        if kind not in ("cover", "end"):
            _footer(s, pal, i, len(slides), meta.get("title", ""))
        if d.get("notes"):
            # 演讲者备注：放映时在「演示者视图」里可见，观众看不到
            s.notes_slide.notes_text_frame.text = str(d["notes"])
    return prs
