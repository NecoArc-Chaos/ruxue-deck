# 高中语文课前演讲 PPT 模板

**Fork 一份，改一页 JSON，五分钟出一套能上大屏的课前演讲。**

内容与版式彻底分开：你只写「说什么」，字号、间距、断行、留白全部由模板算。
**全篇最小字号 24pt** 是硬约束，写超了会直接报错，不会悄悄缩成看不清的小字。

![封面](docs/assets/cover.png)

## 为什么钉死 24pt

教室大屏的观看距离通常在 8–12 米，24pt 在 16:9 页面上约等于 0.33 英寸字高，
投影后在最后一排大约还有 10 角分视角，是「能看清」的下限。
所以本模板：

- 字号只有 5 档：24 / 26 / 28 / 40 / 64，不允许临时加一档 22
- 内容放不下时 **改内容、拆页**，不许缩字号——`build.py` 会拦住你
- 单页上限 220 字，超了就报「文字过密」

## 快速开始

```bash
git clone https://github.com/NecoArc-Chaos/yuwen-deck.git
cd yuwen-deck
pip install -r requirements.txt

# 1. 从模板复制一份内容
bin/new-deck 赤壁赋

# 2. 改 content/赤壁赋.json（占位文字全换成你的讲稿）

# 3. 生成 + 自检 + 出图
python build.py content/赤壁赋.json --render
open out/preview/          # 逐页 PNG，投屏前先自己看一遍
```

渲染需要 LibreOffice 与 poppler（`sudo apt install libreoffice-impress poppler-utils fonts-noto-cjk`）。
`python deckkit.py --help` 只做质检；`bin/ppt-doctor` 体检整条链路。

## 页面类型

JSON 里每页写一个 `type`，八种够用：

| type | 用途 | 关键字段 |
| --- | --- | --- |
| `cover` | 封面 | `title` `subtitle` `textbook` |
| `quote` | 名句开篇 / 名句品读，遇到分号自动断成对偶两行 | `text` `source` `note` |
| `rows` | 课文回顾：三句话想起这篇课文 | `title` `items[]` |
| `hints` | **教材「学习提示」**：3 条，`point` 是自己概括、`quote` 是教材原句（自动加「」） | `title` `items[]` |
| `read` | 选句精读：原句放大 + 逐条批注（引文片段 \| 说明） | `title` `text` `source` `gloss[]` |
| `columns` | 结构梳理：三段并列 + 一句归纳 | `title` `columns[]` `summary` |
| `table` | 重点字词 / 对比 | `header` `rows[][]` |
| `ask` | 讨论题，留白多，方便现场回答 | `title` `questions[]` |
| `end` | 结语 + 下节预告 | `title` `text` `next` |

最小可用的一页：

```json
{
  "type": "hints",
  "kicker": "教材 · 学习提示",
  "title": "学习提示划了三处重点",
  "items": [
    {"label": "提示一", "point": "比喻连缀，层层推进", "detail": "青、冰、轮、木、金，一层深过一层。"},
    {"label": "提示二", "point": "骈散结合，多用对偶", "detail": "「锲而不舍，金石可镂」，句式整齐。"},
    {"label": "提示三", "point": "通假与词类活用", "detail": "「輮」通「煣」，「上」「下」作状语。"}
  ]
}
```

完整字段见 [docs/内容格式.md](docs/内容格式.md)，版式常数见 [docs/版式规范.md](docs/版式规范.md)，
五分钟讲稿骨架见 [docs/讲稿结构.md](docs/讲稿结构.md)。

## 八页骨架

课前演讲 5 分钟，用这套顺序最稳：

1. `cover` 封面
2. `quote` 先读一句原文（把注意力拉回来）
3. `rows` 三句话回顾课文
4. `hints` 教材学习提示的三处重点 ← 本套模板的重心
5. `columns` 结构梳理
6. `table` 三五个必考字词
7. `ask` 留三个问题
8. `end` 一句收束 + 下节预告

`content/quanxue.json` 是《劝学》的完整成品；`content/ruxue.json` 是本次的
《论语》十二章·《大学之道》·《人皆有不忍人之心》三篇综合稿（12 页 / 约 8 分钟、暗底 ink 配色、含写作背景、原文例证、关键词与行文逻辑，
配套讲稿见 [docs/讲稿-儒学三篇.md](docs/讲稿-儒学三篇.md)）。

![学习提示](docs/assets/hints.png)

## 自检规则

`build.py` 每次生成后自动跑 `deckkit.qa()`，四类问题零容忍：

| 检查 | 含义 |
| --- | --- |
| 越界 | 元素超出画布或压到边距外 |
| 文字溢出 | 按真实字形度量算出的高度超过文本框 |
| 字号过小 | 任何一处低于 24pt |
| 文字过密 | 单页超过 220 字 |

排版不是手写坐标：每块内容的框高由 `deckkit.text_height_in()` 按真实字形算出来，
剩余空间再用 `_distribute()` 平分做间距。所以改文案不会把版面撑破——撑破会报错。

## 配色

| palette | 场景 | 底色 | 强调 |
| --- | --- | --- | --- |
| `paper` | 明亮教室（默认） | 宣纸 `FDFCF7` | 朱砂 `9E2B25` |
| `ink` | 暗室 / 礼堂 | 墨 `17181B` | 赭 `E08573` |

JSON 顶层写 `"palette": "ink"` 即可整份切换。

## 给 AI 的接手说明

Fork 之后让 AI 干活，一句话就够：

> 读 README 和 docs/内容格式.md，按 content/quanxue.json 的结构，把《XX》写成 content/xx.json，
> 跑 `python build.py content/xx.json --render`，自检全绿后把预览图给我看。

规矩只有三条：**只改 content/ 下的 JSON**、**不许改 theme.py 里的 24pt**、**自检不过就改内容不要改字号**。

## License

MIT。讲稿内容与排版可随意取用。
