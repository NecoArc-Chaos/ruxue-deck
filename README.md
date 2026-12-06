# 道理，是怎样讲透的 · 课前演讲 PPT

《论语》十二章 ·《大学之道》·《人皆有不忍人之心》。

**6 页 / 约 4 分钟 / 最小字号 24pt**（老师要求 ≥24pt），宣纸白配色，拿去就能投。
只有一个成品：`out/ruxue.pptx`。

主轴是统编版选择性必修上册第二单元第 5 课《学习提示》**第五段**的三个问题，严格按序讲：
**① 怎么讲道理 → ② 塑造了什么 → ③ 跟今天的关系**。

[![CI](https://github.com/NecoArc-Chaos/ruxue-deck/actions/workflows/ci.yml/badge.svg)](https://github.com/NecoArc-Chaos/ruxue-deck/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-0F6E5C.svg)](LICENSE)
[![Pages](https://img.shields.io/badge/pages-6-9E2B25.svg)](#六页怎么排)
[![Min font](https://img.shields.io/badge/min%20font-24pt-9E2B25.svg)](#三条硬约束)

![封面](docs/assets/s1.png)

---

## 交付物

| 文件 | 说明 |
| --- | --- |
| `out/ruxue.pptx` | **成品，只有这一个**，直接投屏 |
| `out/ruxue-long.png` | 预览长图：5 页竖排，手机上滑一遍就是全套 |
| `out/preview/slide-1~6.png` | 逐页图，改稿时看这个 |
| `docs/讲稿.md` | 逐字口播稿（约 1010 字，4 分钟），含停顿与删法 |
| `content/ruxue.json` | 全部内容的唯一来源，改这里重跑即可 |

重新生成：

```bash
pip install -r requirements.txt
python build.py content/ruxue.json --render
```

---

## 六页怎么排

| # | 版式 | 页面 | 时长 |
| --- | --- | --- | --- |
| 1 | `cover` | 封面：道理，是怎样讲透的 | 20s |
| 2 | `original`（stack） | **三层追问**：第 5 段拆三行，三色标画 + 一句过渡 | 30s |
| 3 | `table` | **① 论述之巧**：定调子 / 搭积木 / 破执念 | 85s |
| 4 | `columns` | **② 精神塑造**：三个角——凭什么 / 怎么做 / 做到哪 | 65s |
| 5 | `columns` | **③ 今日启示**：理性的共情 / 向内的定力 | 60s |
| 6 | `end` | 收束：把话说透，把根扎稳，把路铺远 | 20s |

## 每次推送自动发预览版

推一次 `main`，CI 就跑一遍构建，把成品发成一个滚动预发布版本，地址固定：

**https://github.com/NecoArc-Chaos/ruxue-deck/releases/tag/preview**

| 附件 | 用途 |
| --- | --- |
| `ruxue.pptx` | 直接投屏，备注里有讲稿提示 |
| `ruxue-long.png` | 预览长图，不下载也能从头看到尾 |

同一个 tag 每次覆盖，链接恒定。长图直接嵌在 Release 说明里，点开滑一遍就是全套。

本地等效：

```bash
make long       # 出预览长图 out/ruxue-long.png
make pack       # 长图 + 发布说明
make release    # 推到同一个 preview 版本（需要 gh 已登录）
```

---

## 三条硬约束

1. **最小字号 24pt**——教室大屏 8–12 米外要看清。`build.py` 逐 run 检查（表格也查），低于 24 直接报错退出。
2. **单页不超过 220 字**——超了报「文字过密」。放不下就删字，不许缩字号；短稿可用 `--max-chars` 放宽，字号下限不动。
3. **不留疑问**——页面上出现的问题，必须有答案。

---

## 内容设计的几个决定

### 为什么是六页

封面之外五页：一页立靶子，三页各答一问，一页收。
第 2 页只放课本原话并划三处，作用是让全班先看清任务在哪——不解释、不评论，结论留给后面三页。
不铺写作背景、不做字词细读、不设复习页：两三分钟的课前演讲里，那些只会冲散主线。

### 第 2 页的三处为什么只划这么短

划整句会把版面占满，划三个词组（论述之巧 / 精神塑造 / 现实启示）才像手指点过去。
`marks[].phrase` 必须是原文子串，抄错一个字构建就报错——顺手防了手打改课本。

### 第 2 页为什么拆成三行

课本那段话本身就是三个分句，正好对三问。整段照录会挤成一坨，划三处又会让手指无处落；
所以按「；」拆成三行，每行只亮一处，各用一种颜色（朱砂 / 靛青 / 苔绿）——后面的
①②③ 沿用同一套颜色，全场只有这一页用三色，别处仍只用一个强调色。

原文一个字没删，`marks[].phrase` 必须是原文子串，抄错一个字构建就报错。

### 为什么第 3 页用表而不是三张卡

三张卡要写「形式 / 手法 / 力量」三行，正中下怀地把版面撑爆（实测 24pt 下每栏只放得下 9 字一行）。
改成四列表：篇目 / 形式 / 手法 / 力量，一格一个短句，比卡片好读，也不会挤。
内容仍是各说它凭什么让人信：论语给结论，大学给次序，孟子给现场。

### 为什么第 3 页是「三个缺口」

「塑造民族精神」最容易讲虚。这里拆成三问：善凭什么成立（孟子）、善怎么落到言行（孔子）、善推到哪儿（《大学》）。
三篇各补一个缺口，合起来才成立；补不齐，「向善」就只是别人对你的要求。

### 为什么第 4 页不讲具体做法

「要孝顺、要早起」不用说也懂。留下两样能迁移的能力：开口前换一次位，遇事往内看（自省，不是自责）。
落点在「力气花在还能改的地方」，不说教，也不喊口号。

### 第 5 页为什么不设互动

没有提问、没有「请大家记住」、没有停 60 秒动笔。收在三句分工上，说完就下台。

---

## 怎么改

### 换演讲人 / 班级 / 日期

改 `content/ruxue.json` 顶部的 `meta`，封面自动取用：

```json
"meta": {
  "presenter": "你的名字",
  "class_name": "高二(3)班",
  "date": "2026-12-08"
}
```

### 换配色

顶层 `"palette"`：`paper`（宣纸白，当前）/ `ink`（暗室、礼堂）。

### 改单页内容

对照 [docs/内容格式.md](docs/内容格式.md) 改 JSON 对应页，重跑 `build.py`。自检不过就删字，别动字号。

---

## 自检

```bash
python build.py content/ruxue.json --render
```

全绿输出：

```
道理，是怎样讲透的 · 6 页 · 单页 69–159 字 · 字号 24–64pt
  ✓ 自检通过：无越界、无溢出、不压页脚、字号均 ≥24pt、单页 ≤220 字
```

六项检查：越界 / 文字溢出 / 表格溢出 / 字号过小 / 文字过密 / 压页脚。
压页脚这项是白底版新加的：正文块下沿越过 6.80 英寸就会贴页脚，必须让质检兜住。

---

## 仓库结构

```
content/ruxue.json      # 唯一内容源（6 页）
content/_template.json  # 8 页模板骨架，新建课文从这里抄
build.py                # 构建 + 自检 + --pages / --max-chars
theme.py                # 版式与纵向节奏常量
deckkit.py / measure.py # 底层绘制与文字量算
bin/                    # new-deck / ppt2png / preview-sheet / release-notes / publish-preview
tests/                  # 30 项回归
docs/讲稿.md            # 逐字口播稿
```

---

## 这是从模板 fork 来的

`content/_template.json` 是 8 页通用骨架（`cover → quote → rows → hints → columns → table → ask → end`）。
新建别的课文时抄它；本稿是 6 页的特例，不要按模板扩回 8 页。

---

## License

MIT
