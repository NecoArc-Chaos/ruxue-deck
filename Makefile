PY ?= python3
DECK ?= content/ruxue.json
NAME ?= $(basename $(notdir $(DECK)))
TAG ?= preview

.PHONY: help doctor test build build5 build6 preview sheet pack all release clean

help:
	@echo "make build    生成 $(DECK) 并自检"
	@echo "make build5   生成 5 页 3.5 分钟版（三重思考）"
	@echo "make build6   生成 6.5 分钟快闪版（7 页：框架 + ①②③ + 交卷记笔记页）"
	@echo "make preview  生成 + 渲染逐页 PNG 到 out/preview/"
	@echo "make sheet    逐页图 → 缩略总览 out/preview-sheet.png + 预览长图 out/ruxue-long.png"
	@echo "make pack     缩略图 + 逐页图压缩包（Release 的两个附件）"
	@echo "make release  打包后推到 GitHub Release（滚动 tag: $(TAG)）"
	@echo "make test     回归测试"
	@echo "make doctor   环境体检（字体/渲染工具/端到端出图）"
	@echo "make all      体检 + 测试 + 构建 + 出图"
	@echo ""
	@echo "换课文：make preview DECK=content/chibi.json"

doctor:
	@./bin/ppt-doctor

test:
	@$(PY) -m unittest discover -s tests -v

build:
	@$(PY) build.py $(DECK)

build5:
	@$(PY) build.py content/ruxue-5p.json --name ruxue-5p --max-chars 260 --out out/5p --render

build6:
	@$(PY) build.py $(DECK) --pages 1,2,4,5,8,9,10 --name $(NAME)-6min

preview:
	@$(PY) build.py $(DECK) --render

sheet: preview
	@$(PY) bin/preview-sheet out/preview out/preview-sheet.png --zip out/preview-pages.zip --long out/ruxue-long.png

pack: sheet build5
	@$(PY) bin/preview-sheet out/5p/preview out/5p/ruxue-5p-sheet.png --cols 2 --width 760 \
		--zip out/5p/ruxue-5p-pages.zip --long out/5p/ruxue-5p-long.png
	@$(PY) bin/release-notes out/*.report.json out/5p/*.report.json > out/release-notes.md
	@echo "→ out/release-notes.md"

release: pack
	@./bin/publish-preview --tag $(TAG) --notes out/release-notes.md

all: doctor test preview

clean:
	@rm -rf out __pycache__ tests/__pycache__
