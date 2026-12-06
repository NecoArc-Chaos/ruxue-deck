PY ?= python3
DECK ?= content/ruxue.json
TAG ?= preview

.PHONY: help doctor test build preview long pack all release clean

help:
	@echo "make build    生成 $(DECK) 并自检"
	@echo "make preview  生成 + 渲染逐页 PNG 到 out/preview/"
	@echo "make long     把逐页图拼成一张预览长图 out/ruxue-long.png"
	@echo "make pack     长图 + 发布说明（Release 的两个附件）"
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

MAXCHARS ?= 400

build:
	@$(PY) build.py $(DECK) --max-chars $(MAXCHARS)

preview:
	@$(PY) build.py $(DECK) --max-chars $(MAXCHARS) --render

long: preview
	@$(PY) bin/preview-sheet out/preview /dev/null --long-only --long out/ruxue-long.png

pack: long
	@$(PY) bin/release-notes out/*.report.json > out/release-notes.md
	@echo "→ out/release-notes.md"

release: pack
	@./bin/publish-preview --tag $(TAG) --notes out/release-notes.md

all: doctor test preview

clean:
	@rm -rf out __pycache__ tests/__pycache__
