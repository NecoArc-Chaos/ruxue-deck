PY ?= python3
DECK ?= content/quanxue.json

.PHONY: help doctor test build preview all clean

help:
	@echo "make build    生成 $(DECK) 并自检"
	@echo "make preview  生成 + 渲染逐页 PNG 到 out/preview/"
	@echo "make test     回归测试"
	@echo "make doctor   环境体检"
	@echo "make all      测试 + 构建 + 出图"
	@echo ""
	@echo "换课文：make preview DECK=content/chibi.json"

doctor:
	@./bin/ppt-doctor

test:
	@$(PY) -m unittest discover -s tests -v

build:
	@$(PY) build.py $(DECK)

preview:
	@$(PY) build.py $(DECK) --render

all: test preview

clean:
	@rm -rf out __pycache__ tests/__pycache__
