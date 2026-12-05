#!/usr/bin/env bash
# 内部公共函数：PPTX → PDF。被 ppt2pdf / ppt2png source。
# 用法：source "$(dirname "$0")/_render.sh"

# 依次寻找 LibreOffice：$SOFFICE → 常见安装路径 → PATH
_lo_bin() {
  if [ -n "${SOFFICE:-}" ] && [ -x "$SOFFICE" ]; then echo "$SOFFICE"; return 0; fi
  local c
  for c in /usr/lib/libreoffice/program/soffice.bin \
           /usr/lib64/libreoffice/program/soffice.bin \
           /Applications/LibreOffice.app/Contents/MacOS/soffice \
           "/c/Program Files/LibreOffice/program/soffice.exe"; do
    [ -x "$c" ] && { echo "$c"; return 0; }
  done
  command -v soffice.bin || command -v soffice || command -v libreoffice || return 1
}

LO_PROFILE="${LO_PROFILE:-${TMPDIR:-/tmp}/yuwen-deck-lo}"
LOCK="${LO_PROFILE}.lock"

_lo_warm() {
  # 全新 profile 的第一次转换在部分环境（容器 / proot）里会直接失败，先空跑一次预热
  if [ ! -d "$LO_PROFILE/user" ]; then
    "$( _lo_bin )" -env:UserInstallation="file://$LO_PROFILE" --headless --terminate_after_init \
      >/dev/null 2>&1 || true
  fi
}

# pptx_to_pdf <input.pptx> <outdir>  → 打印生成的 PDF 路径
pptx_to_pdf() {
  local src outdir base pdf attempt so
  src="$1"; outdir="$2"
  base="$(basename "${src%.*}")"
  pdf="$outdir/$base.pdf"
  mkdir -p "$outdir"
  rm -f "$pdf"

  so="$(_lo_bin)" || { echo "未找到 LibreOffice（可设置 SOFFICE 指向 soffice.bin）" >&2; return 1; }
  _lo_warm

  for attempt in 1 2 3; do
    # 串行化：并发转换会抢同一个 profile，导致空输出
    flock -w 300 9 || { echo "等待渲染锁超时" >&2; return 1; }
    "$so" -env:UserInstallation="file://$LO_PROFILE" --headless --norestore \
      --nodefault --nolockcheck --convert-to pdf --outdir "$outdir" "$src" \
      >/tmp/lo-convert.log 2>&1 9>&-
    if [ -f "$pdf" ]; then printf '%s\n' "$pdf"; return 0; fi
    echo "转换失败（第 $attempt/3 次），重建配置后重试…" >&2
    rm -rf "$LO_PROFILE/user"
    _lo_warm
  done
  echo "PPTX 转 PDF 失败：" >&2
  tail -n 5 /tmp/lo-convert.log >&2 2>/dev/null
  return 1
}
