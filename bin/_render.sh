#!/usr/bin/env bash
# 内部公共函数：PPTX → PDF。被 ppt2pdf / ppt2png source。
# 用法：source "$(dirname "$0")/_render.sh"

# 依次寻找 LibreOffice：$SOFFICE → 常见安装路径（Linux/macOS/MSYS2-Win）→ PATH
_lo_bin() {
  if [ -n "${SOFFICE:-}" ] && [ -x "$SOFFICE" ]; then echo "$SOFFICE"; return 0; fi
  local c
  for c in /usr/lib/libreoffice/program/soffice.bin \
           /usr/lib64/libreoffice/program/soffice.bin \
           /usr/bin/soffice \
           /Applications/LibreOffice.app/Contents/MacOS/soffice \
           "/c/Program Files/LibreOffice/program/soffice.exe" \
           "/c/Program Files (x86)/LibreOffice/program/soffice.exe"; do
    [ -x "$c" ] && { echo "$c"; return 0; }
  done
  command -v soffice.bin || command -v soffice || command -v libreoffice || return 1
}

LO_PROFILE="${LO_PROFILE:-${TMPDIR:-/tmp}/yuwen-deck-lo}"
LOCK="${LO_PROFILE}.lock"

# 可移植独占锁：串行化并发转换（抢同一 profile 会空输出）。
# 有 flock 用 flock（fd 9）；没有（macOS 默认）退回 mkdir 原子锁 + 轮询。
_acquire_lock() {
  if command -v flock >/dev/null 2>&1; then
    exec 9>"$LOCK" || return 1
    flock -w 300 9 || { echo "等待渲染锁超时" >&2; return 1; }
  else
    local i=0 lockdir="${LOCK}.d"
    while ! mkdir "$lockdir" 2>/dev/null; do
      i=$((i + 1))
      [ "$i" -ge 300 ] && { echo "等待渲染锁超时" >&2; return 1; }
      sleep 1
    done
    _MKDIR_LOCK="$lockdir"
  fi
}

_release_lock() {
  if command -v flock >/dev/null 2>&1; then
    exec 9>&- 2>/dev/null || true
  else
    [ -n "${_MKDIR_LOCK:-}" ] && rmdir "${_MKDIR_LOCK}" 2>/dev/null || true
    _MKDIR_LOCK=""
  fi
}

_lo_warm() {
  # 全新 profile 的第一次转换在部分环境（容器 / proot）里会直接失败，先空跑一次预热
  if [ ! -d "$LO_PROFILE/user" ]; then
    "$( _lo_bin )" -env:UserInstallation="file://$LO_PROFILE" --headless --terminate_after_init \
      >/dev/null 2>&1 || true
  fi
}

# pptx_to_pdf <input.pptx> <outdir>  → 打印生成的 PDF 路径
pptx_to_pdf() {
  local src outdir base pdf attempt so rc
  src="$1"; outdir="$2"
  base="$(basename "${src%.*}")"
  pdf="$outdir/$base.pdf"
  mkdir -p "$outdir"
  rm -f "$pdf"

  so="$( _lo_bin )" || { echo "未找到 LibreOffice（可设置 SOFFICE 指向 soffice.bin）" >&2; return 1; }
  _lo_warm

  for attempt in 1 2 3; do
    # 串行化：并发转换会抢同一个 profile，导致空输出
    _acquire_lock || return 1
    "$so" -env:UserInstallation="file://$LO_PROFILE" --headless --norestore \
      --nodefault --nolockcheck --convert-to pdf --outdir "$outdir" "$src" \
      >/tmp/lo-convert.log 2>&1
    rc=$?
    _release_lock
    [ $rc -eq 0 ] && [ -f "$pdf" ] && { printf '%s\n' "$pdf"; return 0; }
    echo "转换失败（第 $attempt/3 次），重建配置后重试…" >&2
    rm -rf "$LO_PROFILE/user"
    _lo_warm
  done
  echo "PPTX 转 PDF 失败：" >&2
  tail -n 5 /tmp/lo-convert.log >&2 2>/dev/null
  return 1
}
