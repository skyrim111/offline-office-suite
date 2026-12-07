#!/usr/bin/env bash
# =============================================================================
# 离线办公系统 —— Linux 启动器（新增文件，原「启动系统.bat」未作任何改动）
# -----------------------------------------------------------------------------
# 用法：
#   ./启动系统-Linux.sh                 图形界面启动（与 Windows 启动器等价）
#   ./启动系统-Linux.sh --headless      无界面启动，同时开放 CDP 端口供自动化自检
#   AUDIT_PORT=9337 ./启动系统-Linux.sh --headless        自定义 CDP 端口
#   AUDIT_BROWSER=/path/to/chrome ./启动系统-Linux.sh      指定浏览器可执行文件
#
# 说明：本机（银河麒麟 / aarch64）实测可用的是 360 安全浏览器 Chromium 126；
#       --headless=new 会核心转储，故固定使用保守参数 --headless。
# =============================================================================
set -e

HERE="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
HTML="$HERE/离线办公系统.html"
PORT="${AUDIT_PORT:-9336}"

if [ ! -f "$HTML" ]; then
  echo "错误：未找到主程序 $HTML" >&2
  echo "请确认三个分卷已解压到同一个「离线办公系统」文件夹。" >&2
  exit 1
fi

BROWSER="${AUDIT_BROWSER:-}"
if [ -z "$BROWSER" ]; then
  for c in \
    "$HERE/browser/chrome" "$HERE/chromium/chrome" "$HERE/浏览器/chrome" \
    /opt/browser360/browser360 \
    /opt/qianxin.com/qaxbrowser/qaxbrowser \
    /usr/bin/microsoft-edge /usr/bin/google-chrome \
    /usr/bin/chromium /usr/bin/chromium-browser; do
    if [ -x "$c" ]; then BROWSER="$c"; break; fi
  done
fi
if [ -z "$BROWSER" ]; then
  echo "错误：未找到 Chromium 系浏览器，请用 AUDIT_BROWSER 指定可执行文件。" >&2
  exit 1
fi

# 360 安全浏览器需要加载自带的库目录
if [ "$BROWSER" = "/opt/browser360/browser360" ] && [ -d /opt/browser360 ]; then
  export LD_LIBRARY_PATH="/opt/browser360${LD_LIBRARY_PATH:+:$LD_LIBRARY_PATH}"
fi

ARGS=(
  --no-sandbox --disable-gpu --disable-software-rasterizer
  --disable-dev-shm-usage --no-zygote --disable-breakpad --disable-crash-reporter
  --no-first-run --no-default-browser-check
  "--user-data-dir=${TMPDIR:-/tmp}/audit-office-profile-$PORT"
)
# 注：不再传 --allow-file-access-from-files。程序资源全部经 script 标签与
#     Blob 在内存中加载，实测（Edge/Chromium 同一内核）不传该参数功能完全正常，
#     命令行里保留它只会被安全软件当成「降低浏览器安全等级」的迹象。
# 注：--no-sandbox / --no-zygote 为麒麟 aarch64 下浏览器正常启动所必需，
#     仅在 Linux 启动器中出现，Windows 启动器不使用。
HEADLESS=0
if [ "${1:-}" = "--headless" ]; then
  # 仅无界面自检时才开放本机调试端口；日常图形界面启动不监听任何端口
  ARGS=("--headless" "--remote-debugging-port=$PORT" "${ARGS[@]}")
  HEADLESS=1
fi

echo "浏览器  ：$BROWSER"
echo "主程序  ：file://$HTML"
echo "CDP 端口：$PORT"
if [ "$HEADLESS" = 1 ]; then echo "模式    ：headless（无界面，不会显示窗口）"; fi
echo "------------------------------------------------------------"

exec "$BROWSER" "${ARGS[@]}" "file://$HTML"
