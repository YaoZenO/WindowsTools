#!/bin/bash
# 在容器里用 Xvfb 渲染界面并截图（输出到 $WORK，默认 /work）
# 用法： docker exec wt bash /repo/dev/shot.sh
set -u

REPO="${REPO:-/repo}"
WORK="${WORK:-/work}"
SCREEN="${SCREEN:-:99}"
export HOME=/tmp/shots
rm -rf "$HOME"; mkdir -p "$HOME" "$WORK"
export DISPLAY="$SCREEN"
export PYTHONDONTWRITEBYTECODE=1

Xvfb "$SCREEN" -screen 0 1200x780x24 >/tmp/xvfb.log 2>&1 &
XPID=$!
sleep 2

python3 "$REPO/file-search/ftsearch.py" index "$REPO/file-search/samples" >/tmp/index.log 2>&1
tail -1 /tmp/index.log

shot() {
  name="$1"; query="$2"; geom="$3"; mode="$4"; style="$5"; sysdark="${6:-0}"
  python3 "$REPO/dev/gui_shot.py" "$query" "$geom" "$mode" "$style" "$sysdark" \
      >"/tmp/log_$name.log" 2>&1 &
  P=$!
  sleep 7
  xwd -root -silent > "$WORK/$name.xwd" 2>/dev/null \
      && convert "$WORK/$name.xwd" "$WORK/$name.png" \
      && echo "已截图 $name"
  kill $P 2>/dev/null
  sleep 1
}

shot ui_m_light  "文档" "1120x700" light modern  0
shot ui_m_dark   "文档" "1120x700" dark  modern  1
shot ui_c_light  "文档" "1120x700" light classic 0
shot ui_c_dark   "文档" "1120x700" dark  classic 1
shot ui_m_small  "文档" "900x560"  light modern  0

kill $XPID 2>/dev/null
echo "--- 异常检查 ---"
grep -il "traceback\|TclError" /tmp/log_*.log 2>/dev/null || echo "无异常"
