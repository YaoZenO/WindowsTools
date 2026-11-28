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

# 截图素材：仓库自带样本 + 几篇临时文档，让结果表看起来不是只有一行
python3 - <<'PY'
import os
docs = "/tmp/docs"
os.makedirs(docs, exist_ok=True)
items = {
    "2026年度规划.md": "# 年度规划\n\n本年度重点是把索引服务的覆盖率提到八成，文档与发票归档同步推进。\n",
    "会议纪要-11月.txt": "会议纪要\n\n讨论文档归档流程，决定下月起所有发票扫描件统一命名。\n",
    "差旅报销说明.md": "差旅报销\n\n发票抬头必须是单位全称，电子发票请附上行程单。\n",
    "合同模板.txt": "服务合同\n\n甲乙双方就文档整理服务达成如下约定。\n",
    "读书笔记.md": "读书笔记\n\n第二章节讲到检索系统的倒排索引结构。\n",
}
for name, text in items.items():
    with open(os.path.join(docs, name), "w", encoding="utf-8") as fh:
        fh.write(text)
print("素材", len(items), "篇")
PY
python3 "$REPO/file-search/ftsearch.py" index "$REPO/file-search/samples" /tmp/docs \
    >/tmp/index.log 2>&1
tail -1 /tmp/index.log

shot() {
  name="$1"; query="$2"; geom="$3"; mode="$4"; style="$5"; page="$6"; sysdark="${7:-0}"
  # 每个场景按窗口尺寸单独起一块屏幕，截图就不会带黑边
  W="${geom%x*}"; H="${geom#*x}"
  pkill -f "Xvfb $SCREEN" 2>/dev/null
  sleep 1
  Xvfb "$SCREEN" -screen 0 "${W}x${H}x24" >/tmp/xvfb.log 2>&1 &
  sleep 2
  python3 "$REPO/dev/gui_shot.py" "$query" "$geom" "$mode" "$style" "$page" "$sysdark" \
      >"/tmp/log_$name.log" 2>&1 &
  P=$!
  sleep 5
  xwd -root -silent > "$WORK/$name.xwd" 2>/dev/null \
      && convert "$WORK/$name.xwd" "$WORK/$name.png" \
      && echo "已截图 $name"
  kill $P 2>/dev/null
  sleep 1
}

SHOW_SYSTEM_THEME=1 shot s_search_light "文档" "1200x760" light mac search
SHOW_SYSTEM_THEME=1 shot s_search_dark  "文档" "1200x760" dark  mac search
SHOW_SYSTEM_THEME=1 shot s_empty        ""     "1200x760" light mac search
SHOW_SYSTEM_THEME=1 shot s_theme_light  ""     "1200x760" light mac theme
SHOW_SYSTEM_THEME=1 shot s_theme_dark   ""     "1200x760" dark  mac theme
SHOW_SYSTEM_THEME=1 shot s_settings     ""     "1200x760" light mac settings
SHOW_SYSTEM_THEME=1 shot s_compact      "文档" "1200x760" light compact search
SHOW_SYSTEM_THEME=1 shot s_compact_dark "文档" "1200x760" dark  compact search
SHOW_SYSTEM_THEME=1 shot s_small        "文档" "980x620"  light mac search

pkill -f "Xvfb $SCREEN" 2>/dev/null
echo "--- 异常检查 ---"
grep -il "traceback\|TclError" /tmp/log_*.log 2>/dev/null || echo "无异常"
