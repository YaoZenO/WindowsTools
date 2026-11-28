#!/bin/sh
# ============================================================
#  本地全文检索  —— Linux 图形界面启动器
#  适用于：银河麒麟 V10、中标麒麟(NeoKylin)、UOS、Ubuntu、Debian
#  作用与 Windows 版里的「启动检索.vbs」完全相同
# ============================================================

DIR=$(cd "$(dirname "$0")" && pwd)
cd "$DIR" || exit 1

PY=""
for candidate in "$DIR/.venv/bin/python3" "$DIR/.venv/bin/python" python3 python; do
    if command -v "$candidate" >/dev/null 2>&1; then
        PY="$candidate"
        break
    fi
done

if [ -z "$PY" ]; then
    echo "没有找到 python3，请先安装："
    echo "  银河麒麟 V10 / UOS / Ubuntu / Debian："
    echo "      sudo apt install python3 python3-tk"
    echo "  中标麒麟 / NeoKylin（RPM 系）："
    echo "      sudo yum install python3 python3-tkinter"
    echo
    echo "装完再运行本脚本。详见同目录的「安装步骤-麒麟.txt」。"
    exit 1
fi

if [ -z "$1" ]; then
    if [ -z "$DISPLAY" ] && [ -z "$WAYLAND_DISPLAY" ]; then
        echo "当前没有图形会话，界面打不开。命令行仍然可用："
        echo "  $PY \"$DIR/ftsearch.py\" index ~/资料"
        echo "  $PY \"$DIR/ftsearch.py\" search 关键词"
        exit 1
    fi
fi

if ! "$PY" -c "import tkinter" >/dev/null 2>&1; then
    echo
    echo "这个 Python 缺少 tkinter（图形界面库），界面打不开："
    echo "    $PY"
    echo "安装方法："
    echo "  银河麒麟 V10 / UOS / Ubuntu：sudo apt install python3-tk"
    echo "  中标麒麟 / NeoKylin（RPM）：  sudo yum install python3-tkinter"
    echo
    echo "装好后重新运行本脚本。命令行检索不依赖 tkinter，仍可直接使用："
    echo "  $PY \"$DIR/ftsearch.py\" search 关键词"
    exit 1
fi

exec "$PY" "$DIR/ftsearch.py" "$@"
