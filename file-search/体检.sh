#!/bin/sh
# ============================================================
#  本地全文检索  —— Linux 环境体检
#  逐项检查：Python 版本、SQLite FTS5、tkinter、中文显示依赖、离线解析库
# ============================================================

DIR=$(cd "$(dirname "$0")" && pwd)
cd "$DIR" || exit 1

echo "=========================================="
echo "   全文检索  环境体检（Linux）"
echo "=========================================="
echo "程序目录：$DIR"
echo "系统：$(uname -srm)"
if [ -f /etc/os-release ]; then
    echo "发行版：$(. /etc/os-release; echo "$PRETTY_NAME")"
fi
echo

PY=""
for candidate in "$DIR/.venv/bin/python3" "$DIR/.venv/bin/python" python3 python; do
    if command -v "$candidate" >/dev/null 2>&1; then
        PY="$candidate"
        break
    fi
done

if [ -z "$PY" ]; then
    echo "[X] 没有找到 python3"
    echo "    银河麒麟/UOS/Ubuntu：sudo apt install python3 python3-tk"
    echo "    中标麒麟（RPM 系）：  sudo yum install python3 python3-tkinter"
    exit 1
fi

echo "[OK] Python：$PY"
"$PY" -c "import sys; print('     版本：' + sys.version.split()[0])"
"$PY" -c "import sqlite3; print('     SQLite：' + sqlite3.sqlite_version)"
echo

if "$PY" -c "import sqlite3; sqlite3.connect(':memory:').execute('create virtual table t using fts5(x)')" 2>/dev/null; then
    echo "[OK] SQLite FTS5 可用（全文索引的核心）"
else
    echo "[X] SQLite 没有编译 FTS5，无法建立索引"
    echo "    Debian 系可尝试：sudo apt install --reinstall libsqlite3-0 python3"
fi

if "$PY" -c "import tkinter; print('[OK] tkinter ' + str(tkinter.TkVersion) + '（图形界面可用）')" 2>/dev/null; then
    :
else
    echo "[X] 缺少 tkinter"
    echo "    Debian 系：sudo apt install python3-tk"
    echo "    RPM 系：  sudo yum install python3-tkinter"
fi

if ( cd "$DIR" && "$PY" -c "import sys, os; sys.path.insert(0, os.path.join(os.getcwd(), 'lib')); import pypdf, xlrd, olefile; print('[OK] 解析库就绪：pypdf ' + pypdf.__version__ + ' / xlrd ' + xlrd.__version__ + ' / olefile ' + olefile.__version__)" ) 2>/dev/null; then
    :
else
    echo "[X] lib 目录缺失或被破坏，请重新解压整个压缩包"
fi

if [ -z "$DISPLAY" ] && [ -z "$WAYLAND_DISPLAY" ]; then
    echo "[!] 当前没有图形会话（DISPLAY 为空）"
    echo "    界面打不开，但命令行功能正常——这不是故障。"
    echo
    echo "------------------------------------------"
    echo "图形界面自检：已跳过（无显示环境）"
    echo "------------------------------------------"
    echo "要到带桌面的环境（如麒麟桌面版）启动界面，"
    echo "或在服务器上先装图形会话再运行。"
    echo
    echo "命令行自检（索引库状态）："
    "$PY" "$DIR/ftsearch.py" stats
    exit 0
fi

echo
echo "------------------------------------------"
echo "正在运行界面自检（不会弹出窗口）……"
echo "------------------------------------------"
"$PY" "$DIR/ftsearch.py" selftest
if [ $? -ne 0 ]; then
    echo "[X] 自检未通过，把上面的报错信息发给我"
    exit 1
fi

echo
echo "一切正常。启动方式："
echo "    sh \"$DIR/启动检索.sh\""
echo "或给脚本加上执行权限后双击："
echo "    chmod +x \"$DIR/启动检索.sh\""
