# -*- coding: utf-8 -*-
"""本地文档全文检索工具（Windows 7 及以上通用）。

兼容性目标：Python 3.8.10 起（Win7 官方支持的最后一个大版本），不依赖
SQLite 3.34 才有的 trigram 分词器，因此 Python 3.8 自带的 SQLite 3.31 也能检索中文。

用法：
    python ftsearch.py                 打开图形界面
    python ftsearch.py index <目录>...  命令行建立索引
    python ftsearch.py search <关键词>  命令行检索
    python ftsearch.py stats           查看索引规模
    python ftsearch.py selftest        界面自检（不显示窗口）

索引文件默认存放位置：
  Windows  %LOCALAPPDATA%\\FileSearch\\index.db
  Linux    ~/.local/share/FileSearch/index.db（遵循 XDG 规范）
正文抽取：纯文本/Office 2007+/PDF 只用标准库与 pypdf；97-2003 与 WPS 的老格式
（doc/xls/ppt/wps/et/dps）由同目录 lib 下的 olefile、xlrd 完成，均为纯 Python，免安装。
本文件同时兼容 Windows（7/10/11）与 Linux（银河麒麟、中标麒麟、UOS、Ubuntu）。
"""

import json
import math
import os
import queue
import re
import sqlite3
import struct
import subprocess
import sys
import threading
import time
import zipfile
import zlib
from pathlib import Path

APP_TITLE = "本地全文检索"
APP_VERSION = "2.1"
SCHEMA_VERSION = "2"

IS_WINDOWS = sys.platform.startswith("win")
IS_MACOS = sys.platform == "darwin"

BASE_DIR = Path(__file__).resolve().parent


def _default_data_dir():
    """索引库位置：Windows 放 %LOCALAPPDATA%，macOS 放 Application Support，
    Linux 放 XDG 数据目录。

    Linux 上（含银河麒麟、中标麒麟、Ubuntu）若把库写在程序目录里，
    程序放在只读位置或多人共用目录时会失败，所以按 XDG 规范放到用户主目录下。
    """
    if IS_WINDOWS:
        base = os.environ.get("LOCALAPPDATA") or str(BASE_DIR)
    elif IS_MACOS:
        base = str(Path.home() / "Library" / "Application Support")
    else:
        base = os.environ.get("XDG_DATA_HOME") or str(Path.home() / ".local" / "share")
    return Path(base) / "FileSearch"


DATA_DIR = _default_data_dir()
DB_PATH = DATA_DIR / "index.db"

TEXT_EXTS = {
    ".txt", ".md", ".markdown", ".csv", ".tsv", ".json", ".xml", ".html", ".htm",
    ".log", ".ini", ".cfg", ".conf", ".yaml", ".yml", ".rst", ".tex", ".srt", ".ass",
    ".py", ".js", ".ts", ".jsx", ".tsx", ".java", ".c", ".cpp", ".h", ".hpp", ".cs",
    ".go", ".rs", ".rb", ".php", ".sql", ".sh", ".bat", ".cmd", ".ps1", ".vue",
}
DOCX_EXTS = {".docx", ".docm"}
PPTX_EXTS = {".pptx", ".pptm"}
XLSX_EXTS = {".xlsx", ".xlsm"}
PDF_EXTS = {".pdf"}
# 97-2003 / WPS 的老二进制格式，全部是 OLE2 复合文档（少数旧版 WPS 不是）
LEGACY_EXTS = {".doc", ".xls", ".ppt", ".wps", ".et", ".dps", ".dot", ".xlt", ".pot"}
SUPPORTED_EXTS = (TEXT_EXTS | DOCX_EXTS | PPTX_EXTS | XLSX_EXTS | PDF_EXTS | LEGACY_EXTS)

SKIP_DIRS = {
    ".git", ".svn", ".hg", "node_modules", "__pycache__", ".venv", "venv", "env",
    "$RECYCLE.BIN", "System Volume Information", ".idea", ".vs", "dist", "build",
}
MAX_FILE_SIZE = 20 * 1024 * 1024
MAX_PDF_PAGES = 300

# 便携依赖：若脚本同级目录下存在 lib\pypdf（离线解压好的库），优先从那里加载。
# 这样 Win7 机器不需要联网、不需要 pip，也不会污染系统 Python 的 site-packages。
_VENDOR_LIB = Path(__file__).resolve().parent / "lib"
if _VENDOR_LIB.is_dir():
    sys.path.insert(0, str(_VENDOR_LIB))

try:
    from pypdf import PdfReader
    HAS_PDF = True
except Exception:
    PdfReader = None
    HAS_PDF = False

try:
    import olefile
    HAS_OLE = True
except Exception:
    olefile = None
    HAS_OLE = False

try:
    import xlrd
    HAS_XLRD = True
except Exception:
    xlrd = None
    HAS_XLRD = False

CJK_PATTERN = re.compile(u"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
WORD_PATTERN = re.compile(r"[a-z0-9_]+")


def tokenize(text):
    """把正文切成检索用的词元。

    中文按二元组切分（"会议纪要" 变成 会议 / 议纪 / 纪要），英文与数字按整词小写。
    查询时用同样规则切分再拼成短语，即可实现子串匹配，
    并且不依赖 SQLite 的 trigram 分词器，SQLite 3.9 以上的 FTS5 都能跑。
    """
    if not text:
        return []
    lowered = text.lower()
    tokens = []
    pending = []
    index = 0
    length = len(lowered)
    while index < length:
        char = lowered[index]
        if CJK_PATTERN.match(char):
            pending.append(char)
            index += 1
            continue
        if pending:
            tokens.extend(_cjk_bigrams(pending))
            pending = []
        match = WORD_PATTERN.match(lowered, index)
        if match:
            tokens.append(match.group(0))
            index = match.end()
            continue
        index += 1
    if pending:
        tokens.extend(_cjk_bigrams(pending))
    return tokens


def _cjk_bigrams(chars):
    if len(chars) == 1:
        return [chars[0]]
    return [chars[i] + chars[i + 1] for i in range(len(chars) - 1)]


def build_match_expression(query):
    """把用户输入转成 FTS5 查询表达式。空格分隔的多个词按 AND 组合。"""
    parts = []
    for term in query.split():
        tokens = tokenize(term)
        if not tokens:
            continue
        parts.append('"%s"' % " ".join(tokens))
    if not parts:
        return None
    return " AND ".join(parts)


def extract_text(path):
    """抽取文件正文。返回 (文本, 错误原因)。"""
    suffix = path.suffix.lower()
    try:
        if suffix in TEXT_EXTS:
            return _text_file(path), None
        if suffix in DOCX_EXTS:
            return _docx_text(path), None
        if suffix in PPTX_EXTS:
            return _ooxml_text(path, r"^ppt/slides/slide\d+\.xml$"), None
        if suffix in XLSX_EXTS:
            return _xlsx_text(path), None
        if suffix in PDF_EXTS:
            if not HAS_PDF:
                return "", "缺少 pypdf，无法解析 PDF"
            return _pdf_text(path), None
        if suffix in LEGACY_EXTS:
            return _legacy_text(path), None
        return "", "不支持的扩展名"
    except Exception as exc:
        return "", "%s: %s" % (type(exc).__name__, exc)


def _text_file(path):
    raw = path.read_bytes()
    if b"\x00" in raw[:8192]:
        return ""
    for encoding in ("utf-8-sig", "gb18030", "utf-16", "latin-1"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return ""


def _docx_text(path):
    import xml.etree.ElementTree as ET

    with zipfile.ZipFile(str(path)) as archive:
        xml = archive.read("word/document.xml")
    root = ET.fromstring(xml)
    lines = []
    for para in root.iter():
        if not para.tag.endswith("}p"):
            continue
        pieces = [node.text for node in para.iter()
                  if node.tag.endswith("}t") and node.text]
        lines.append("".join(pieces))
    return "\n".join(lines)


def _ooxml_text(path, name_pattern):
    import xml.etree.ElementTree as ET

    pattern = re.compile(name_pattern)
    parts = []
    with zipfile.ZipFile(str(path)) as archive:
        for name in sorted(archive.namelist()):
            if not pattern.match(name):
                continue
            try:
                root = ET.fromstring(archive.read(name))
            except Exception:
                continue
            pieces = [node.text for node in root.iter()
                      if node.tag.endswith("}t") and node.text]
            parts.append(" ".join(pieces))
    return "\n".join(parts)


def _xlsx_text(path):
    import xml.etree.ElementTree as ET

    parts = []
    with zipfile.ZipFile(str(path)) as archive:
        for name in archive.namelist():
            if not (name == "xl/sharedStrings.xml" or name.startswith("xl/worksheets/sheet")):
                continue
            try:
                root = ET.fromstring(archive.read(name))
            except Exception:
                continue
            pieces = [node.text for node in root.iter()
                      if node.tag.endswith("}t") and node.text]
            if pieces:
                parts.append(" ".join(pieces))
    return "\n".join(parts)


def _pdf_text(path):
    reader = PdfReader(str(path))
    if reader.is_encrypted:
        try:
            reader.decrypt("")
        except Exception:
            return ""
    parts = []
    for page in reader.pages[:MAX_PDF_PAGES]:
        try:
            parts.append(page.extract_text() or "")
        except Exception:
            continue
    return "\n".join(parts)


# --------------------------------------------------------------- 97-2003 / WPS

def _u16(blob, offset):
    return blob[offset] | (blob[offset + 1] << 8)


def _i32(blob, offset):
    value = (blob[offset] | (blob[offset + 1] << 8)
             | (blob[offset + 2] << 16) | (blob[offset + 3] << 24))
    return value - 0x100000000 if value & 0x80000000 else value


def _clean(text):
    return re.sub(u"[\x00-\x08\x0b-\x1f\x7f]", "", text).strip()


def _legacy_text(path):
    """抽取 .doc / .xls / .ppt / .wps / .et / .dps 的正文。

    Word、Excel、PowerPoint 的 97-2003 格式以及 WPS 的对应格式，本质都是 OLE2
    复合文档，只是内部流名不同。所以先看魔数，再按流名判断真实类型，
    这样即使文件被改名（.doc 存成 .wps）也能正确解析。
    """
    raw = path.read_bytes()
    if raw[:4] != b"\xd0\xcf\x11\xe0":
        # 不是 OLE2（例如 WPS 2000 的老格式），只能靠扫描可读文本兜底
        if path.suffix.lower() in (".xls", ".et") and HAS_XLRD:
            try:
                return _xls_text(path)
            except Exception:
                return _scan_readable(raw)
        return _scan_readable(raw)
    if not HAS_OLE:
        return _scan_readable(raw)

    workspace = olefile.OleFileIO(str(path))
    try:
        names = set()
        for entry in workspace.listdir():
            names.add(entry[-1])
        if "WordDocument" in names:
            return _doc_binary_text(workspace)
        if "Workbook" in names or "Book" in names:
            if HAS_XLRD:
                try:
                    return _xls_text(path)
                except Exception:
                    return _scan_readable(raw)
            return _scan_readable(raw)
        if "PowerPoint Document" in names:
            return _ppt_binary_text(workspace)
        # 流名不认识：把所有流里的可读文本都捞一遍
        chunks = []
        for entry in workspace.listdir():
            try:
                data = workspace.openstream(entry).read()
            except Exception:
                continue
            chunks.append(_scan_readable(data))
        return "\n".join(chunk for chunk in chunks if chunk)
    finally:
        try:
            workspace.close()
        except Exception:
            pass


def _doc_binary_text(workspace):
    """按 Word 97-2003 的分片表（piece table）还原正文。

    正文不是连续存放的，而是由若干分片拼成；分片表在 Table 流里，
    每片指向 WordDocument 流中的偏移，并标明是 8 位还是 UTF-16 编码。
    中文文档通常是 UTF-16 分片，所以直接按 utf-16-le 解码即可。
    """
    word = workspace.openstream("WordDocument").read()
    if len(word) < 0x01AA:
        return _scan_readable(word)

    flags = _u16(word, 0x000A)
    table_name = "1Table" if (flags >> 9) & 1 else "0Table"
    if not workspace.exists(table_name):
        table_name = "0Table" if table_name == "1Table" else "1Table"
    if not workspace.exists(table_name):
        return _scan_readable(word)
    table = workspace.openstream(table_name).read()

    fc_clx = _i32(word, 0x01A2)
    lcb_clx = _i32(word, 0x01A6)
    if fc_clx < 0 or lcb_clx <= 0 or fc_clx + lcb_clx > len(table):
        return _scan_readable(word)

    pcdt = _find_pcdt(table[fc_clx:fc_clx + lcb_clx])
    if not pcdt:
        return _scan_readable(word)

    pieces = []
    count = (len(pcdt) - 4) // 12
    if count <= 0:
        return _scan_readable(word)
    positions = [_i32(pcdt, 4 * index) for index in range(count + 1)]
    base = 4 * (count + 1)
    for index in range(count):
        length = positions[index + 1] - positions[index]
        if length <= 0 or base + 8 * index + 8 > len(pcdt):
            continue
        fc = _i32(pcdt, base + 8 * index + 2)
        if fc & 0x40000000:                      # 8 位字符（压缩分片）
            offset = (fc & 0x3FFFFFFF) // 2
            pieces.append(word[offset:offset + length].decode("cp1252", "ignore"))
        else:                                     # UTF-16 分片
            raw_piece = word[fc:fc + length * 2]
            pieces.append(raw_piece.decode("utf-16-le", "ignore"))

    text = _clean("\n".join(pieces))
    if len(text) < 8:
        return _scan_readable(word)
    return text


def _find_pcdt(clx):
    """在 Clx 结构里跳过 Prc 段落，取出分片表（Pcdt）。标签 2 即分片表。"""
    index = 0
    while index < len(clx):
        tag = clx[index]
        if tag == 1:                              # Prc：属性修改记录
            if index + 3 > len(clx):
                return None
            index += 3 + _u16(clx, index + 1)
            continue
        if tag == 2:                              # Pcdt：分片表
            length = _i32(clx, index + 1)
            if length <= 0:
                return None
            return clx[index + 5:index + 5 + length]
        return None
    return None


def _ppt_binary_text(workspace):
    """遍历 PowerPoint 记录流，收集文本原子（TextCharsAtom / TextBytesAtom）。

    .ppt 把每段文字存成独立的记录：0x0FA0 是 UTF-16 文本，0x0FA8 是 8 位文本。
    容器记录（类型标志低 4 位为 0xF）需要递归进去，否则拿不到幻灯片正文。
    """
    data = workspace.openstream("PowerPoint Document").read()
    collected = []
    _walk_ppt(data, 0, len(data), collected, 0)
    # 母版占位符会出现在每一页，留着会让“母版”这类词命中一堆无关幻灯片；
    # 纯星号的空文本原子也只是列表符号残留，一并丢掉
    collected = [chunk for chunk in collected
                 if u"单击此处编辑母版" not in chunk and chunk.strip(u" *\t\r\n")]
    text = _clean("\n".join(collected))
    if len(text) < 4:
        return _scan_readable(data)
    return text


def _walk_ppt(data, start, end, collected, depth):
    if depth > 12:
        return
    position = start
    while position + 8 <= end:
        version = _u16(data, position)
        record_type = _u16(data, position + 2)
        length = _i32(data, position + 4)
        body = position + 8
        if length < 0 or body + length > end:
            break
        if record_type == 0x0FA0:
            collected.append(data[body:body + length].decode("utf-16-le", "ignore"))
        elif record_type == 0x0FA8:
            collected.append(data[body:body + length].decode("cp1252", "ignore"))
        elif (version & 0x000F) == 0x000F:
            _walk_ppt(data, body, body + length, collected, depth + 1)
        position = body + length


def _xls_text(path):
    """用 xlrd 读 .xls（BIFF 格式）。单元格按行拼成制表符分隔的文本。"""
    workbook = xlrd.open_workbook(str(path), on_demand=True)
    parts = []
    try:
        for sheet in workbook.sheets():
            parts.append(sheet.name)
            for row_index in range(sheet.nrows):
                cells = []
                for cell in sheet.row(row_index):
                    value = cell.value
                    if value in ("", None):
                        continue
                    if isinstance(value, float) and value == int(value):
                        value = int(value)
                    cells.append(str(value))
                if cells:
                    parts.append("\t".join(cells))
    finally:
        try:
            workbook.release_resources()
        except Exception:
            pass
    return "\n".join(parts)


def _scan_readable(blob, limit=MAX_FILE_SIZE):
    """兜底抽取：从二进制里捞出成片的可读文本。

    用于旧版 WPS 格式、或 OLE 结构损坏的文件。宁可有噪声，也好过搜不到。
    """
    blob = blob[:limit]
    chunks = []
    for encoding in ("utf-16-le", "gb18030"):
        try:
            decoded = blob.decode(encoding, "ignore")
        except Exception:
            continue
        for run in re.findall(
                u"(?:[0-9A-Za-z\u4e00-\u9fff][0-9A-Za-z\u4e00-\u9fff ,.;:()\\-/%\u3000-\u303f]{5,})",
                decoded):
            if re.search(u"[0-9A-Za-z]", run) or len(run) >= 6:
                chunks.append(run.strip())
    seen = set()
    unique = []
    for chunk in chunks:
        if chunk and chunk not in seen:
            seen.add(chunk)
            unique.append(chunk)
    return "\n".join(unique)


class Store:
    """SQLite 存储层。正文存 docs.body，分词结果存 FTS5，两者用 rowid 对齐。"""

    def __init__(self, db_path=DB_PATH):
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(self.db_path), check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self.lock = threading.Lock()
        self.fts_ready = True
        self._init_schema()

    def _init_schema(self):
        with self.conn:
            try:
                self.conn.execute("PRAGMA journal_mode=WAL")
            except sqlite3.Error:
                pass
            self._migrate_if_needed()
            self.conn.execute(
                "CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT)")
            self.conn.execute(
                "CREATE TABLE IF NOT EXISTS folders ("
                " id INTEGER PRIMARY KEY, path TEXT UNIQUE NOT NULL,"
                " added_at REAL, last_scan REAL)")
            self.conn.execute(
                "CREATE TABLE IF NOT EXISTS docs ("
                " id INTEGER PRIMARY KEY, path TEXT UNIQUE NOT NULL,"
                " mtime REAL, size INTEGER, ext TEXT, body TEXT,"
                " indexed_at REAL)")
            try:
                self.conn.execute(
                    "CREATE VIRTUAL TABLE IF NOT EXISTS fts USING fts5(tokens)")
            except sqlite3.Error:
                self.fts_ready = False
            self.conn.execute(
                "INSERT OR REPLACE INTO meta(key, value) VALUES ('schema', ?)",
                (SCHEMA_VERSION,))

    def _migrate_if_needed(self):
        exists = self.conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name='docs'").fetchone()
        if not exists:
            return
        columns = [row[1] for row in
                   self.conn.execute("PRAGMA table_info(docs)").fetchall()]
        if "body" in columns and "indexed_at" in columns:
            return
        self.conn.execute("DROP TABLE IF EXISTS fts")
        self.conn.execute("DROP TABLE IF EXISTS docs")
        self.conn.execute("DROP TABLE IF EXISTS folders")

    def close(self):
        with self.lock:
            self.conn.close()

    def stats(self):
        with self.lock:
            documents = self.conn.execute("SELECT COUNT(*) FROM docs").fetchone()[0]
            folders = self.conn.execute("SELECT COUNT(*) FROM folders").fetchone()[0]
            size = self.db_path.stat().st_size if self.db_path.exists() else 0
        return {"documents": documents, "folders": folders, "db_bytes": size}

    @staticmethod
    def _child_prefix(folder_path):
        """构造「该文件夹下所有文件」的 LIKE 前缀，分隔符按当前平台取。"""
        stripped = folder_path.rstrip("\\/")
        if not stripped:              # 根目录：/ 或 C:\ 被 rstrip 吃掉了
            stripped = folder_path
        return stripped + os.sep + "%"

    def list_folders(self):
        with self.lock:
            rows = self.conn.execute(
                "SELECT id, path, last_scan FROM folders ORDER BY id").fetchall()
            result = []
            for row in rows:
                prefix = self._child_prefix(row["path"])
                count = self.conn.execute(
                    "SELECT COUNT(*) FROM docs WHERE path LIKE ?", (prefix,)).fetchone()[0]
                result.append({"id": row["id"], "path": row["path"],
                               "count": count, "last_scan": row["last_scan"]})
        return result

    def add_folder(self, path):
        with self.lock:
            try:
                self.conn.execute(
                    "INSERT OR IGNORE INTO folders(path, added_at) VALUES (?, ?)",
                    (str(Path(path).resolve()), time.time()))
                self.conn.commit()
            except sqlite3.Error:
                pass

    def remove_folder(self, folder_id):
        with self.lock:
            row = self.conn.execute(
                "SELECT path FROM folders WHERE id = ?", (folder_id,)).fetchone()
            if not row:
                return 0
            prefix = self._child_prefix(row["path"])
            ids = [item[0] for item in self.conn.execute(
                "SELECT id FROM docs WHERE path LIKE ?", (prefix,)).fetchall()]
            for doc_id in ids:
                self.conn.execute("DELETE FROM fts WHERE rowid = ?", (doc_id,))
            self.conn.execute("DELETE FROM docs WHERE path LIKE ?", (prefix,))
            self.conn.execute("DELETE FROM folders WHERE id = ?", (folder_id,))
            self.conn.commit()
        return len(ids)

    def clear_all(self):
        with self.lock:
            self.conn.execute("DELETE FROM fts")
            self.conn.execute("DELETE FROM docs")
            self.conn.execute("DELETE FROM folders")
            self.conn.commit()

    def _upsert(self, path, mtime, size, ext, body):
        cursor = self.conn.execute("SELECT id FROM docs WHERE path = ?", (path,))
        row = cursor.fetchone()
        if row:
            doc_id = row["id"]
            self.conn.execute(
                "UPDATE docs SET mtime=?, size=?, ext=?, body=?, indexed_at=? WHERE id=?",
                (mtime, size, ext, body, time.time(), doc_id))
            self.conn.execute("DELETE FROM fts WHERE rowid = ?", (doc_id,))
        else:
            cursor = self.conn.execute(
                "INSERT INTO docs(path, mtime, size, ext, body, indexed_at)"
                " VALUES (?,?,?,?,?,?)",
                (path, mtime, size, ext, body, time.time()))
            doc_id = cursor.lastrowid
        if self.fts_ready:
            self.conn.execute(
                "INSERT INTO fts(rowid, tokens) VALUES (?,?)",
                (doc_id, " ".join(tokenize(body))))

    def index_folder(self, folder, progress=None, should_stop=None):
        folder_path = Path(folder).resolve()
        stats = {"scanned": 0, "indexed": 0, "unchanged": 0,
                 "skipped": 0, "failed": 0, "pdf_missing": 0}
        errors = []
        if not folder_path.exists():
            errors.append("%s 不存在" % folder)
            return stats, errors

        self.add_folder(str(folder_path))

        for current, dirnames, filenames in os.walk(str(folder_path)):
            if should_stop and should_stop():
                break
            dirnames[:] = [name for name in dirnames
                           if name not in SKIP_DIRS and not name.startswith(".")]
            for filename in filenames:
                if filename.startswith(".") or filename.startswith("~$"):
                    continue
                file_path = Path(current) / filename
                suffix = file_path.suffix.lower()
                if suffix not in SUPPORTED_EXTS:
                    continue
                stats["scanned"] += 1
                try:
                    info = file_path.stat()
                except OSError:
                    continue
                if info.st_size > MAX_FILE_SIZE:
                    stats["skipped"] += 1
                    continue

                with self.lock:
                    row = self.conn.execute(
                        "SELECT id FROM docs WHERE path=? AND mtime=? AND size=?",
                        (str(file_path), info.st_mtime, info.st_size)).fetchone()
                if row:
                    stats["unchanged"] += 1
                    continue

                body, error = extract_text(file_path)
                if error and "pypdf" in error:
                    stats["pdf_missing"] += 1
                if not body.strip():
                    stats["failed"] += 1
                    continue

                with self.lock:
                    try:
                        self._upsert(str(file_path), info.st_mtime,
                                     info.st_size, suffix, body)
                        self.conn.commit()
                        stats["indexed"] += 1
                    except sqlite3.Error as exc:
                        self.conn.rollback()
                        errors.append("%s: %s" % (file_path, exc))
                if progress and stats["indexed"] % 5 == 0:
                    progress("正在索引第 %d 个：%s"
                             % (stats["indexed"], file_path.name))

        with self.lock:
            self.conn.execute("UPDATE folders SET last_scan=? WHERE path=?",
                              (time.time(), str(folder_path)))
            self.conn.commit()
        if progress:
            progress("完成：新增 %d，未变 %d，失败 %d"
                     % (stats["indexed"], stats["unchanged"], stats["failed"]))
        return stats, errors

    def search(self, query, limit=80):
        query = (query or "").strip()
        if not query:
            return []
        results = []
        seen = set()

        with self.lock:
            body_hits = {}
            rows = []
            expression = build_match_expression(query)
            if self.fts_ready and expression:
                try:
                    rows = self.conn.execute(
                        "SELECT d.path, d.body FROM fts JOIN docs d ON d.id = fts.rowid"
                        " WHERE fts MATCH ? ORDER BY rank LIMIT ?",
                        (expression, limit)).fetchall()
                except sqlite3.Error:
                    rows = []

            if not rows:
                rows = self.conn.execute(
                    "SELECT path, body FROM docs WHERE body LIKE ? LIMIT ?",
                    ("%" + query + "%", limit)).fetchall()

            for row in rows:
                path = row["path"]
                if path not in body_hits:
                    body_hits[path] = _plain_snippet(row["body"] or "", query)

            name_rows = self.conn.execute(
                "SELECT path FROM docs WHERE path LIKE ? LIMIT 40",
                ("%" + query + "%",)).fetchall()
            for row in name_rows:
                path = row["path"]
                if path in seen:
                    continue
                seen.add(path)
                results.append({"path": path,
                                "snippet": body_hits.get(path, "（文件名命中）"),
                                "kind": "name"})

            for path, snippet in body_hits.items():
                if path in seen:
                    continue
                seen.add(path)
                results.append({"path": path, "snippet": snippet, "kind": "body"})
        return results[:limit]


def _plain_snippet(body, query, radius=36):
    lowered = body.lower()
    terms = [term for term in query.lower().split() if term]
    if not terms:
        terms = [query.lower()]
    anchor = -1
    anchor_term = terms[0]
    for term in terms:
        position = lowered.find(term)
        if position >= 0:
            anchor = position
            anchor_term = term
            break
    if anchor < 0:
        return body[:110].replace("\n", " ")

    start = max(0, anchor - radius)
    end = min(len(body), anchor + len(anchor_term) + radius)
    window = body[start:end].replace("\n", " ")
    window_lower = window.lower()
    marks = []
    for term in terms:
        cursor = 0
        while True:
            found = window_lower.find(term, cursor)
            if found < 0:
                break
            marks.append((found, found + len(term)))
            cursor = found + len(term)
    if not marks:
        return window
    marks.sort()
    merged = []
    for begin, finish in marks:
        if merged and begin <= merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], finish))
        else:
            merged.append((begin, finish))
    pieces = []
    cursor = 0
    for begin, finish in merged:
        pieces.append(window[cursor:begin])
        pieces.append("[[" + window[begin:finish] + "]]")
        cursor = finish
    pieces.append(window[cursor:])
    return "".join(pieces)


def _gui_snippet(text, limit=20):
    """界面用的摘要：把 [[关键词]] 换成【关键词】，并压成一行。

    Treeview 不支持富文本，只能靠符号把命中词标出来。命令行保留 [[ ]]
    方便脚本处理，界面则换成本地更顺眼的【】。表格单元格放不下时会直接
    切掉尾巴，所以这里先按字数截一次，末尾留省略号。
    """
    body = (text or "").replace("[[", u"\u3010").replace("]]", u"\u3011")
    body = " ".join(body.split())
    if len(body) > limit:
        body = body[:limit] + u"\u2026"
    return body


def open_path(path):
    """用系统默认程序打开文件。Windows 用 startfile，Linux 用 xdg-open。"""
    target = str(path)
    try:
        if IS_WINDOWS:
            os.startfile(target)
        else:
            subprocess.Popen(["xdg-open", target],
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return True
    except Exception:
        return False


def reveal_path(path):
    """在文件管理器里定位文件。

    Windows 用 explorer /select；Linux 没有统一的“选中某个文件”接口，
    退一步打开所在目录——这仍然比直接打开文件更有用。
    """
    target = Path(path)
    try:
        if IS_WINDOWS:
            subprocess.Popen(["explorer", "/select,", str(target)])
        else:
            folder = target.parent if target.parent.exists() else Path.home()
            subprocess.Popen(["xdg-open", str(folder)],
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return True
    except Exception:
        return False


def run_cli(argv):
    command = argv[1] if len(argv) > 1 else "gui"
    store = Store()

    if command == "index":
        default_folder = Path.home() / "Documents"
        if not default_folder.is_dir():
            default_folder = Path.home()          # Linux 上常是“文档”或直接放主目录
        folders = argv[2:] or [str(default_folder)]
        for folder in folders:
            stats, errors = store.index_folder(
                folder, progress=lambda message: print(message, flush=True))
            print("【%s】扫描 %d，新增 %d，未变 %d，跳过 %d，失败 %d"
                  % (folder, stats["scanned"], stats["indexed"],
                     stats["unchanged"], stats["skipped"], stats["failed"]))
            for line in errors[:3]:
                print("  " + line)
        store.close()
        return 0

    if command == "search":
        query = " ".join(argv[2:])
        if not query:
            print("请提供关键词")
            return 1
        for item in store.search(query):
            print(item["path"])
            if item["snippet"]:
                print("    " + item["snippet"][:160])
        store.close()
        return 0

    if command == "reset":
        store.clear_all()
        print("索引已清空，索引库文件保留在：%s" % store.db_path)
        store.close()
        return 0

    if command == "stats":
        data = store.stats()
        print("文档数 %d，索引文件夹 %d，索引体积 %.1f MB"
              % (data["documents"], data["folders"], data["db_bytes"] / 1024 / 1024))
        for folder in store.list_folders():
            print("  %s  (%d 篇)" % (folder["path"], folder["count"]))
        store.close()
        return 0

    if command == "selftest":
        store.close()
        return selftest()

    store.close()
    return run_gui()


def selftest():
    import tkinter as tk
    try:
        root = tk.Tk()
        root.withdraw()
        app = SearchWindow(root)
        root.update_idletasks()
        root.update()
        app.store.close()
        root.destroy()
        print("界面自检通过：窗口构建未抛异常")
        return 0
    except Exception as exc:
        print("界面自检失败：%s: %s" % (type(exc).__name__, exc))
        return 1


# 字体：界面里所有字都走这里的候选链。
#
# 首选 MiSans / 鸿蒙黑体：几何骨架、笔画收尾平切、小字号边缘干净，是现在中文
# 界面里最接近苹方那种「安静但有当代感」气质的两款，且都免费可商用。
# macOS 上直接落到苹方；都没有时退回微软雅黑（Win7 只有这个），Linux 退回
# 思源黑体 / 文泉驿。任何一个都不存在时用 Tk 默认字体，至少不会变豆腐块。
FONT_CANDIDATES = (
    "Microsoft YaHei UI", "Microsoft YaHei",
    "MiSans", "HarmonyOS Sans SC", "OPPOSans", "Alibaba PuHuiTi 3.0",
    "PingFang SC", "Noto Sans SC", "Noto Sans CJK SC",
    "Source Han Sans SC", "Source Han Sans CN",
    "Sarasa Gothic SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei",
    "DejaVu Sans",
)
# 候选链按平台排：Windows 上小字号中文只有雅黑带 hinting，笔画才不会糊成一团；
# macOS / Linux 上换成系统自带的黑体，MiSans 这类放在后面兜底。
FONT_CANDIDATES_MACOS = (
    "PingFang SC", "Hiragino Sans GB", "MiSans", "Noto Sans SC",
    "Source Han Sans SC", "Microsoft YaHei UI", "DejaVu Sans",
)
FONT_CANDIDATES_LINUX = (
    "Noto Sans CJK SC", "Noto Sans SC", "Source Han Sans SC",
    "Source Han Sans CN", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei",
    "MiSans", "DejaVu Sans",
)
_ui_font_family = None


def resolve_ui_font(root):
    """挑一个系统里真实存在的中文字体，并把它设成 Tk 的默认字体。

    Entry / Treeview 这些原生控件用的是 TkDefaultFont 之类的命名字体，
    只改自己画的控件不改它们，同一个窗口里就会出现两种字体。
    """
    global _ui_font_family
    try:
        import tkinter.font as tkfont
        available = set(tkfont.families(root))
    except Exception:
        available = set()
    if IS_MACOS:
        candidates = FONT_CANDIDATES_MACOS
    elif IS_WINDOWS:
        candidates = FONT_CANDIDATES
    else:
        candidates = FONT_CANDIDATES_LINUX
    for name in candidates:
        if name in available:
            _ui_font_family = name
            break
    else:
        _ui_font_family = "TkDefaultFont"
    if _ui_font_family != "TkDefaultFont":
        try:
            import tkinter.font as tkfont
            for alias in ("TkDefaultFont", "TkTextFont", "TkMenuFont",
                          "TkHeadingFont", "TkCaptionFont", "TkSmallCaptionFont",
                          "TkTooltipFont", "TkIconFont"):
                try:
                    tkfont.nametofont(alias).configure(family=_ui_font_family,
                                                       size=10)
                except Exception:
                    pass
        except Exception:
            pass
    return _ui_font_family


def _font(size, weight=None):
    family = _ui_font_family or "TkDefaultFont"
    if weight:
        return (family, size, weight)
    return (family, size)



# ============================================================ 外观

# tkinter 只在真正要画界面时才需要。命令行模式（index/search/stats）即使机器上
# 没装 python3-tk 也要能跑，所以这里不能硬失败。
try:
    import tkinter as tk
    from tkinter import ttk
except Exception:
    tk = None
    ttk = None

_TK_OK = tk is not None
_BASE_FRAME = tk.Frame if _TK_OK else object
_BASE_CANVAS = tk.Canvas if _TK_OK else object

SETTINGS_PATH = DATA_DIR / "settings.json"


def _load_settings():
    try:
        # utf-8-sig：用记事本另存的 JSON 常带 BOM，按 utf-8 读会直接抛异常，
        # 设置就被整份丢掉了
        with open(str(SETTINGS_PATH), "r", encoding="utf-8-sig") as handle:
            data = json.load(handle)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_setting(key, value):
    data = _load_settings()
    if data.get(key) == value:
        return
    data[key] = value
    try:
        if not DATA_DIR.is_dir():
            DATA_DIR.mkdir(parents=True, exist_ok=True)
        with open(str(SETTINGS_PATH), "w", encoding="utf-8") as handle:
            json.dump(data, handle, ensure_ascii=False)
    except Exception:
        pass


def _human_size(size):
    """把字节数换成好读的单位。

    索引库空的时候只有二十几 KB，用 MB 一位小数会显示成 0.0，看着像出错，
    所以小体积一律按 KB 显示。
    """
    try:
        size = float(size)
    except (TypeError, ValueError):
        size = 0.0
    if size < 1024:
        return "%d B" % int(size)
    if size < 1024 * 1024:
        return "%.0f KB" % (size / 1024.0)
    if size < 1024 * 1024 * 1024:
        return "%.1f MB" % (size / 1048576.0)
    return "%.2f GB" % (size / 1073741824.0)



class Theme:
    """配色、圆角与阴影。

    STYLE 两档：
      mac       macOS 观感（默认）—— 大圆角卡片、灰底白卡、系统蓝
      compact   紧凑旧款 —— 小圆角、细描边、斑马纹
    MODE 两档：light / dark。两档可以任意组合。

    圆角统一从 METRICS 取，而且是「连续曲率」圆角（见 _corner_offsets），
    不是圆弧接直线：曲率从角上渐变到 0，所以再大的半径也不会出现拼接的折点。
    嵌套的时候内层 = 外层 - 间隙，两个角才是同心的。
    """

    # 深色遮罩层数：卡片下沿露出的软投影高度
    SHADOW_DROP = 3

    PALETTES = {
        ("mac", "light"): {
            # 侧栏与内容同色，只靠 1px 线和留白分区；系统标题栏也染成这个色，
            # 整个窗口从上到下是一整块，不会出现「白条 + 灰面」的拼接感
            "BG": "#F5F5F7", "SIDEBAR": "#F5F5F7", "CARD": "#FFFFFF",
            "BORDER": "#E1E1E7", "HAIRLINE": "#D9D9E0",
            "TEXT": "#1D1D1F", "MUTED": "#5C5C63", "FAINT": "#8C8C94",
            "ACCENT": "#007AFF", "ACCENT_HOVER": "#2B8DFF",
            "ACCENT_PRESS": "#0063CC", "ACCENT_OFF": "#B7D5F8",
            "ACCENT_SOFT": "#E3EEFD", "ON_ACCENT": "#FFFFFF",
            "NAV_ON": "#ECECF1", "NAV_HOVER": "#F3F3F6",
            "BTN": "#FFFFFF", "BTN_HOVER": "#F6F6F8", "BTN_PRESS": "#EDEDF1",
            "FIELD": "#FFFFFF", "FIELD_BORDER": "#D8D8DE",
            "SEG_BG": "#E3E3E9", "SEG_ON": "#FFFFFF",
            "SEG_ON_FG": "#1D1D1F",
            "SELECT": "#007AFF", "SELECT_FG": "#FFFFFF",
            "SCROLL": "#C9C9D0", "SCROLL_HOVER": "#A9A9B2",
            "HL_BG": "#FFE7A3", "HL_FG": "#5A3B00",
            "ZEBRA": "#FFFFFF", "HEADING": "#FFFFFF",
            "DANGER": "#FF3B30", "PREVIEW": "#F4F4F7", "SHADOW": "#C6C6D2",
            "TILE_BG": "#F0F0F4",
        },
        ("mac", "dark"): {
            "BG": "#1B1B1D", "SIDEBAR": "#1B1B1D", "CARD": "#2B2B2E",
            "BORDER": "#3B3B41", "HAIRLINE": "#37373D",
            "TEXT": "#F5F5F7", "MUTED": "#A0A0A7", "FAINT": "#7A7A82",
            "ACCENT": "#0A84FF", "ACCENT_HOVER": "#3D9BFF",
            "ACCENT_PRESS": "#0068D6", "ACCENT_OFF": "#2F5B8C",
            "ACCENT_SOFT": "#143352", "ON_ACCENT": "#FFFFFF",
            "NAV_ON": "#37373D", "NAV_HOVER": "#2E2E34",
            "BTN": "#3A3A40", "BTN_HOVER": "#45454C", "BTN_PRESS": "#52525A",
            "FIELD": "#2E2E32", "FIELD_BORDER": "#4B4B52",
            "SEG_BG": "#262629", "SEG_ON": "#5A5A63",
            "SEG_ON_FG": "#FFFFFF",
            "SELECT": "#0A84FF", "SELECT_FG": "#FFFFFF",
            "SCROLL": "#4D4D55", "SCROLL_HOVER": "#6B6B75",
            "HL_BG": "#6B5200", "HL_FG": "#FFE7A3",
            "ZEBRA": "#2B2B2E", "HEADING": "#2B2B2E",
            "DANGER": "#FF453A", "PREVIEW": "#232326", "SHADOW": "#09090A",
            "TILE_BG": "#232326",
        },
        ("compact", "light"): {
            "BG": "#F4F5F7", "SIDEBAR": "#FFFFFF", "CARD": "#FFFFFF",
            "BORDER": "#DCDFE4", "HAIRLINE": "#E3E5E9",
            "TEXT": "#1F2429", "MUTED": "#6B7280", "FAINT": "#9AA1AB",
            "ACCENT": "#2563EB", "ACCENT_HOVER": "#3B78F0",
            "ACCENT_PRESS": "#1D4ED8", "ACCENT_OFF": "#A9C0F5",
            "ACCENT_SOFT": "#E7EFFF", "ON_ACCENT": "#FFFFFF",
            "NAV_ON": "#E7EFFE", "NAV_HOVER": "#F0F3F8",
            "BTN": "#EEF1F5", "BTN_HOVER": "#E4E8EE", "BTN_PRESS": "#D8DDE5",
            "FIELD": "#FFFFFF", "FIELD_BORDER": "#B9BFC9",
            "SEG_BG": "#E7EAEE", "SEG_ON": "#2563EB",
            "SEG_ON_FG": "#FFFFFF",
            "SELECT": "#E7EFFF", "SELECT_FG": "#1F2429",
            "SCROLL": "#D5D9DF", "SCROLL_HOVER": "#C0C6CE",
            "HL_BG": "#FFF3C4", "HL_FG": "#7A4A00",
            "ZEBRA": "#F2F5F9", "HEADING": "#F7F8FA",
            "DANGER": "#D93025", "PREVIEW": "#FBFCFD", "SHADOW": "#DDE1E7",
            "TILE_BG": "#F1F3F6",
        },
        ("compact", "dark"): {
            "BG": "#22252A", "SIDEBAR": "#262A30", "CARD": "#2B2F36",
            "BORDER": "#3A3F47", "HAIRLINE": "#3A3F47",
            "TEXT": "#E6E8EB", "MUTED": "#9AA1AB", "FAINT": "#6F7681",
            "ACCENT": "#4D8EF7", "ACCENT_HOVER": "#6BA1FF",
            "ACCENT_PRESS": "#3A76D8", "ACCENT_OFF": "#35507A",
            "ACCENT_SOFT": "#2B3B52", "ON_ACCENT": "#FFFFFF",
            "NAV_ON": "#34405A", "NAV_HOVER": "#2F343C",
            "BTN": "#343941", "BTN_HOVER": "#3D434C", "BTN_PRESS": "#474E58",
            "FIELD": "#313640", "FIELD_BORDER": "#3A3F47",
            "SEG_BG": "#23262B", "SEG_ON": "#4D8EF7",
            "SEG_ON_FG": "#FFFFFF",
            "SELECT": "#33465F", "SELECT_FG": "#FFFFFF",
            "SCROLL": "#4A505A", "SCROLL_HOVER": "#5C6373",
            "HL_BG": "#6B5300", "HL_FG": "#FFE9A8",
            "ZEBRA": "#2F343B", "HEADING": "#2F343B",
            "DANGER": "#F0655B", "PREVIEW": "#313640", "SHADOW": "#1B1E22",
            "TILE_BG": "#262A30",
        },
    }

    # 卡片 16 / 控件 10 / 输入框 12 / 导航 10：整套是同一把尺子，
    # 内层取外层减间隙，看起来才是同心的。
    METRICS = {
        "mac": {"RADIUS_CARD": 18, "RADIUS_CTRL": 10, "RADIUS_FIELD": 13,
                "RADIUS_NAV": 10, "RADIUS_INNER": 12,
                "PAD_CARD": 16, "GAP": 14, "ROW_H": 34,
                "NAV_W": 216, "USE_ZEBRA": False, "CORNER_N": 2.6,
                "SHADOW_DROP": 3},
        "compact": {"RADIUS_CARD": 4, "RADIUS_CTRL": 3, "RADIUS_FIELD": 3,
                    "RADIUS_NAV": 3, "RADIUS_INNER": 3,
                    "PAD_CARD": 12, "GAP": 10, "ROW_H": 28,
                    "NAV_W": 196, "USE_ZEBRA": True, "CORNER_N": 2.6,
                    "SHADOW_DROP": 0},
    }

    STYLE = "mac"
    MODE = "light"

    @classmethod
    def apply(cls, style=None, mode=None):
        style = str(style or cls.STYLE).lower()
        mode = str(mode or cls.MODE).lower()
        # 旧版本把风格存成 modern / classic，读进来时做一次映射
        style = {"modern": "mac", "classic": "compact"}.get(style, style)
        if style not in cls.METRICS:
            style = "mac"
        if mode not in ("light", "dark"):
            mode = "light"
        for key, value in cls.PALETTES[(style, mode)].items():
            setattr(cls, key, value)
        for key, value in cls.METRICS[style].items():
            setattr(cls, key, value)
        cls.STYLE = style
        cls.MODE = mode
        return cls.STYLE, cls.MODE


Theme.apply("mac", "light")



def _rgb(color):
    color = str(color).lstrip("#")
    if len(color) == 3:
        color = "".join(char * 2 for char in color)
    return (int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16))


def _mix(color_a, color_b, weight_a):
    """按比例混两个颜色，weight_a 是 a 占多少（0~1）。"""
    ar, ag, ab = _rgb(color_a)
    br, bg, bb = _rgb(color_b)
    return "#%02x%02x%02x" % (
        int(ar * weight_a + br * (1.0 - weight_a) + 0.5),
        int(ag * weight_a + bg * (1.0 - weight_a) + 0.5),
        int(ab * weight_a + bb * (1.0 - weight_a) + 0.5))


def _corner_offsets(radius, n):
    """连续曲率圆角的每行缩进（只用于参考曲线形状，绘制走 _corner_coverage）。

    角的中心在 (radius, radius)，边界满足
        ((r-dx)/r)^n + ((r-dy)/r)^n = 1
    n=2 就是正圆；n 略大于 2 时曲率从角上平滑衰减到 0，弧线是「渐变成」直线的
    而不是圆弧硬接直线，这就是苹果那种圆角的形状。

    注意这里算的是 dx = r - r*(1-((r-dy)/r)^n)^(1/n)，
    不是 dx = r*(1-(dy/r)^n)^(1/n)——后者是拿角点当圆心的凹曲线，
    画出来角是往内塌的。
    """
    offsets = []
    power = float(n or 2.0)
    span = max(1.0, float(radius - 1))
    for index in range(radius):
        # v：从上边往下，0 在直边上，1 在圆角底部
        v = index / span
        inner = 1.0 - v
        if inner <= 0.0:
            offsets.append(0.0)
            continue
        u = (1.0 - inner ** power) ** (1.0 / power)
        offsets.append(radius * (1.0 - u))
    return offsets


_COVER_CACHE = {}


def _corner_coverage(radius, n, inset=0.0, samples=4):
    """左上角 radius×radius 区域内每个像素的覆盖率（0~1），4×4 降采样得到。

    只按行算「这一行从第几个像素开始实心」会在弧线转直线的地方留下一整行台阶
    （曲线顶部几乎是水平的，一行能横跨好几个像素），看上去就是弧线和直线断成
    两截。改成逐像素算面积覆盖率，角上每一行的明暗都是渐变的，接直边时自然融合。

    inset>0 表示整体向内缩进 inset 之后的内轮廓（描边内侧那条），用来把描边
    和填充拆开。
    """
    key = (radius, n, inset, samples)
    cached = _COVER_CACHE.get(key)
    if cached is not None:
        return cached

    power = float(n or 2.0)
    outer = float(max(1, radius))
    denom = max(1e-6, outer - float(inset))
    step = 1.0 / samples
    total = float(samples * samples)
    matrix = []
    for y in range(radius):
        row = []
        for x in range(radius):
            hits = 0
            for sy in range(samples):
                py = y + (sy + 0.5) * step
                b = (outer - py) / denom
                if b < 0.0:
                    b = 0.0
                b_pow = b ** power
                if b_pow > 1.0:
                    continue
                for sx in range(samples):
                    px = x + (sx + 0.5) * step
                    a = (outer - px) / denom
                    if a < 0.0:
                        a = 0.0
                    if a ** power + b_pow <= 1.0:
                        hits += 1
            row.append(hits / total)
        matrix.append(row)
    if len(_COVER_CACHE) > 200:
        _COVER_CACHE.clear()
    _COVER_CACHE[key] = matrix
    return matrix


# 生成好的贴图按尺寸缓存，窗口拖动缩放时不至于每次都重算
_PHOTO_CACHE = {}
_PHOTO_OWNER = [None]


def _rounded_photo(width, height, radius, fill, under, n=None, border=None,
                   border_w=1):
    """画一张带抗锯齿的连续曲率圆角贴图。

    Tk 没有圆角控件，只能自己生成图片。逐行算出该行左右两个边缘的精确位置：
    整数部分整段填充（一次 C 调用铺一整行），边缘那个像素按覆盖率与底色混合。
    这样得到的就是正确的面积覆盖率，边缘不会有锯齿，也不需要逐像素 Python 循环。

    border 给了颜色就在同一张图里画 1px 描边：如果分两张图叠（外层描边、
    内层缩 1px 铺底色），内层那张的四个角会带着自己的底色，把外层的角盖成
    一块方块——所以描边必须和填充一起画。
    """
    if not _TK_OK or width < 2 or height < 2:
        return None

    # 贴图属于某一个 Tk 解释器：根窗口换了（测试里会重建）就得整体丢弃，
    # 否则新窗口引用旧图会抛 image "pyimageN" doesn't exist
    owner = getattr(tk, "_default_root", None)
    if _PHOTO_OWNER[0] is not owner:
        _PHOTO_CACHE.clear()
        _PHOTO_OWNER[0] = owner

    if n is None:
        n = getattr(Theme, "CORNER_N", 2.0)
    key = (width, height, radius, fill, under, n, border, border_w)
    cached = _PHOTO_CACHE.get(key)
    if cached is not None:
        return cached

    image = tk.PhotoImage(width=width, height=height)
    r = int(min(radius or 0, width // 2, height // 2))
    if r <= 0:
        image.put(fill, to=(0, 0, width, height))
        if border and width > 2 * border_w and height > 2 * border_w:
            image.put(border, to=(0, 0, width, border_w))
            image.put(border, to=(0, height - border_w, width, height))
            image.put(border, to=(0, 0, border_w, height))
            image.put(border, to=(width - border_w, 0, width, height))
    else:
        image.put(under, to=(0, 0, width, height))
        outer_m = _corner_coverage(r, n, 0.0)
        inner_m = _corner_coverage(r, n, border_w) if border else None

        def corner_colors(row):
            """一行角部像素的颜色，左角正序、右角由调用方镜像。"""
            out = []
            for x in range(r):
                cover = outer_m[row][x]
                if cover <= 0.0:
                    out.append(under)
                    continue
                if inner_m is None:
                    out.append(_mix(fill, under, cover))
                    continue
                inner = inner_m[row][x]
                base = _mix(fill, under, inner)
                out.append(_mix(border, base, cover - inner))
            return out

        body_fill = fill
        for y in range(height):
            if y < r:
                row = y
            elif y >= height - r:
                row = height - 1 - y
            else:
                row = None

            if row is None:
                # 直边段：左右各 border_w 的竖条 + 中间填充
                if border:
                    image.put(border, to=(0, y, border_w, y + 1))
                    image.put(border, to=(width - border_w, y, width, y + 1))
                image.put(body_fill,
                          to=(border_w if border else 0, y,
                              width - border_w if border else width, y + 1))
                continue

            if 0 <= row < r:
                left = corner_colors(row)
                image.put("{" + " ".join(left) + "}", to=(0, y))
                image.put("{" + " ".join(reversed(left)) + "}", to=(width - r, y))
                mid_start = r
                mid_end = width - r
            else:
                mid_start, mid_end = 0, width

            if mid_end <= mid_start:
                continue
            # 角与角之间的中段：贴着上下边缘的那几行是描边
            edge_row = border and (y < border_w or y >= height - border_w)
            image.put(border if edge_row else body_fill,
                      to=(mid_start, y, mid_end, y + 1))

    if len(_PHOTO_CACHE) > 260:
        _PHOTO_CACHE.clear()
    _PHOTO_CACHE[key] = image
    return image


def _shadow_photos(width, height, radius, under):
    """卡片下方的软投影：离卡片越近越深，只在下沿露出几条。

    返回 [(dy, photo)]，按 dy 从大到小（从最淡到最深）画。
    """
    drop = getattr(Theme, "SHADOW_DROP", 0)
    photos = []
    if drop <= 0 or width < 2 or height < 2:
        return photos
    for dy in range(drop, 0, -1):
        strength = 0.60 - 0.22 * (dy - 1)
        color = _mix(Theme.SHADOW, under, max(0.05, strength))
        photo = _rounded_photo(width, height, radius, color, under)
        if photo is not None:
            photos.append((dy, photo))
    return photos


class RoundPanel(_BASE_FRAME):
    """圆角卡片。内容放进 .inner。

    border 给了颜色就画 1px 描边：外层铺描边色，内层缩 1px 铺底色，
    圆角半径同步减 1，两个角才咬得合（同心）。
    """

    def __init__(self, master, radius=None, fill=None, under=None, pad=None,
                 border=None, auto_height=False, shadow=None, **kwargs):
        try:
            under = under if under is not None else master.cget("bg")
        except Exception:
            under = Theme.BG
        fill = fill or Theme.CARD
        radius = Theme.RADIUS_CARD if radius is None else radius
        if pad is None:
            pad = Theme.PAD_CARD
        _BASE_FRAME.__init__(self, master, bg=under, **kwargs)
        self.radius = radius
        self.fill = fill
        self.under = under
        self.pad = pad
        self.border = border
        self.auto_height = auto_height
        self.shadow = getattr(Theme, "SHADOW_DROP", 0) > 0 if shadow is None else shadow
        self._job = None
        self._fit_job = None

        self.canvas = tk.Canvas(self, bg=under, highlightthickness=0, bd=0)
        if auto_height:
            # Canvas 的默认请求尺寸是 378x265，不压住就会把卡片撑成一大块空白
            self.canvas.configure(height=1)
        self.canvas.pack(fill="both", expand=True)
        self.inner = tk.Frame(self.canvas, bg=fill)
        self._window = self.canvas.create_window(pad, pad, anchor="nw",
                                                 window=self.inner)
        self.canvas.bind("<Configure>", self._on_configure)
        if auto_height:
            self.inner.bind("<Configure>", self._schedule_fit)

    def _drop(self):
        return getattr(Theme, "SHADOW_DROP", 0) if self.shadow else 0

    def set_fill(self, color):
        if color == self.fill:
            return
        self.fill = color
        self.inner.configure(bg=color)
        self._redraw()

    def set_border(self, color):
        if color == self.border:
            return
        self.border = color
        self._redraw()

    def _on_configure(self, event=None):
        if self._job:
            self.canvas.after_cancel(self._job)
        self._job = self.canvas.after(16, self._redraw)

    def _schedule_fit(self, event=None):
        if not self.auto_height:
            return
        if self._fit_job:
            self.canvas.after_cancel(self._fit_job)
        self._fit_job = self.canvas.after(16, self._fit)

    def _fit(self):
        """按内容把 canvas 高度收到刚好够用。"""
        self._fit_job = None
        need = self.inner.winfo_reqheight() + self.pad * 2 + self._drop()
        try:
            current = int(self.canvas.cget("height"))
        except Exception:
            current = 0
        if abs(need - current) > 1:
            self.canvas.configure(height=need)

    def _redraw(self):
        self._job = None
        width = self.canvas.winfo_width()
        height = self.canvas.winfo_height()

        # 自动高度：先按内容算一次，不够就把 canvas 撑到刚好，等下一轮
        # Configure 再画。放在这里而不是只靠 inner 的 Configure，
        # 是因为 canvas 被压到 1px 时窗口项不一定再产生尺寸变化。
        if self.auto_height:
            need = self.inner.winfo_reqheight() + self.pad * 2 + self._drop()
            if abs(need - height) > 1:
                self.canvas.configure(height=need)
                return

        if width < 2 or height < 2:
            return
        self.canvas.delete("panel")
        body = max(2, height - self._drop())

        for dy, photo in _shadow_photos(width, body, self.radius, self.under):
            self.canvas.create_image(0, dy, image=photo, anchor="nw",
                                     tags="panel")
        image = _rounded_photo(width, body, self.radius, self.fill, self.under,
                               border=self.border)
        if image is not None:
            self.canvas.create_image(0, 0, image=image, anchor="nw",
                                     tags="panel")
        self.canvas.tag_lower("panel")
        inner_width = max(1, width - self.pad * 2)
        if self.auto_height:
            self.canvas.itemconfigure(self._window, width=inner_width)
        else:
            self.canvas.itemconfigure(self._window, width=inner_width,
                                      height=max(1, body - self.pad * 2))


def _button_colors(kind, active=True):
    """按钮配色。macOS 的次要按钮是白底 + 极细描边，不是灰块。"""
    if kind == "primary":
        return {"fill": Theme.ACCENT, "hover": Theme.ACCENT_HOVER,
                "press": Theme.ACCENT_PRESS, "fg": Theme.ON_ACCENT,
                "off_fill": Theme.ACCENT_OFF, "off_fg": Theme.ON_ACCENT,
                "border": None}
    if kind == "danger":
        # 破坏性操作平时是白底红字，指上去才变红底，避免一屏红色块
        return {"fill": Theme.BTN, "hover": Theme.DANGER, "press": Theme.DANGER,
                "fg": Theme.DANGER, "hover_fg": Theme.ON_ACCENT,
                "off_fill": Theme.BG, "off_fg": Theme.FAINT,
                "border": Theme.DANGER}
    if kind == "link":
        return {"fill": None, "hover": None, "press": None,
                "fg": Theme.ACCENT, "hover_fg": Theme.ACCENT_HOVER,
                "off_fill": None, "off_fg": Theme.FAINT, "border": None}
    if kind == "ghost":
        return {"fill": None, "hover": Theme.NAV_HOVER,
                "press": Theme.BTN_PRESS, "fg": Theme.MUTED,
                "off_fill": None, "off_fg": Theme.FAINT,
                "border": None}
    return {"fill": Theme.BTN, "hover": Theme.BTN_HOVER,
            "press": Theme.BTN_PRESS, "fg": Theme.TEXT,
            "off_fill": Theme.BG, "off_fg": Theme.FAINT,
            "border": Theme.BORDER}


class RoundButton(_BASE_CANVAS):
    """圆角按钮。Canvas 自绘，两个平台、两种风格的圆角都一致。"""

    def __init__(self, master, text, command=None, kind="secondary", height=32,
                 radius=None, font_size=10, padx=16, width=None, under=None,
                 icon=None, **kwargs):
        import tkinter.font as tkfont

        if under is None:
            try:
                under = master.cget("bg")
            except Exception:
                under = Theme.BG
        self._font = tkfont.Font(family=_ui_font_family or "TkDefaultFont",
                                 size=font_size)
        text_width = self._font.measure(text) if text else 0
        if icon:
            text_width += 20
        self._width = width or (text_width + padx * 2)
        self._height = height
        _BASE_CANVAS.__init__(self, master, width=self._width, height=height,
                              bg=under, highlightthickness=0, bd=0,
                              cursor="hand2", **kwargs)
        self.text = text
        self.command = command
        self.kind = kind
        self.icon = icon
        self.radius = Theme.RADIUS_CTRL if radius is None else radius
        self.under = under
        self.enabled = True
        self._state = "normal"
        self._keep = []

        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<Configure>", self._on_resize)
        self._render()

    def set_enabled(self, enabled):
        self.enabled = bool(enabled)
        self.configure(cursor="hand2" if enabled else "arrow")
        self._render()

    def set_text(self, text):
        self.text = text
        self._render()

    def _on_enter(self, event=None):
        if self.enabled:
            self._state = "hover"
            self._render()

    def _on_leave(self, event=None):
        if self.enabled:
            self._state = "normal"
            self._render()

    def _on_press(self, event=None):
        if self.enabled:
            self._state = "press"
            self._render()

    def _on_release(self, event=None):
        if not self.enabled:
            return
        inside = (0 <= self.winfo_pointerx() - self.winfo_rootx() < self._width
                  and 0 <= self.winfo_pointery() - self.winfo_rooty() < self._height)
        self._state = "hover" if inside else "normal"
        self._render()
        if inside and self.command:
            self.command()

    def _on_resize(self, event):
        if event.width != self._width and event.width > 1:
            self._width = event.width
            self._render()

    def _render(self):
        colors = _button_colors(self.kind)
        fill = colors["fill"]
        fg = colors["fg"]
        border = colors["border"]
        if not self.enabled:
            fill = colors["off_fill"]
            fg = colors["off_fg"]
        elif self._state == "hover":
            fill = colors["hover"]
            fg = colors.get("hover_fg", fg)
        elif self._state == "press":
            fill = colors["press"]
            fg = colors.get("hover_fg", fg)
        if fill is None:
            fill = self.under

        self.delete("all")
        self._keep = []

        image = _rounded_photo(self._width, self._height, self.radius, fill,
                               self.under, border=border)
        if image is not None:
            self.create_image(0, 0, image=image, anchor="nw")
            self._keep.append(image)

        if self.icon and self.text:
            icon_size = 15
            text_width = self._font.measure(self.text)
            start = (self._width - (icon_size + 6 + text_width)) / 2.0
            _draw_icon(self, self.icon, start, (self._height - icon_size) / 2.0,
                       icon_size, fg, 1.4)
            self.create_text(start + icon_size + 6, self._height / 2.0,
                             text=self.text, fill=fg, font=self._font, anchor="w")
        elif self.icon:
            _draw_icon(self, self.icon, (self._width - 16) / 2.0,
                       (self._height - 16) / 2.0, 16, fg, 1.5)
        else:
            self.create_text(self._width / 2.0, self._height / 2.0,
                             text=self.text, fill=fg, font=self._font)


class Segmented(_BASE_CANVAS):
    """分段控件。容器与选中块半径差 3，内外是同心的两圈圆角。"""

    def __init__(self, master, options, value, command=None, height=28,
                 font_size=10, padx=14, under=None, icons=None, **kwargs):
        import tkinter.font as tkfont

        if under is None:
            try:
                under = master.cget("bg")
            except Exception:
                under = Theme.BG
        self._font = tkfont.Font(family=_ui_font_family or "TkDefaultFont",
                                 size=font_size)
        self.icons = list(icons or [])
        if self.icons:
            seg_width = height + 6
        else:
            widest = max(self._font.measure(label) for _, label in options)
            seg_width = widest + padx * 2
        width = seg_width * len(options) + 4
        _BASE_CANVAS.__init__(self, master, width=width, height=height, bg=under,
                              highlightthickness=0, bd=0, cursor="hand2", **kwargs)
        self.options = list(options)
        self.value = value
        self.command = command
        self.seg_width = seg_width
        self.box_height = height
        self.under = under
        self._keep = []
        self.bind("<Button-1>", self._on_click)
        self._render()

    def set_value(self, value):
        self.value = value
        self._render()

    def _on_click(self, event):
        index = int(event.x // max(1, self.seg_width))
        index = max(0, min(len(self.options) - 1, index))
        key = self.options[index][0]
        if key == self.value:
            return
        self.value = key
        self._render()
        if self.command:
            self.command(key)

    def _render(self):
        self.delete("all")
        self._keep = []
        width = self.seg_width * len(self.options) + 4
        height = self.box_height
        radius = Theme.RADIUS_CTRL
        inner_radius = max(0, radius - 3)

        base = _rounded_photo(width, height, radius, Theme.SEG_BG, self.under)
        if base is not None:
            self.create_image(0, 0, image=base, anchor="nw")
            self._keep.append(base)

        for index, (key, label) in enumerate(self.options):
            x1 = 2 + index * self.seg_width
            center = x1 + self.seg_width / 2.0
            active = key == self.value
            if active:
                block = _rounded_photo(self.seg_width - 2, height - 4,
                                       inner_radius, Theme.SEG_ON, Theme.SEG_BG)
                if block is not None:
                    self.create_image(x1 + 1, 2, image=block, anchor="nw")
                    self._keep.append(block)
            if self.icons:
                icon = self.icons[index]
                if active:
                    color = Theme.ACCENT if self.icons else Theme.SEG_ON_FG
                else:
                    color = Theme.MUTED
                size = 15
                _draw_icon(self, icon, center - size / 2.0,
                           (height - size) / 2.0, size, color, 1.4,
                           bg=Theme.SEG_ON if active else Theme.SEG_BG)
            else:
                color = Theme.SEG_ON_FG if active else Theme.MUTED
                self.create_text(center, height / 2.0, text=label, fill=color,
                                 font=self._font)


def _draw_icon(canvas, name, x, y, size, color, width=1.5, bg=None):
    """在 (x, y) 起的 size×size 方块里画一个线性图标。

    Tk 里用 Unicode 符号当图标会因字体缺字变成豆腐块，索性自己画：
    都是圆、线、弧的组合，任何平台上形状都一致。
    """
    half = size / 2.0
    cx, cy = x + half, y + half

    if name == "search":
        r = size * 0.33
        ox, oy = cx - size * 0.06, cy - size * 0.06
        canvas.create_oval(ox - r, oy - r, ox + r, oy + r,
                           outline=color, width=width)
        canvas.create_line(ox + r * 0.72, oy + r * 0.72,
                           x + size * 0.92, y + size * 0.92,
                           fill=color, width=width, capstyle="round")
    elif name == "theme":
        r = size * 0.38
        canvas.create_oval(cx - r, cy - r, cx + r, cy + r,
                           outline=color, width=width)
        canvas.create_arc(cx - r + 0.8, cy - r + 0.8, cx + r - 0.8, cy + r - 0.8,
                          start=90, extent=180, style="chord",
                          fill=color, outline=color)
    elif name == "display":
        left, right = x + size * 0.1, x + size * 0.9
        top, bottom = y + size * 0.18, y + size * 0.7
        canvas.create_rectangle(left, top, right, bottom,
                                outline=color, width=width)
        canvas.create_line(cx, bottom, cx, y + size * 0.86, fill=color,
                           width=width, capstyle="round")
        canvas.create_line(cx - size * 0.17, y + size * 0.86,
                           cx + size * 0.17, y + size * 0.86,
                           fill=color, width=width, capstyle="round")
    elif name == "sun":
        r = size * 0.2
        canvas.create_oval(cx - r, cy - r, cx + r, cy + r,
                           outline=color, width=width)
        for step in range(8):
            angle = step * math.pi / 4.0
            canvas.create_line(cx + math.cos(angle) * size * 0.33,
                               cy + math.sin(angle) * size * 0.33,
                               cx + math.cos(angle) * size * 0.45,
                               cy + math.sin(angle) * size * 0.45,
                               fill=color, width=width, capstyle="round")
    elif name == "moon":
        r = size * 0.38
        canvas.create_oval(cx - r, cy - r, cx + r, cy + r,
                           fill=color, outline=color)
        if bg:
            ox, oy = cx + r * 0.52, cy - r * 0.34
            canvas.create_oval(ox - r * 1.02, oy - r * 1.02,
                               ox + r * 1.02, oy + r * 1.02,
                               fill=bg, outline=bg)
    elif name == "chevron":
        canvas.create_line(cx - size * 0.14, cy - size * 0.22,
                           cx + size * 0.1, cy,
                           cx - size * 0.14, cy + size * 0.22,
                           fill=color, width=width, capstyle="round",
                           joinstyle="round")
    elif name == "folder":
        canvas.create_line(x + size * 0.12, y + size * 0.28,
                           x + size * 0.42, y + size * 0.28,
                           x + size * 0.52, y + size * 0.4,
                           x + size * 0.88, y + size * 0.4,
                           fill=color, width=width, joinstyle="round")
        canvas.create_rectangle(x + size * 0.12, y + size * 0.4,
                                x + size * 0.88, y + size * 0.8,
                                outline=color, width=width)
    elif name == "sliders":
        for index, frac in enumerate((0.62, 0.34, 0.7)):
            ly = y + size * (0.26 + index * 0.24)
            canvas.create_line(x + size * 0.14, ly, x + size * 0.86, ly,
                               fill=color, width=width, capstyle="round")
            px = x + size * frac
            canvas.create_oval(px - 1.9, ly - 1.9, px + 1.9, ly + 1.9,
                               fill=color, outline=color)
    elif name == "info":
        ring = size * 0.44
        canvas.create_oval(cx - ring, cy - ring, cx + ring, cy + ring,
                           outline=color, width=width)
        canvas.create_line(cx, cy - size * 0.17, cx, cy + size * 0.05,
                           fill=color, width=width, capstyle="round")
        dot = max(1.0, width * 0.55)
        canvas.create_oval(cx - dot, cy + size * 0.14 - dot,
                           cx + dot, cy + size * 0.14 + dot,
                           fill=color, outline=color)


class Tooltip:
    """鼠标停一会儿弹出的说明。

    Tk 没有原生 tooltip，只能自己开一个无边框窗口。窗口挂在被说明的控件上，
    控件销毁时一起收掉，主题切换重建控件前也会统一清一遍。
    """

    def __init__(self, widget, text, delay=350, wrap=300):
        self.widget = widget
        self.text = text
        self.delay = delay
        self.wrap = wrap
        self.job = None
        self.win = None
        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self.hide, add="+")
        widget.bind("<ButtonPress>", self.hide, add="+")
        widget.bind("<Destroy>", self.hide, add="+")

    def _cancel(self):
        if self.job is not None:
            try:
                self.widget.after_cancel(self.job)
            except Exception:
                pass
            self.job = None

    def _schedule(self, event=None):
        self._cancel()
        try:
            self.job = self.widget.after(self.delay, self.show)
        except Exception:
            self.job = None

    def show(self):
        self._cancel()
        if self.win is not None:
            return
        try:
            win = tk.Toplevel(self.widget)
        except Exception:
            return
        win.wm_overrideredirect(True)
        try:
            win.attributes("-topmost", True)
        except Exception:
            pass
        card = tk.Frame(win, bg=Theme.CARD, highlightthickness=1,
                        highlightbackground=Theme.BORDER, bd=0)
        card.pack()
        tk.Label(card, text=self.text, bg=Theme.CARD, fg=Theme.MUTED,
                 font=_font(10), justify="left", wraplength=self.wrap,
                 padx=11, pady=8).pack()
        # 无边框窗口的尺寸必须一起写进 geometry：只给 "+x+y" 时 Tk 会保住上一次
        # 的尺寸（刚创建时是 1×1），文字就会被裁掉一截
        win.update_idletasks()
        w = win.winfo_reqwidth()
        h = win.winfo_reqheight()
        # 默认贴在图标右侧，右边放不下就翻到左边，比居中更不容易压住正文
        x = self.widget.winfo_rootx() + self.widget.winfo_width() + 8
        y = self.widget.winfo_rooty() - 6
        try:
            sw = win.winfo_screenwidth()
            sh = win.winfo_screenheight()
        except Exception:
            sw, sh = 1920, 1080
        if x + w > sw - 8:
            x = self.widget.winfo_rootx() - w - 8
        y = max(8, min(y, sh - h - 8))
        win.wm_geometry("%dx%d+%d+%d" % (w, h, max(8, x), y))
        self.win = win

    def hide(self, event=None):
        self._cancel()
        if self.win is not None:
            try:
                self.win.destroy()
            except Exception:
                pass
            self.win = None


class NavItem(_BASE_CANVAS):
    """侧边栏导航项：图标 + 文字，整行圆角高亮。"""

    def __init__(self, master, key, label, icon, command, height=36, width=180,
                 font_size=10, radius=None, under=None, **kwargs):
        import tkinter.font as tkfont

        if under is None:
            try:
                under = master.cget("bg")
            except Exception:
                under = Theme.SIDEBAR
        self._font = tkfont.Font(family=_ui_font_family or "TkDefaultFont",
                                 size=font_size)
        _BASE_CANVAS.__init__(self, master, width=width, height=height,
                              bg=under, highlightthickness=0, bd=0,
                              cursor="hand2", **kwargs)
        self.key = key
        self.label = label
        self.icon = icon
        self.command = command
        self.radius = Theme.RADIUS_NAV if radius is None else radius
        self.under = under
        self._width = width
        self.active = False
        self.hover = False
        self._keep = []

        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", lambda event: self.command(self.key))
        self.bind("<Configure>", self._on_resize)
        self._render()

    def set_active(self, active):
        if active == self.active:
            return
        self.active = bool(active)
        self._render()

    def _on_enter(self, event=None):
        self.hover = True
        self._render()

    def _on_leave(self, event=None):
        self.hover = False
        self._render()

    def _on_resize(self, event):
        if event.width > 1 and event.width != self._width:
            self._width = event.width
            self._render()

    def _render(self):
        self.delete("all")
        self._keep = []
        height = int(self.cget("height"))
        if self.active:
            fill = Theme.NAV_ON
        elif self.hover:
            fill = Theme.NAV_HOVER
        else:
            fill = self.under
        image = _rounded_photo(self._width, height, self.radius, fill, self.under)
        if image is not None:
            self.create_image(0, 0, image=image, anchor="nw")
            self._keep.append(image)

        color = Theme.TEXT if (self.active or self.hover) else Theme.MUTED
        _draw_icon(self, self.icon, 13, (height - 17) / 2.0, 17, color, 1.5)
        self.create_text(40, height / 2.0, text=self.label, anchor="w",
                         fill=color, font=self._font)


def _hairline(parent, color=None):
    """1px 分隔线。0 高度 Frame 在部分 Tk 版本上会消失，所以用 height=1。"""
    return tk.Frame(parent, bg=color or Theme.HAIRLINE, height=1)


class AppearanceTile(_BASE_CANVAS):
    """一张「界面长这样」的预览片，点它就把系统切到这种明暗。

    文字说不清「深色到底长什么样」，所以直接把一个小窗口画出来：浅色那张
    白卡灰底，深色那张深灰卡黑底，选中时外面套一圈系统蓝。
    """

    PREVIEW = {
        "light": {"screen": "#E9E9EE", "card": "#FFFFFF", "line": "#E6E6EC",
                  "bar": "#D7D7DF", "text": "#1D1D1F"},
        "dark": {"screen": "#141416", "card": "#2C2C2E", "line": "#3A3A3E",
                 "bar": "#4A4A50", "text": "#F5F5F7"},
    }
    LABELS = {"light": u"浅色", "dark": u"深色"}

    def __init__(self, master, mode, command, active=False, under=None,
                 width=360, height=224, **kwargs):
        if under is None:
            try:
                under = master.cget("bg")
            except Exception:
                under = Theme.BG
        _BASE_CANVAS.__init__(self, master, width=width, height=height,
                              bg=under, highlightthickness=0, bd=0,
                              cursor="hand2", **kwargs)
        self.mode = mode
        self.command = command
        self.active = bool(active)
        self.under = under
        self._height = height
        self._width = width
        self.hover = False
        self._keep = []
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", lambda event: self.command(self.mode))
        self._render()

    def set_active(self, active):
        if bool(active) == self.active:
            return
        self.active = bool(active)
        self._render()

    def _on_enter(self, event=None):
        self.hover = True
        self._render()

    def _on_leave(self, event=None):
        self.hover = False
        self._render()

    def _on_resize(self, event):
        if event.width > 1:
            self._width = event.width
            self._render()

    def _rect(self, x, y, width, height, radius, fill, under, border=None,
              border_w=1):
        """贴一张圆角矩形，可选描边。"""
        width, height = int(width), int(height)
        if width < 2 or height < 2:
            return
        photo = _rounded_photo(width, height, radius, fill, under,
                               border=border, border_w=border_w)
        if photo is not None:
            self.create_image(x, y, image=photo, anchor="nw")
            self._keep.append(photo)

    def _render(self):
        self.delete("all")
        self._keep = []
        colors = self.PREVIEW[self.mode]
        width, height = self._width, self._height

        # 外圈：选中时是系统蓝，鼠标悬停时是淡蓝，平时是细描边
        if self.active:
            ring, weight = Theme.ACCENT, 2
        elif self.hover:
            ring, weight = Theme.ACCENT_SOFT, 2
        else:
            ring, weight = Theme.BORDER, 1
        self._rect(0, 0, width, height - 1, 18, Theme.CARD, self.under,
                   border=ring, border_w=weight)

        # 屏幕：一张缩小版的桌面，里面放一个迷你窗口
        top, bottom = 10, height - 46
        self._rect(10, top, width - 20, bottom - top, 12, colors["screen"],
                   self.under)
        wx = 40
        wy = top + 26
        ww = width - 80
        wh = bottom - top - 56
        self._rect(wx, wy, ww, wh, 10, colors["card"], colors["screen"])

        dot_y = wy + 14
        first_dot = {"light": "#FF5F57", "dark": "#5A5A60"}[self.mode]
        for index, color in enumerate((first_dot, "#FEBC2E", "#28C840")):
            cx = wx + 15 + index * 10
            self.create_oval(cx - 3, dot_y - 3, cx + 3, dot_y + 3,
                             fill=color, outline=color)
        self.create_line(wx + 10, dot_y + 11, wx + ww - 10, dot_y + 11,
                         fill=colors["line"])

        # 两条列表项：第一条是选中态（系统蓝），第二条是普通行
        row_top = dot_y + 20
        row_h = max(10, (wh - (row_top - wy) - 16) // 2 - 4)
        self._rect(wx + 10, row_top, ww - 20, row_h, 7,
                   _mix(Theme.ACCENT, colors["card"], 0.24), colors["card"])
        self._rect(wx + 10, row_top + row_h + 8, ww - 20, row_h, 7,
                   colors["line"], colors["card"])

        # 选中图标：右上角一个蓝色圆 + 白色对勾
        if self.active:
            cx, cy = width - 22, 24
            self.create_oval(cx - 9, cy - 9, cx + 9, cy + 9,
                             fill=Theme.ACCENT, outline=Theme.ACCENT)
            self.create_line(cx - 4, cy + 0.2, cx - 1.2, cy + 3.2,
                             cx + 4.4, cy - 3.2, fill="#ffffff", width=1.9,
                             capstyle="round", joinstyle="round")

        label_color = Theme.TEXT if self.active else Theme.MUTED
        self.create_text(width / 2.0, height - 25, text=self.LABELS[self.mode],
                         fill=label_color, font=_font(11, "bold"))



def set_titlebar_dark(root, dark):
    """让 Windows 标题栏跟随深浅色，并尽量和界面底色刷成同一个色。

    属性 20 是 Win10 20H1 之后的 DWMWA_USE_IMMERSIVE_DARK_MODE，更老的系统
    要用 19。必须等窗口真正映射后再设：Tk 刚创建时取不到外层句柄，
    对内部窗口设这个属性只会拿到 E_INVALIDARG。Win7 上两个属性都不认，静默跳过。

    Win11（22000+）另外支持 35/36 直接指定标题栏与标题文字颜色，染成和界面
    一样的底色后，系统标题栏与下面的工具区就连成一片了；老系统设不进去，
    保持系统默认色，只是不额外变好看而已。
    """
    if not IS_WINDOWS:
        return

    def set_int(hwnd, attr, value):
        try:
            data = ctypes.c_int(value)
            return ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, attr, ctypes.byref(data), ctypes.sizeof(data)) == 0
        except Exception:
            return False

    def colorref(hex_color):
        text = (hex_color or "").lstrip("#")
        if len(text) != 6:
            return None
        r = int(text[0:2], 16)
        g = int(text[2:4], 16)
        b = int(text[4:6], 16)
        return (b << 16) | (g << 8) | r

    def apply():
        try:
            import ctypes
            inner = root.winfo_id()
            hwnd = ctypes.windll.user32.GetParent(inner) or inner
            value = ctypes.c_int(1 if dark else 0)
            for attr in (20, 19):
                result = ctypes.windll.dwmapi.DwmSetWindowAttribute(
                    hwnd, attr, ctypes.byref(value), ctypes.sizeof(value))
                if result == 0:
                    break

            caption = colorref(getattr(Theme, "BG", None))
            if caption is not None:
                set_int(hwnd, 35, caption)          # DWMWA_CAPTION_COLOR
                set_int(hwnd, 34, caption)          # DWMWA_BORDER_COLOR
                text = colorref(getattr(Theme, "TEXT", None))
                if text is not None:
                    set_int(hwnd, 36, text)         # DWMWA_TEXT_COLOR
        except Exception:
            pass

    try:
        root.after(60, apply)
    except Exception:
        pass


ICON_TAG = "v23"


def _icon_gradient(t):
    """图标底色：从上到下的蓝，顶部亮一点，像有光打下来。"""
    top = (78, 158, 255)
    bottom = (0, 96, 232)
    return tuple(int(top[i] + (bottom[i] - top[i]) * t + 0.5) for i in range(3))


def _icon_rgba(size):
    """画一枚图标：连续曲率方底 + 蓝色渐变 + 白色放大镜。

    逐像素算覆盖率（形状边缘、圆环内外、手柄两端），不依赖 Pillow，
    Win7 自带的老 Tk 也能跑。

    圆角的 x 位置走界面同一套公式 x = r - r*(1-(dy/r)^n)^(1/n)；
    写成 r*(1-(dy/r)^n)^(1/n) 会把四个角挖成向内凹的弧形。
    """
    n = 2.2
    radius = size * 0.235
    r_int = max(1, int(round(radius)))
    cover_m = _corner_coverage(r_int, n, samples=3)
    radius = float(r_int)

    # 镜片与手柄的几何，按 256 的画布比例缩放
    k = size / 256.0
    # 镜环加粗、手柄收短，重心落在 128,128 附近；手柄太细长在 16px 上会糊成一根线
    cx, cy, outer, ring = 106 * k, 102 * k, 57 * k, 25 * k
    inner = outer - ring
    hx1, hy1, hx2, hy2 = 143 * k, 139 * k, 183 * k, 179 * k
    handle_w = 27 * k

    out = bytearray(size * size * 4)
    for y in range(size):
        # 角部区域的覆盖率查表（左上角），上下镜像
        if y < r_int:
            row_cover = cover_m[y]
        elif y >= size - r_int:
            row_cover = cover_m[size - 1 - y]
        else:
            row_cover = None
        r, g, b = _icon_gradient(y / float(max(1, size - 1)))
        row = y * size * 4
        for x in range(size):
            if row_cover is not None:
                if x < r_int:
                    cover = row_cover[x]
                elif x >= size - r_int:
                    cover = row_cover[size - 1 - x]
                else:
                    cover = 1.0
            else:
                cover = 1.0
            if cover <= 0.0:
                continue
            if cover > 1.0:
                cover = 1.0

            pr, pg, pb = r, g, b
            # 放大镜：圆环 + 手柄（线段距离）
            dx, dy = x + 0.5 - cx, y + 0.5 - cy
            dist = (dx * dx + dy * dy) ** 0.5
            white = 0.0
            if inner - 0.5 <= dist <= outer + 0.5:
                white = min(1.0, min(dist - (inner - 0.5), (outer + 0.5) - dist))
            sx, sy = hx2 - hx1, hy2 - hy1
            length = (sx * sx + sy * sy) ** 0.5
            if length > 0:
                t = ((x + 0.5 - hx1) * sx + (y + 0.5 - hy1) * sy) / (length * length)
                t = max(0.0, min(1.0, t))
                px, py = hx1 + sx * t, hy1 + sy * t
                hd = ((x + 0.5 - px) ** 2 + (y + 0.5 - py) ** 2) ** 0.5
                if hd <= handle_w / 2.0 + 0.5:
                    white = max(white, min(1.0, handle_w / 2.0 + 0.5 - hd))
            # 镜片里给一点通透的亮，像真的玻璃
            if white == 0.0 and dist < inner:
                glass = 0.10 * (1.0 - dist / max(1.0, inner))
                pr = int(pr + (255 - pr) * glass)
                pg = int(pg + (255 - pg) * glass)
                pb = int(pb + (255 - pb) * glass)
            if white > 0.0:
                pr = int(pr + (255 - pr) * white)
                pg = int(pg + (255 - pg) * white)
                pb = int(pb + (255 - pb) * white)
            index = row + x * 4
            out[index] = pr
            out[index + 1] = pg
            out[index + 2] = pb
            out[index + 3] = int(cover * 255 + 0.5)
    return out


def _icon_downsample(rgba, size, factor):
    """整数倍降采样：每个目标像素取 factor×factor 的平均，边缘才干净。"""
    target = size // factor
    out = bytearray(target * target * 4)
    area = float(factor * factor)
    for ty in range(target):
        for tx in range(target):
            acc = [0, 0, 0, 0]
            for sy in range(factor):
                base = ((ty * factor + sy) * size + tx * factor) * 4
                for sx in range(factor):
                    off = base + sx * 4
                    acc[0] += rgba[off]
                    acc[1] += rgba[off + 1]
                    acc[2] += rgba[off + 2]
                    acc[3] += rgba[off + 3]
            off = (ty * target + tx) * 4
            out[off] = int(acc[0] / area)
            out[off + 1] = int(acc[1] / area)
            out[off + 2] = int(acc[2] / area)
            out[off + 3] = int(acc[3] / area)
    return out


def _icon_frame(size, supersample=3):
    """按目标尺寸出图。小尺寸先放大画再缩回来，缩放时自然抗锯齿。"""
    if supersample > 1 and size * supersample <= 768:
        big = size * supersample
        return _icon_downsample(_icon_rgba(big), big, supersample)
    return _icon_rgba(size)


def _png_bytes(size, rgba):
    def chunk(tag, data):
        return (struct.pack(">I", len(data)) + tag + data +
                struct.pack(">I", zlib.crc32(tag + data) & 0xffffffff))
    raw = bytearray()
    for y in range(size):
        raw.append(0)
        raw.extend(rgba[y * size * 4:(y + 1) * size * 4])
    header = struct.pack(">IIBBBBB", size, size, 8, 6, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) +
            chunk(b"IDAT", zlib.compress(bytes(raw), 9)) + chunk(b"IEND", b""))


def _dib_bytes(size, rgba):
    """ICO 里的位图帧：BITMAPINFOHEADER + 自下而上的像素 + 全零 AND 掩码。

    通道顺序按 RGBA 写，这是在本机（Tk 8.6 + Win11）实测出来的：
    按传统文档写成 BGRA 时，窗口图标会显示成橙色（红蓝对调）。
    Tk 的 iconphoto 在 Windows 上也有同样的问题，所以那边干脆不用它。
    """
    header = struct.pack("<IiiHHIIiiII", 40, size, size * 2, 1, 32, 0,
                         size * size * 4, 0, 0, 0, 0)
    body = bytearray(size * size * 4)
    for y in range(size):
        src = (size - 1 - y) * size * 4
        dst = y * size * 4
        for x in range(size):
            s = src + x * 4
            d = dst + x * 4
            body[d] = rgba[s]
            body[d + 1] = rgba[s + 1]
            body[d + 2] = rgba[s + 2]
            body[d + 3] = rgba[s + 3]
    mask_row = ((size + 31) // 32) * 4
    return header + bytes(body) + b"\x00" * (mask_row * size)


def _ico_bytes(sizes):
    frames = []
    for size in sizes:
        frames.append((size, _dib_bytes(size, _icon_frame(size))))
    head = struct.pack("<HHH", 0, 1, len(frames))
    offset = 6 + 16 * len(frames)
    entries = b""
    blob = b""
    for size, data in frames:
        entries += struct.pack("<BBBBHHII", size % 256, size % 256, 0, 0, 1, 32,
                               len(data), offset)
        offset += len(data)
        blob += data
    return head + entries + blob


def _ensure_icon_files():
    """把图标落到数据目录，返回 (png 路径, ico 路径)。

    任务栏图标要 .ico（带透明通道），Tk 的 iconbitmap 只认文件；窗口图标
    用同一套生成的 PNG。文件按版本号命名，换了图标设计重新生成即可。
    """
    png_path = DATA_DIR / ("app-%s.png" % ICON_TAG)
    ico_path = DATA_DIR / ("app-%s.ico" % ICON_TAG)
    try:
        if not DATA_DIR.is_dir():
            DATA_DIR.mkdir(parents=True, exist_ok=True)
        if not png_path.is_file():
            png_path.write_bytes(_png_bytes(256, _icon_rgba(256)))
        if IS_WINDOWS and not ico_path.is_file():
            ico_path.write_bytes(_ico_bytes((16, 32, 48, 64, 128, 256)))
    except Exception:
        pass
    return (png_path if png_path.is_file() else None,
            ico_path if ico_path.is_file() else None)


def build_app_icon():
    """窗口图标。优先用生成好的 PNG，失败时退成一个实心底色方块。"""
    if not _TK_OK:
        return None
    png_path, _ = _ensure_icon_files()
    if png_path is not None:
        try:
            return tk.PhotoImage(file=str(png_path))
        except Exception:
            pass
    image = tk.PhotoImage(width=32, height=32)
    image.put(Theme.ACCENT, to=(0, 0, 32, 32))
    return image



def _elide_middle(text, limit=40):
    """路径太长时省略中段，保留开头与结尾，尾部往往是真正的目录名。"""
    if len(text) <= limit:
        return text
    head = limit // 2
    tail = limit - head - 1
    return text[:head] + u"\u2026" + text[-tail:]


def _attach_scroll(tree, bar, container, autohide=True):
    """给列表挂滚动条。新版风格内容不满一屏时自动收起（macOS 的做法）。"""
    def sync(first, last):
        bar.set(first, last)
        need = not (float(first) <= 0.001 and float(last) >= 0.999)
        if not autohide:
            need = True
        shown = bool(bar.winfo_manager())
        if need and not shown:
            bar.pack(side="right", fill="y", padx=(2, 0))
        elif not need and shown:
            bar.pack_forget()
    tree.configure(yscrollcommand=sync)
    if not autohide:
        bar.pack(side="right", fill="y")


# ---------------------------------------------------------------- 系统深浅色
# 与界面自身的明暗是两件事：这里改的是 Windows 全局主题（设置 → 个性化 → 颜色）。
# 做法与 theme-switcher 里的 PowerShell 脚本一致：写 HKCU 下的两个 DWORD，
# 再广播 WM_SETTINGCHANGE("ImmersiveColorSet") 让任务栏和已适配的应用立刻重绘。
SYSTEM_THEME_KEY = r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"


def system_theme_available():
    """这台机器有没有「全局深浅色」这一说。

    Win10/11：有（注册表项）；Win7 与麒麟/UOS 等 Linux：没有；
    macOS 10.14+：有，读的是 AppleInterfaceStyle。
    """
    if IS_MACOS:
        return True
    if not IS_WINDOWS:
        return False
    try:
        if sys.getwindowsversion().major < 10:
            return False
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SYSTEM_THEME_KEY) as key:
            winreg.QueryValueEx(key, "AppsUseLightTheme")
        return True
    except Exception:
        return False


def system_theme_is_dark():
    if IS_MACOS:
        try:
            done = subprocess.run(["defaults", "read", "-g", "AppleInterfaceStyle"],
                                  capture_output=True, text=True, timeout=5)
            return "Dark" in (done.stdout or "")
        except Exception:
            return False
    if not IS_WINDOWS:
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SYSTEM_THEME_KEY) as key:
            value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
        return int(value) == 0
    except Exception:
        return False


def _broadcast_color_change():
    """告诉所有窗口「配色变了」。个别机器上任务栏不跟随，重启资源管理器即可。"""
    try:
        import ctypes
        result = ctypes.c_ulong()
        ctypes.windll.user32.SendMessageTimeoutW(
            0xFFFF,             # HWND_BROADCAST
            0x001A,             # WM_SETTINGCHANGE
            0, u"ImmersiveColorSet",
            0x0002,             # SMTO_ABORTIFHUNG
            2000, ctypes.byref(result))
    except Exception:
        pass


def set_system_theme(dark):
    """切换全局深浅色，成功返回 True。

    Windows：同时写 AppsUseLightTheme（应用）与 SystemUsesLightTheme
    （系统与任务栏），避免出现「应用深色 + 任务栏浅色」的混搭。
    macOS：交给 System Events 改外观偏好，等同在系统设置里点一下。
    """
    if IS_MACOS:
        script = ('tell application "System Events" to tell appearance preferences '
                  'to set dark mode to %s' % ("true" if dark else "false"))
        try:
            done = subprocess.run(["osascript", "-e", script],
                                  capture_output=True, timeout=10)
            return done.returncode == 0
        except Exception:
            return False
    if not IS_WINDOWS:
        return False
    value = 0 if dark else 1
    try:
        import winreg
        key = winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, SYSTEM_THEME_KEY, 0,
                                 winreg.KEY_SET_VALUE)
        try:
            for name in ("AppsUseLightTheme", "SystemUsesLightTheme"):
                winreg.SetValueEx(key, name, 0, winreg.REG_DWORD, value)
        finally:
            winreg.CloseKey(key)
    except Exception:
        return False
    _broadcast_color_change()
    return True


def _setup_style():
    """按当前风格与配色重新配置 ttk。

    固定用 clam：vista 主题只在 Windows 上存在，Linux 上没有，
    两个平台的界面就会长得不一样。
    """
    style = ttk.Style()
    try:
        style.theme_use("clam")
    except Exception:
        pass

    style.configure(".", background=Theme.BG, foreground=Theme.TEXT, font=_font(10))
    style.configure("TFrame", background=Theme.BG)
    style.configure("TLabel", background=Theme.BG, foreground=Theme.TEXT)

    style.configure("TButton", background=Theme.BTN, foreground=Theme.TEXT,
                    bordercolor=Theme.BORDER, lightcolor=Theme.BTN,
                    darkcolor=Theme.BTN, relief="flat", padding=(10, 6),
                    font=_font(10))
    style.map("TButton",
              background=[("disabled", Theme.BTN), ("pressed", Theme.BTN_PRESS),
                          ("active", Theme.BTN_HOVER)],
              foreground=[("disabled", Theme.FAINT)])

    style.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
    style.configure("Treeview", background=Theme.CARD, fieldbackground=Theme.CARD,
                    foreground=Theme.TEXT, borderwidth=0, relief="flat",
                    rowheight=Theme.ROW_H, font=_font(10))
    style.map("Treeview",
              background=[("selected", Theme.SELECT)],
              foreground=[("selected", Theme.SELECT_FG)])
    style.configure("Treeview.Heading", background=Theme.HEADING,
                    foreground=Theme.MUTED, relief="flat", borderwidth=0,
                    padding=(6, 10), font=_font(10), lightcolor=Theme.HEADING,
                    darkcolor=Theme.HEADING, bordercolor=Theme.HEADING)
    style.map("Treeview.Heading", background=[("active", Theme.HEADING)])

    style.configure("Side.Treeview", background=Theme.CARD, fieldbackground=Theme.CARD,
                    foreground=Theme.TEXT, borderwidth=0, relief="flat",
                    rowheight=Theme.ROW_H - 4, font=_font(10))
    style.map("Side.Treeview",
              background=[("selected", Theme.SELECT)],
              foreground=[("selected", Theme.SELECT_FG)])

    style.configure("Vertical.TScrollbar", background=Theme.SCROLL,
                    troughcolor=Theme.CARD, bordercolor=Theme.CARD,
                    arrowcolor=Theme.MUTED, relief="flat", arrowsize=10, width=10,
                    lightcolor=Theme.CARD, darkcolor=Theme.CARD)
    style.map("Vertical.TScrollbar", background=[("active", Theme.SCROLL_HOVER)])

    # 只留一条淡色滑块，去掉上下箭头
    style.layout("Slim.Vertical.TScrollbar", [
        ("Vertical.Scrollbar.trough", {"sticky": "ns", "children": [
            ("Vertical.Scrollbar.thumb", {"expand": "1", "sticky": "nswe"})]})])
    style.configure("Slim.Vertical.TScrollbar", background=Theme.SCROLL,
                    troughcolor=Theme.CARD, bordercolor=Theme.CARD,
                    lightcolor=Theme.SCROLL, darkcolor=Theme.SCROLL,
                    relief="flat", width=8)
    style.map("Slim.Vertical.TScrollbar",
              background=[("active", Theme.SCROLL_HOVER)])

    style.configure("Thin.Horizontal.TProgressbar", thickness=3,
                    background=Theme.ACCENT, troughcolor=Theme.BG,
                    bordercolor=Theme.BG, lightcolor=Theme.ACCENT,
                    darkcolor=Theme.ACCENT)


class SearchWindow:
    """工具主窗口。

    外壳是侧边栏导航 + 右侧内容区，一个页面就是一个工具。以后要加新工具，
    在 PAGES 里登记一项、写一个 _build_xxx_page 就够了，不用动其他页面的代码。
    业务逻辑只有一份，风格与明暗只影响配色和圆角。
    """

    PLACEHOLDER = u"搜索文件正文，例如：论坛、含税单价、年度规划"
    EMPTY_TEXT = u"输入关键词，搜索已索引文件的正文内容"
    TIPS = (u"在结果上双击可打开文件，右键可复制完整路径。\n"
            u"Ctrl+F 回到搜索框，Esc 清空，F5 重建选中文件夹的索引。")

    STYLE_OPTIONS = (("mac", u"标准"), ("compact", u"紧凑"))
    MODE_OPTIONS = (("light", u""), ("dark", u""))
    MODE_ICONS = ["sun", "moon"]

    PAGES = (
        ("search", u"文件检索", "search"),
        ("theme", u"系统外观", "display"),
        ("settings", u"设置", "sliders"),
    )

    PAGE_HEADERS = {
        "search": (u"文件检索",
                   u"在已索引的文件夹里搜索文档正文，文件名看不出内容的也能找到"),
        "theme": (u"系统外观",
                  u"切换系统全局深浅色，所有应用与任务栏会立即跟随"),
        "settings": (u"设置",
                     u"界面风格、索引库位置与清理"),
    }

    def __init__(self, root):
        self.root = root
        self.store = Store()
        self.queue = queue.Queue()
        self.search_job = None
        self.results = []
        self.folders = []
        self.busy = False
        self.placeholder_active = True
        self.page = "search"
        self._poll_id = None

        self.nav_items = {}
        self.pages = {}
        self.seg_mode = None
        self.seg_style = None
        self.tiles = {}
        self.theme_state = None
        self.theme_hint = None
        self.db_label = None

        saved = _load_settings()
        mode = saved.get("mode") or saved.get("theme") or "light"
        style = saved.get("style") or "mac"

        root.title(u"WindowsTools 工具箱")
        root.geometry("1180x760")
        root.minsize(1020, 660)
        resolve_ui_font(root)
        Theme.apply(style, mode)
        _setup_style()
        root.configure(bg=Theme.BG)
        # Windows 上只走 ICO：Tk 的 iconphoto 会把红蓝调换（蓝底变橙底），
        # 而 ICO 是直接交给系统的 WM_SETICON，颜色正常
        if IS_WINDOWS:
            try:
                _, ico_path = _ensure_icon_files()
                if ico_path is not None:
                    root.iconbitmap(default=str(ico_path))
            except Exception:
                pass
        else:
            self._icon = build_app_icon()
            if self._icon is not None:
                try:
                    root.iconphoto(True, self._icon)
                except Exception:
                    pass
        set_titlebar_dark(root, Theme.MODE == "dark")

        self._build_all()

        root.bind("<Control-f>", lambda event: self._focus_entry())
        root.bind("<Control-F>", lambda event: self._focus_entry())
        root.bind("<Escape>", lambda event: self.clear_search())
        root.bind("<F5>", lambda event: self.reindex_selected())
        root.bind("<Control-Key-1>", lambda event: self.show_page("search"))
        root.bind("<Control-Key-2>", lambda event: self.show_page("theme"))
        root.bind("<Control-Key-3>", lambda event: self.show_page("settings"))

        self._poll_id = root.after(120, self.poll_queue)
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.entry.focus_set()

    # ------------------------------------------------------------ 外壳
    def _build_all(self):
        self.nav_items = {}
        self.pages = {}
        self.seg_mode = None
        self.seg_style = None
        self.tiles = {}
        self.theme_state = None
        self.theme_hint = None

        self._build_sidebar()

        # 侧栏与内容之间一条 1px 细线：同色背景上不画线会分不清边界，
        # 画粗了又像两个程序拼在一起，1px 刚好
        divider = tk.Frame(self.root, bg=Theme.HAIRLINE, width=1)
        divider.pack(side="left", fill="y")

        self.content = tk.Frame(self.root, bg=Theme.BG)
        self.content.pack(side="left", fill="both", expand=True,
                          padx=(34, 26), pady=(18, 18))

        self.pages["search"] = self._build_search_page()
        self.pages["theme"] = self._build_theme_page()
        self.pages["settings"] = self._build_settings_page()

        self._build_menu()
        self.refresh_folders()
        self._reset_results()
        self._show_empty(self.EMPTY_TEXT)
        self.update_status(u"就绪")
        self._refresh_theme_page()
        self._refresh_settings()
        self.show_page(self.page, focus=False)

    def _build_sidebar(self):
        bar = tk.Frame(self.root, bg=Theme.SIDEBAR, width=Theme.NAV_W)
        bar.pack(side="left", fill="y")
        bar.pack_propagate(False)
        self.sidebar = bar

        head = tk.Frame(bar, bg=Theme.SIDEBAR, padx=22, pady=0)
        head.pack(side="top", fill="x", pady=(24, 20))
        tk.Label(head, text=u"WindowsTools", bg=Theme.SIDEBAR, fg=Theme.TEXT,
                 font=_font(13, "bold"), anchor="w").pack(fill="x")
        tk.Label(head, text=u"本地工具集", bg=Theme.SIDEBAR, fg=Theme.FAINT,
                 font=_font(10), anchor="w").pack(fill="x", pady=(3, 0))

        nav = tk.Frame(bar, bg=Theme.SIDEBAR, padx=12)
        nav.pack(side="top", fill="x")
        for key, label, icon in self.PAGES:
            item = NavItem(nav, key, label, icon, self.show_page,
                           height=36, font_size=10, under=Theme.SIDEBAR)
            item.pack(fill="x", pady=2)
            self.nav_items[key] = item

        foot = tk.Frame(bar, bg=Theme.SIDEBAR, padx=12, pady=18)
        foot.pack(side="bottom", fill="x")
        self.seg_mode = Segmented(foot, self.MODE_OPTIONS, Theme.MODE,
                                  self._switch_mode, height=28, padx=8,
                                  under=Theme.SIDEBAR, icons=self.MODE_ICONS)
        self.seg_mode.pack(anchor="w")

        _hairline(bar).pack(side="bottom", fill="x", padx=18)

    def _page_header(self, parent, key, trailing=None):
        title, subtitle = self.PAGE_HEADERS[key]
        head = tk.Frame(parent, bg=Theme.BG)
        head.pack(fill="x", pady=(0, 16))
        text = tk.Frame(head, bg=Theme.BG)
        text.pack(side="left", fill="x", expand=True)
        tk.Label(text, text=title, bg=Theme.BG, fg=Theme.TEXT,
                 font=_font(19, "bold"), anchor="w").pack(fill="x")
        sub = tk.Label(text, text=subtitle, bg=Theme.BG, fg=Theme.MUTED,
                       font=_font(10), anchor="w", justify="left")
        sub.pack(fill="x", pady=(4, 0))
        if trailing is not None:
            holder = tk.Frame(head, bg=Theme.BG)
            holder.pack(side="right", anchor="n")
            trailing(holder)
        return sub

    def show_page(self, key, focus=True):
        if key not in self.pages:
            return
        self.page = key
        for name, frame in self.pages.items():
            if name == key:
                frame.pack(fill="both", expand=True)
            else:
                frame.pack_forget()
        for name, item in self.nav_items.items():
            item.set_active(name == key)
        if key == "theme":
            self._refresh_theme_page()
        elif key == "settings":
            self._refresh_settings()
        elif key == "search" and focus:
            self.entry.focus_set()

    # ------------------------------------------------------------ 检索页
    def _build_search_page(self):
        page = tk.Frame(self.content, bg=Theme.BG)
        self.summary = self._page_header(page, "search")

        field_wrap = tk.Frame(page, bg=Theme.BG, height=40)
        field_wrap.pack(fill="x")
        field_wrap.pack_propagate(False)
        self.field = RoundPanel(field_wrap, radius=Theme.RADIUS_FIELD,
                                fill=Theme.FIELD, under=Theme.BG, pad=0,
                                border=Theme.FIELD_BORDER, shadow=False)
        self.field.pack(fill="both", expand=True)

        box = self.field.inner
        glass = tk.Canvas(box, width=18, height=18, bg=Theme.FIELD,
                          highlightthickness=0, bd=0)
        glass.pack(side="left", padx=(14, 9))
        _draw_icon(glass, "search", 0, 0, 18, Theme.FAINT, 1.5)

        self.clear_btn = tk.Label(box, text=u"\u00d7", bg=Theme.FIELD,
                                  fg=Theme.FAINT, font=_font(14), cursor="hand2")
        self.clear_btn.bind("<Button-1>", lambda event: self.clear_search())

        self.entry = tk.Entry(box, font=_font(11), relief="flat", bd=0,
                              bg=Theme.FIELD, fg=Theme.FAINT,
                              insertbackground=Theme.TEXT, highlightthickness=0)
        self.entry.pack(side="left", fill="both", expand=True, padx=(0, 12))
        self.entry.insert(0, self.PLACEHOLDER)
        self.entry.configure(insertwidth=1, insertbackground=Theme.FIELD)
        self.entry.bind("<FocusIn>", self._on_focus_in)
        self.entry.bind("<FocusOut>", self._on_focus_out)
        self.entry.bind("<KeyPress>", self._on_key_press)
        self.entry.bind("<Return>", lambda event: self.run_search())
        self.entry.bind("<KeyRelease>", self.schedule_search)
        self.entry.bind("<Down>", self._jump_to_results)

        line = tk.Frame(page, bg=Theme.BG)
        line.pack(fill="x", pady=(10, 0))
        self.status = tk.Label(line, text="", bg=Theme.BG, fg=Theme.MUTED,
                               font=_font(10), anchor="w")
        self.status.pack(side="left")
        self.progress = ttk.Progressbar(line, mode="indeterminate", length=90,
                                        style="Thin.Horizontal.TProgressbar")

        body = tk.Frame(page, bg=Theme.BG)
        body.pack(fill="both", expand=True, pady=(Theme.GAP, 0))

        side_wrap = tk.Frame(body, bg=Theme.BG, width=272)
        side_wrap.pack(side="left", fill="y")
        side_wrap.pack_propagate(False)
        side = RoundPanel(side_wrap, border=Theme.BORDER)
        side.pack(fill="both", expand=True)

        head = tk.Frame(side.inner, bg=Theme.CARD)
        head.pack(fill="x", pady=(0, 12))
        tk.Label(head, text=u"索引文件夹", bg=Theme.CARD, fg=Theme.TEXT,
                 font=_font(11, "bold")).pack(side="left")
        self.folder_count = tk.Label(head, text="", bg=Theme.CARD,
                                     fg=Theme.FAINT, font=_font(10))
        self.folder_count.pack(side="right")

        actions = tk.Frame(side.inner, bg=Theme.CARD)
        actions.pack(side="bottom", fill="x", pady=(12, 0))

        self.btn_add = RoundButton(actions, u"添加文件夹", self.choose_folder,
                                   kind="primary", height=34, under=Theme.CARD)
        self.btn_add.pack(side="top", fill="x")

        second = tk.Frame(actions, bg=Theme.CARD)
        second.pack(side="top", fill="x", pady=(8, 0))
        self.btn_refresh = RoundButton(second, u"更新索引", self.reindex_selected,
                                       height=32, under=Theme.CARD)
        self.btn_refresh.pack(side="left", fill="x", expand=True)
        self.btn_remove = RoundButton(second, u"移除", self.remove_selected,
                                      height=32, under=Theme.CARD)
        self.btn_remove.pack(side="left", fill="x", expand=True, padx=(8, 0))

        holder = tk.Frame(side.inner, bg=Theme.CARD)
        holder.pack(fill="both", expand=True)

        self.folder_tree = ttk.Treeview(holder, show="tree", selectmode="browse",
                                        style="Side.Treeview", height=6)
        self.folder_tree.column("#0", width=200, anchor="w")
        self.folder_tree.pack(side="left", fill="both", expand=True)
        scroll = ttk.Scrollbar(holder, orient="vertical",
                               style="Slim.Vertical.TScrollbar",
                               command=self.folder_tree.yview)
        _attach_scroll(self.folder_tree, scroll, holder)
        self.folder_tree.bind("<<TreeviewSelect>>", self._on_folder_select)
        self.folder_tree.bind("<Double-1>", lambda event: self.reindex_selected())

        self.folder_empty = tk.Label(side.inner, bg=Theme.CARD, fg=Theme.FAINT,
                                     font=_font(10), justify="center",
                                     text=u"还没有索引文件夹\n点下面的“添加文件夹”")

        main = tk.Frame(body, bg=Theme.BG)
        main.pack(side="left", fill="both", expand=True, padx=(Theme.GAP, 0))

        pv_wrap = tk.Frame(main, bg=Theme.BG, height=150)
        pv_wrap.pack(side="bottom", fill="x", pady=(Theme.GAP, 0))
        pv_wrap.pack_propagate(False)
        pv = RoundPanel(pv_wrap, border=Theme.BORDER, pad=16)
        pv.pack(fill="both", expand=True)

        head_row = tk.Frame(pv.inner, bg=Theme.CARD)
        head_row.pack(fill="x")
        self.pv_name = tk.Label(head_row, text=u"预览", bg=Theme.CARD,
                                fg=Theme.TEXT, font=_font(11, "bold"), anchor="w")
        self.pv_name.pack(side="left")
        self.pv_path = tk.Label(head_row, text="", bg=Theme.CARD, fg=Theme.FAINT,
                                font=_font(10), anchor="e")
        self.pv_path.pack(side="right")

        pv_box = RoundPanel(pv.inner, radius=Theme.RADIUS_INNER,
                            fill=Theme.PREVIEW, under=Theme.CARD, pad=10,
                            shadow=False)
        pv_box.pack(fill="both", expand=True, pady=(10, 0))
        self.pv_text = self._make_preview_text(pv_box.inner, Theme.PREVIEW)

        card = RoundPanel(main, border=Theme.BORDER)
        card.pack(fill="both", expand=True)

        rhead = tk.Frame(card.inner, bg=Theme.CARD)
        rhead.pack(fill="x", pady=(0, 10))
        tk.Label(rhead, text=u"搜索结果", bg=Theme.CARD, fg=Theme.TEXT,
                 font=_font(11, "bold")).pack(side="left")
        self.result_count = tk.Label(rhead, text="", bg=Theme.CARD,
                                     fg=Theme.FAINT, font=_font(10))
        self.result_count.pack(side="right")

        table = tk.Frame(card.inner, bg=Theme.CARD)
        table.pack(fill="both", expand=True)
        self._build_result_tree(table)

        return page

    # ------------------------------------------------------------ 系统外观页
    def _build_theme_page(self):
        page = tk.Frame(self.content, bg=Theme.BG)

        def trailing(holder):
            if system_theme_available():
                RoundButton(holder, u"系统颜色设置", self.open_color_settings,
                            kind="ghost", height=30, font_size=10, padx=10,
                            icon="sliders", under=Theme.BG).pack(side="right")

        self._page_header(page, "theme", trailing)

        if not system_theme_available():
            card = RoundPanel(page, border=Theme.BORDER, auto_height=True)
            card.pack(fill="x")
            row = tk.Frame(card.inner, bg=Theme.CARD)
            row.pack(fill="x", pady=10)
            icon = tk.Canvas(row, width=22, height=22, bg=Theme.CARD,
                             highlightthickness=0, bd=0)
            icon.pack(side="left", padx=(2, 12))
            _draw_icon(icon, "display", 0, 0, 22, Theme.FAINT, 1.5)
            self.theme_hint = tk.Label(
                row, text=u"这台机器的外观由系统自己决定，没有全局深浅色开关",
                bg=Theme.CARD, fg=Theme.MUTED, font=_font(10), anchor="w")
            self.theme_hint.pack(side="left")
            return page

        card = tk.Frame(page, bg=Theme.BG)
        card.pack(fill="both", expand=True, pady=(6, 0))

        row = tk.Frame(card, bg=Theme.BG)
        row.pack(expand=True)   # 只有两张缩略图，撑开居中，别全堆在页头下面
        row.columnconfigure(0, weight=1)
        row.columnconfigure(3, weight=1)
        dark = system_theme_is_dark()
        for index, mode in enumerate(("light", "dark")):
            tile = AppearanceTile(row, mode, self.pick_system_mode,
                                  active=((mode == "dark") == dark),
                                  under=Theme.BG)
            tile.grid(row=0, column=index + 1,
                      padx=(0, 20) if index == 0 else (0, 0))
            self.tiles[mode] = tile

        return page

    def _refresh_theme_page(self):
        if not self.tiles:
            return
        dark = system_theme_is_dark()
        for mode, tile in self.tiles.items():
            tile.set_active((mode == "dark") == dark)

    def pick_system_mode(self, mode):
        """点了哪张外观预览，就把系统切到那一种明暗。"""
        if self.busy:
            self.update_status(u"正在索引中，完成后再切换系统外观")
            return
        if not system_theme_available():
            self.update_status(u"当前系统没有全局深浅色")
            return
        target_dark = (mode == "dark")
        if system_theme_is_dark() == target_dark:
            return
        if not set_system_theme(target_dark):
            self.update_status(u"切换失败：可能是权限被限制")
            return
        done = u"系统已切到%s模式" % (u"深色" if target_dark else u"浅色")

        def apply():
            self._apply_theme(mode=mode)
            self.update_status(done)

        # 点的是预览片本身，等这次事件走完再拆界面重建
        self.root.after(10, apply)

    def toggle_system_theme(self):
        """旧入口，留给验证脚本与命令行：在深浅之间翻一下。"""
        self.pick_system_mode("light" if system_theme_is_dark() else "dark")

    def open_color_settings(self):
        try:
            if IS_WINDOWS:
                os.startfile("ms-settings:colors")
            elif IS_MACOS:
                subprocess.Popen(["open",
                                  "x-apple.systempreferences:com.apple"
                                  ".Appearance-Settings.extension"])
            else:
                return
        except Exception:
            self.update_status(u"打不开系统设置，请手动在设置里找“外观”")

    # ------------------------------------------------------------ 设置页
    def _build_settings_page(self):
        page = tk.Frame(self.content, bg=Theme.BG)
        self._page_header(page, "settings")

        style_card = RoundPanel(page, border=Theme.BORDER, auto_height=True)
        style_card.pack(fill="x")
        row = tk.Frame(style_card.inner, bg=Theme.CARD)
        row.pack(fill="x")

        left = tk.Frame(row, bg=Theme.CARD)
        left.pack(side="left", fill="x", expand=True)
        tk.Label(left, text=u"界面风格", bg=Theme.CARD, fg=Theme.TEXT,
                 font=_font(11, "bold"), anchor="w").pack(fill="x")
        tk.Label(left, text=u"标准是 macOS 观感：大圆角、留白足；紧凑更接近"
                            u"传统 Windows 软件，行更密、描边更硬。",
                 bg=Theme.CARD, fg=Theme.MUTED, font=_font(10), anchor="w",
                 justify="left", wraplength=520).pack(fill="x", pady=(4, 0))

        self.seg_style = Segmented(row, self.STYLE_OPTIONS, Theme.STYLE,
                                   self._switch_style, height=28, font_size=10,
                                   under=Theme.CARD)
        self.seg_style.pack(side="right")

        db_card = RoundPanel(page, border=Theme.BORDER, auto_height=True)
        db_card.pack(fill="x", pady=(Theme.GAP, 0))

        db_head = tk.Frame(db_card.inner, bg=Theme.CARD)
        db_head.pack(fill="x")
        tk.Label(db_head, text=u"索引库", bg=Theme.CARD, fg=Theme.TEXT,
                 font=_font(11, "bold"), anchor="w").pack(side="left")
        dot = tk.Canvas(db_head, width=16, height=16, bg=Theme.CARD,
                        highlightthickness=0, bd=0, cursor="hand2")
        dot.pack(side="left", padx=(6, 0))
        _draw_icon(dot, "info", 0, 0, 16, Theme.FAINT, 1.3)
        Tooltip(dot, u"索引库是本机的一个数据库文件，只记录哪些文件夹已经建过索引、"
                     u"每篇文档的位置和正文片段。\n\n"
                     u"它不会复制或移动你的原文件，删掉它只是让检索结果变空，"
                     u"原文件仍在原处。")
        self.db_label = tk.Label(db_head, text="", bg=Theme.CARD, fg=Theme.FAINT,
                                 font=_font(10), anchor="e")
        self.db_label.pack(side="right")

        self.db_path_label = tk.Label(db_card.inner, text=str(DATA_DIR),
                                      bg=Theme.CARD, fg=Theme.MUTED,
                                      font=_font(10), anchor="w", justify="left",
                                      wraplength=620)
        self.db_path_label.pack(fill="x", pady=(6, 12))

        buttons = tk.Frame(db_card.inner, bg=Theme.CARD)
        buttons.pack(fill="x")
        RoundButton(buttons, u"打开所在文件夹", self.open_data_dir, height=32,
                    font_size=10, under=Theme.CARD).pack(side="left")
        RoundButton(buttons, u"清空索引", self.clear_index, kind="danger",
                    height=32, font_size=10, under=Theme.CARD).pack(
                        side="left", padx=(8, 0))

        about = RoundPanel(page, border=Theme.BORDER, auto_height=True)
        about.pack(fill="x", pady=(Theme.GAP, 0))
        tk.Label(about.inner, text=u"关于", bg=Theme.CARD, fg=Theme.TEXT,
                 font=_font(11, "bold"), anchor="w").pack(fill="x")
        tk.Label(about.inner,
                 text=u"WindowsTools %s　·　Python 3.8+　·　SQLite FTS5 + 中文 bigram"
                      % APP_VERSION,
                 bg=Theme.CARD, fg=Theme.MUTED, font=_font(10), anchor="w",
                 justify="left").pack(fill="x", pady=(4, 0))
        tk.Label(about.inner,
                 text=u"支持 txt / md / doc / docx / xls / xlsx / ppt / pptx / pdf / wps / et / dps。"
                      u"索引只存在本机，不上传任何内容。",
                 bg=Theme.CARD, fg=Theme.FAINT, font=_font(10), anchor="w",
                 justify="left", wraplength=620).pack(fill="x", pady=(4, 0))

        return page

    def _refresh_settings(self):
        data = self.store.stats()
        if self.db_label is not None:
            self.db_label.configure(text=u"%d 篇文档　·　%s"
                                         % (data["documents"],
                                            _human_size(data["db_bytes"])))

    def open_data_dir(self):
        if not DATA_DIR.is_dir():
            DATA_DIR.mkdir(parents=True, exist_ok=True)
        if not open_path(str(DATA_DIR)):
            self.update_status(u"打不开索引目录：%s" % DATA_DIR)

    def clear_index(self):
        from tkinter import messagebox
        if not messagebox.askyesno(
                u"清空索引",
                u"清空索引库里的全部记录？\n\n文件夹里的原文件不会被删除，"
                u"只是需要重新添加并建立索引。"):
            return
        removed = self.store.clear_all()
        self.refresh_folders()
        self._reset_results()
        self._show_empty(self.EMPTY_TEXT)
        self._refresh_settings()
        self.update_status(u"已清空索引，移除 %d 篇文档" % removed)

    # ------------------------------------------------------------ 公共部件
    def _build_result_tree(self, table):
        columns = ("name", "folder", "snippet")
        self.tree = ttk.Treeview(table, columns=columns, show="headings",
                                 selectmode="browse", height=6)
        self.tree.heading("name", text=u"文件名", anchor="w")
        self.tree.heading("folder", text=u"所在文件夹", anchor="w")
        self.tree.heading("snippet", text=u"命中片段", anchor="w")
        # 三列宽度之和要落在卡片内宽以内（约 560），否则片段列会被窗口边缘切掉，
        # 右边永远看不到省略号；放不下的部分交给 stretch 吃掉
        self.tree.column("name", width=180, minwidth=130, anchor="w", stretch=False)
        self.tree.column("folder", width=112, minwidth=90, anchor="w", stretch=False)
        self.tree.column("snippet", width=250, minwidth=120, anchor="w", stretch=True)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll = ttk.Scrollbar(table, orient="vertical",
                               style="Slim.Vertical.TScrollbar",
                               command=self.tree.yview)
        _attach_scroll(self.tree, scroll, table, autohide=True)
        self.tree.bind("<Double-1>", lambda event: self.open_selected())
        self.tree.bind("<Return>", lambda event: self.open_selected())
        self.tree.bind("<Button-1>", lambda event: self.tree.focus_set())
        self.tree.bind("<<TreeviewSelect>>", self._on_result_select)
        self.tree.bind("<Button-3>", lambda event: self.show_context_menu(event))

        self.empty = tk.Label(table, text="", bg=Theme.CARD, fg=Theme.FAINT,
                              font=_font(10), justify="center")

    def _make_preview_text(self, parent, bg, height=3):
        text = tk.Text(parent, height=height, wrap="word", bd=0, relief="flat",
                       bg=bg, fg=Theme.TEXT, font=_font(10),
                       padx=2, pady=2, highlightthickness=0, cursor="arrow")
        text.pack(fill="both", expand=True)
        text.tag_configure("hl", background=Theme.HL_BG, foreground=Theme.HL_FG)
        text.tag_configure("tip", foreground=Theme.MUTED)
        text.configure(state="disabled")
        return text

    def _build_menu(self):
        self.menu = tk.Menu(self.root, tearoff=0)
        self.menu.add_command(label=u"打开文件", command=self.open_selected)
        self.menu.add_command(label=u"在文件夹中显示", command=self.reveal_selected)
        self.menu.add_separator()
        self.menu.add_command(label=u"复制完整路径", command=self.copy_path)

    # ------------------------------------------------------------ 外观切换
    def _sync_theme_switches(self):
        if self.seg_mode is not None:
            self.seg_mode.set_value(Theme.MODE)
        if self.seg_style is not None:
            self.seg_style.set_value(Theme.STYLE)

    def _switch_mode(self, mode):
        if mode == Theme.MODE:
            return
        self.root.after(10, lambda: self._apply_theme(mode=mode))

    def _switch_style(self, style):
        if style == Theme.STYLE:
            return
        self.root.after(10, lambda: self._apply_theme(style=style))

    def _switch_theme(self, mode):
        """旧名字，保留给验证脚本调用。"""
        self._apply_theme(mode=mode)

    def _apply_theme(self, mode=None, style=None):
        if self.busy:
            self._sync_theme_switches()
            self.update_status(u"正在索引中，完成后再切换外观")
            return
        keep_query = self._query()
        page = self.page
        Theme.apply(style or Theme.STYLE, mode or Theme.MODE)
        _save_setting("style", Theme.STYLE)
        _save_setting("mode", Theme.MODE)
        # 点的是控件本身，等这次事件走完再拆界面
        for child in self.root.winfo_children():
            child.destroy()
        _setup_style()
        self.root.configure(bg=Theme.BG)
        set_titlebar_dark(self.root, Theme.MODE == "dark")
        self._build_all()
        self.show_page(page, focus=False)
        self.placeholder_active = True
        if keep_query:
            self.placeholder_active = False
            self.entry.configure(fg=Theme.TEXT, insertwidth=2,
                                 insertbackground=Theme.TEXT)
            self.entry.delete(0, "end")
            self.entry.insert(0, keep_query)
            self._sync_clear_button()
            self.run_search()

    # ------------------------------------------------------------ 输入框
    _NAV_KEYS = ("Left", "Right", "Up", "Down", "Home", "End", "Prior", "Next",
                 "BackSpace", "Delete", "Tab", "Escape", "Shift_L", "Shift_R",
                 "Control_L", "Control_R", "Alt_L", "Alt_R", "Caps_Lock",
                 "Super_L", "Super_R", "Menu", "KP_Enter")

    def _on_focus_in(self, event=None):
        self.field.set_border(Theme.ACCENT)
        self._sync_clear_button()

    def _on_focus_out(self, event=None):
        self.field.set_border(Theme.FIELD_BORDER)
        if not self.placeholder_active and not self.entry.get().strip():
            self.entry.delete(0, "end")
            self.entry.insert(0, self.PLACEHOLDER)
            self.entry.configure(fg=Theme.FAINT, insertwidth=1,
                                 insertbackground=Theme.FIELD)
            self.placeholder_active = True
        self._sync_clear_button()

    def _on_key_press(self, event):
        """第一次真正输入时才抹掉占位提示，避免一进窗口提示就消失。"""
        if not self.placeholder_active:
            return
        if event.keysym in self._NAV_KEYS:
            return
        self.entry.delete(0, "end")
        self.entry.configure(fg=Theme.TEXT, insertwidth=2,
                             insertbackground=Theme.TEXT)
        self.placeholder_active = False
        self._sync_clear_button()

    def _sync_clear_button(self):
        visible = (not self.placeholder_active) and bool(self.entry.get().strip())
        if visible:
            self.clear_btn.place(relx=1.0, x=-12, rely=0.5, anchor="e")
        else:
            self.clear_btn.place_forget()

    def _focus_entry(self):
        if self.page != "search":
            self.show_page("search", focus=False)
        self.entry.focus_set()
        if not self.placeholder_active:
            self.entry.select_range(0, "end")
        return "break"

    def _query(self):
        if self.placeholder_active:
            return ""
        return self.entry.get().strip()

    def clear_search(self):
        self.entry.delete(0, "end")
        self.placeholder_active = False
        self._on_focus_out()
        self.entry.focus_set()
        self._reset_results()
        self._show_empty(self.EMPTY_TEXT)
        self.update_status(u"就绪")

    # ------------------------------------------------------------ 状态与列表
    def update_status(self, text):
        self.status.configure(text=text)

    def refresh_folders(self):
        self.folders = self.store.list_folders()
        self.folder_tree.delete(*self.folder_tree.get_children())
        for index, folder in enumerate(self.folders):
            self.folder_tree.insert("", "end", iid=str(index),
                                    text=u"%s　（%d）" % (
                                        _elide_middle(folder["path"], 22),
                                        folder["count"]))

        data = self.store.stats()
        self.folder_count.configure(text=u"%d 个" % len(self.folders))
        self.summary.configure(text=u"已索引 %d 篇文档　·　%d 个文件夹　·　%s"
                                    % (data["documents"], data["folders"],
                                       _human_size(data["db_bytes"])))
        if self.db_label is not None:
            self.db_label.configure(text=u"%d 篇文档　·　%s"
                                         % (data["documents"],
                                            _human_size(data["db_bytes"])))
        if self.folders:
            self.folder_empty.place_forget()
        else:
            self.folder_empty.place(relx=0.5, rely=0.42, anchor="center")

    def _selected_folder(self):
        selection = self.folder_tree.selection()
        if not selection:
            return None
        try:
            return self.folders[int(selection[0])]
        except (IndexError, ValueError):
            return None

    def _on_folder_select(self, event=None):
        folder = self._selected_folder()
        if folder:
            self.update_status(u"已选中：%s（%d 篇），双击或按 F5 重建索引"
                               % (_elide_middle(folder["path"], 34), folder["count"]))

    def _show_empty(self, text):
        self.empty.configure(text=text)
        self.empty.place(relx=0.5, rely=0.42, anchor="center")

    def _hide_empty(self):
        self.empty.place_forget()

    def _set_busy(self, busy):
        self.busy = busy
        for button in (self.btn_add, self.btn_refresh, self.btn_remove):
            button.set_enabled(not busy)
        if busy:
            self.progress.pack(side="right")
            self.progress.start(12)
        else:
            self.progress.stop()
            self.progress.pack_forget()

    # ------------------------------------------------------------ 检索
    def schedule_search(self, event=None):
        if self.search_job:
            self.root.after_cancel(self.search_job)
        self.search_job = self.root.after(240, self.run_search)

    def _reset_results(self):
        self.tree.delete(*self.tree.get_children())
        self.results = []
        self.result_count.configure(text="")
        self.pv_name.configure(text=u"预览")
        self.pv_path.configure(text="")
        self.pv_text.configure(state="normal")
        self.pv_text.delete("1.0", "end")
        self.pv_text.insert("1.0", self.TIPS, "tip")
        self.pv_text.configure(state="disabled")

    def run_search(self):
        query = self._query()
        self._reset_results()
        if not query:
            self._show_empty(self.EMPTY_TEXT)
            self.update_status(u"就绪")
            return

        started = time.time()
        self.results = self.store.search(query)
        for index, item in enumerate(self.results):
            path = Path(item["path"])
            tags = ()
            if Theme.USE_ZEBRA and index % 2:
                tags = ("odd",)
            self.tree.insert("", "end", iid=str(index), tags=tags,
                             values=(path.name, path.parent.name or str(path.parent),
                                     _gui_snippet(item["snippet"])))
        if Theme.USE_ZEBRA:
            self.tree.tag_configure("odd", background=Theme.ZEBRA)
        elapsed = max(1, int((time.time() - started) * 1000))

        if self.results:
            self._hide_empty()
            self.result_count.configure(text=u"%d 条　·　%d 毫秒"
                                             % (len(self.results), elapsed))
            self.update_status(u"找到 %d 条结果" % len(self.results))
            self.tree.selection_set("0")
            self.tree.focus("0")
        else:
            self._show_empty(u"没有找到包含「%s」的文件\n换个关键词，"
                             u"或先在左侧添加该文件夹" % query)
            self.result_count.configure(text=u"0 条")
            self.update_status(u"没有匹配结果")

    def _jump_to_results(self, event=None):
        if self.results:
            self.tree.focus_set()
            if not self.tree.selection():
                self.tree.selection_set("0")
        return "break"

    def _on_result_select(self, event=None):
        selection = self.tree.selection()
        if not selection:
            return
        try:
            item = self.results[int(selection[0])]
        except (IndexError, ValueError):
            return
        path = Path(item["path"])
        self.pv_name.configure(text=path.name)
        self.pv_path.configure(text=_elide_middle(str(path), 56))

        self.pv_text.configure(state="normal")
        self.pv_text.delete("1.0", "end")
        for segment in re.split(r"(\[\[.*?\]\])", item["snippet"] or ""):
            if segment.startswith("[[") and segment.endswith("]]"):
                self.pv_text.insert("end", segment[2:-2], "hl")
            else:
                self.pv_text.insert("end", segment)
        self.pv_text.configure(state="disabled")

    def open_selected(self):
        selection = self.tree.selection()
        if not selection:
            return
        item = self.results[int(selection[0])]
        if not open_path(item["path"]):
            self.update_status(u"无法打开：%s" % item["path"])

    def reveal_selected(self):
        selection = self.tree.selection()
        if not selection:
            return
        item = self.results[int(selection[0])]
        reveal_path(item["path"])

    def copy_path(self):
        selection = self.tree.selection()
        if not selection:
            return
        item = self.results[int(selection[0])]
        self.root.clipboard_clear()
        self.root.clipboard_append(item["path"])
        self.update_status(u"已复制完整路径")

    def show_context_menu(self, event):
        row = self.tree.identify_row(event.y)
        if row:
            self.tree.selection_set(row)
            try:
                self.menu.tk_popup(event.x_root, event.y_root)
            finally:
                self.menu.grab_release()

    # ------------------------------------------------------------ 索引
    def choose_folder(self):
        from tkinter import filedialog
        folder = filedialog.askdirectory(title=u"选择要建立索引的文件夹")
        if not folder:
            return
        self.store.add_folder(folder)
        self.refresh_folders()
        self.start_index(folder)

    def reindex_selected(self):
        folder = self._selected_folder()
        if not folder:
            self.update_status(u"请先在左侧选中一个文件夹")
            return
        self.start_index(folder["path"])

    def remove_selected(self):
        folder = self._selected_folder()
        if not folder:
            self.update_status(u"请先在左侧选中一个文件夹")
            return
        from tkinter import messagebox
        if not messagebox.askyesno(
                u"移除索引",
                u"从索引中移除：\n%s\n\n该文件夹里的文件不会被删除。" % folder["path"]):
            return
        removed = self.store.remove_folder(folder["id"])
        self.refresh_folders()
        self._reset_results()
        self._show_empty(self.EMPTY_TEXT)
        self.update_status(u"已移除 %d 篇文档的索引" % removed)

    def start_index(self, folder):
        if self.busy:
            self.update_status(u"正在索引中，请等待当前任务结束")
            return
        self._set_busy(True)
        self.update_status(u"正在扫描：%s" % folder)
        thread = threading.Thread(target=self.index_worker, args=(folder,),
                                  daemon=True)
        thread.start()

    def index_worker(self, folder):
        try:
            self.store.index_folder(
                folder,
                progress=lambda message: self.queue.put(("status", message)))
        except Exception as exc:
            self.queue.put(("status", u"索引出错：%s" % exc))
        finally:
            self.queue.put(("refresh", None))

    def poll_queue(self):
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "status":
                    self.update_status(payload)
                elif kind == "refresh":
                    self._set_busy(False)
                    self.refresh_folders()
                    self.update_status(u"索引已更新")
                    if self._query():
                        self.run_search()
        except queue.Empty:
            pass
        except tk.TclError:
            return  # 窗口已经关了，不用再排下一轮
        try:
            self._poll_id = self.root.after(120, self.poll_queue)
        except tk.TclError:
            pass

    def on_close(self):
        """关窗时先撤掉排队中的轮询，再关库，避免回调打到已销毁的解释器。"""
        if self._poll_id is not None:
            try:
                self.root.after_cancel(self._poll_id)
            except Exception:
                pass
            self._poll_id = None
        try:
            self.store.close()
        except Exception:
            pass
        self.root.destroy()


def enable_dpi_awareness():
    """告诉 Windows「这个进程自己会按 DPI 缩放」。

    不声明的话，系统会把整窗按位图放大——125%/150% 缩放下字全部发虚，
    字号越小越糊。Tk 自己读得到真实 DPI，声明之后会按 1.33~2.0 的 scaling
    重新排布，字是直接画的，边缘清楚。
    """
    if not IS_WINDOWS:
        return
    try:
        # Win8.1+：1 = system aware，跨屏拖动不重排，但不再被位图拉伸
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def run_gui():
    if not _TK_OK:
        print(u"缺少 tkinter，无法打开图形界面。")
        print(u"麒麟 / UOS / Ubuntu 请先安装：sudo apt install python3-tk")
        print(u"或者改用命令行：python3 ftsearch.py search 关键词")
        return 1
    enable_dpi_awareness()
    root = tk.Tk()
    SearchWindow(root)
    root.mainloop()
    return 0


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    return run_cli(sys.argv)


if __name__ == "__main__":
    sys.exit(main())
