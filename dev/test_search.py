# -*- coding: utf-8 -*-
"""索引与检索的回归测试（不启动界面，不读写真实索引库）。

覆盖的场景取自真实反馈：
  1. 选中的目录下面全是子文件夹，一个可读文件都没有 —— 之前搜什么都是空的
  2. 多层嵌套目录 —— 深层的文件与文件夹都要收进来
  3. 文件与文件夹名字里都含同一个关键词 —— 两个都要出结果，且类型标对
  4. 正文检索、大小写、多关键词 AND
  5. 重复扫描幂等、删除后失效条目被清掉
  6. 版本库/依赖缓存目录被跳过

运行：
    python dev/test_search.py            # 用当前解释器
    或指定 3.8： .buildenv38/Scripts/python.exe dev/test_search.py
"""

import os
import shutil
import sys
import tempfile
import traceback
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(ROOT / "file-search"))

# 别让测试碰到真实索引库：导入前把用户数据目录指到临时位置
_SCRATCH = tempfile.mkdtemp(prefix="ftsearch-test-")
os.environ["LOCALAPPDATA"] = _SCRATCH
os.environ["XDG_DATA_HOME"] = _SCRATCH

import ftsearch  # noqa: E402


def touch(path, text=None):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    if text is None:
        path.write_bytes(b"")
    else:
        path.write_text(text, encoding="utf-8")
    return path


def names(results, only_dirs=False, only_files=False):
    out = []
    for item in results:
        if only_dirs and not item["is_dir"]:
            continue
        if only_files and item["is_dir"]:
            continue
        out.append(Path(item["path"]).name)
    return out


class Case(object):
    def __init__(self, db_path):
        self.db_path = db_path
        self.store = ftsearch.Store(db_path)

    def close(self):
        self.store.close()

    def fresh(self):
        self.store.clear_all()
        for entry in Path(self.db_path).parent.iterdir():
            if entry.name.endswith(("-wal", "-shm")):
                continue


def build_only_subdirs(base):
    """场景一：根目录下只有子文件夹，没有任何受支持的文档。"""
    base = Path(base)
    for name in ("销售合同", "财务报表", "人事档案"):
        (base / name).mkdir(parents=True, exist_ok=True)
    # 有内容的子文件夹，但里面只有一个不支持的扩展名
    touch(base / "设计稿" / "封面.psd")
    return base


def build_nested(base):
    """场景二：四层嵌套，最深处放一个 txt。"""
    base = Path(base)
    deep = base / "项目资料" / "2024" / "第四季度" / "复盘"
    deep.mkdir(parents=True, exist_ok=True)
    touch(deep / "复盘要点.txt", "本季度重点是渠道下沉与库存周转。")
    touch(base / "项目资料" / "说明.md", "顶层说明文件。")
    return base


def build_mixed(base):
    """场景三：文件和文件夹名字里都有「预算」。"""
    base = Path(base)
    (base / "2024预算").mkdir(parents=True, exist_ok=True)
    touch(base / "2024预算" / "明细.txt", "差旅费与设备采购。")
    touch(base / "预算说明.txt", "本文件正文不含关键词标题。")
    touch(base / "其他.txt", "预算在这里出现在正文里，不在文件名上。")
    return base


# ------------------------------------------------------------------ 用例

def case_only_subdirs(db_path):
    base = Path(tempfile.mkdtemp(dir=_SCRATCH, prefix="only-dirs-"))
    build_only_subdirs(base)
    case = Case(db_path)
    try:
        stats, errors = case.store.index_folder(str(base))
        assert not errors, errors
        assert stats["dirs"] >= 4, u"子文件夹没有被收录：%r" % stats
        for keyword, expected in ((u"销售", u"销售合同"),
                                  (u"报表", u"财务报表"),
                                  (u"设计稿", u"设计稿")):
            hits = case.store.search(keyword)
            got = names(hits, only_dirs=True)
            assert expected in got, u"搜「%s」没找到文件夹 %s，实际：%r" % (
                keyword, expected, got)
        # 空文件夹里的文件是 .psd，不该产生文件结果
        assert not names(case.store.search(u"封面")), u"不该收录 .psd"
    finally:
        case.close()
        shutil.rmtree(str(base), ignore_errors=True)


def case_nested_depth(db_path):
    base = Path(tempfile.mkdtemp(dir=_SCRATCH, prefix="nested-"))
    build_nested(base)
    case = Case(db_path)
    try:
        stats, errors = case.store.index_folder(str(base))
        assert not errors, errors
        deep_dir = u"复盘"
        hits = case.store.search(deep_dir)
        got = names(hits, only_dirs=True)
        assert deep_dir in got, u"第四层目录没被收录，实际：%r" % got

        hits = case.store.search(u"复盘要点")
        got = names(hits, only_files=True)
        assert u"复盘要点.txt" in got, u"深层文件没被收录，实际：%r" % got

        hits = case.store.search(u"库存周转")
        got = names(hits)
        assert u"复盘要点.txt" in got, u"深层文件正文没被索引，实际：%r" % got

        # 顶层文件同样在
        assert u"说明.md" in names(case.store.search(u"说明"))
    finally:
        case.close()
        shutil.rmtree(str(base), ignore_errors=True)


def case_file_and_dir_same_keyword(db_path):
    base = Path(tempfile.mkdtemp(dir=_SCRATCH, prefix="mixed-"))
    build_mixed(base)
    case = Case(db_path)
    try:
        case.store.index_folder(str(base))
        hits = case.store.search(u"预算")
        dir_names = names(hits, only_dirs=True)
        file_names = names(hits, only_files=True)
        assert u"2024预算" in dir_names, u"同名文件夹没命中：%r" % dir_names
        assert u"预算说明.txt" in file_names, u"同名文件没命中：%r" % file_names
        # 正文命中也要在
        assert u"其他.txt" in file_names, u"正文命中没出现：%r" % file_names
        # 名字命中的应该排在正文命中的前面
        order = [Path(item["path"]).name for item in hits]
        assert order.index(u"预算说明.txt") < order.index(u"其他.txt"), \
            u"名字命中没有排在正文命中之前：%r" % order
    finally:
        case.close()
        shutil.rmtree(str(base), ignore_errors=True)


def case_parent_folder_keyword(db_path):
    """搜上层文件夹名，应该带出它里面的文件。"""
    base = Path(tempfile.mkdtemp(dir=_SCRATCH, prefix="parent-"))
    touch(Path(base) / "出差" / "2024" / "报销单.txt", "交通与住宿。")
    case = Case(db_path)
    try:
        case.store.index_folder(str(base))
        got = names(case.store.search(u"出差"))
        assert u"报销单.txt" in got, u"上级目录名没参与匹配：%r" % got
    finally:
        case.close()
        shutil.rmtree(str(base), ignore_errors=True)


def case_case_and_multi_term(db_path):
    base = Path(tempfile.mkdtemp(dir=_SCRATCH, prefix="case-"))
    touch(Path(base) / "MonthlyReport.txt", "Revenue and cost breakdown.")
    touch(Path(base) / "Other.txt", "Revenue only.")
    case = Case(db_path)
    try:
        case.store.index_folder(str(base))
        got = names(case.store.search(u"monthlyreport"))
        assert u"MonthlyReport.txt" in got, u"英文名大小写没忽略：%r" % got
        got = names(case.store.search(u"revenue cost"))
        assert u"MonthlyReport.txt" in got, u"多关键词 AND 失效：%r" % got
        assert u"Other.txt" not in got, u"多关键词应该按 AND 处理：%r" % got
        got = names(case.store.search(u"REVENUE"))
        assert u"Other.txt" in got, u"正文大小写没忽略：%r" % got
    finally:
        case.close()
        shutil.rmtree(str(base), ignore_errors=True)


def case_idempotent_and_stale(db_path):
    base = Path(tempfile.mkdtemp(dir=_SCRATCH, prefix="stale-"))
    touch(Path(base) / "甲" / "a.txt", "内容 A")
    touch(Path(base) / "乙" / "b.txt", "内容 B")
    case = Case(db_path)
    try:
        first, _ = case.store.index_folder(str(base))
        before = case.store.stats()
        second, _ = case.store.index_folder(str(base))
        after = case.store.stats()
        assert second["indexed"] == 0, u"重复扫描又新增了：%r" % second
        assert second["unchanged"] >= 2, u"未变计数不对：%r" % second
        assert before["documents"] == after["documents"], u"条目数被重复写入"
        assert first["dirs"] >= 2, u"子文件夹没收录：%r" % first

        # 删掉一个文件夹和一个文件，再扫一遍应把它们清理掉
        shutil.rmtree(str(Path(base) / "乙"))
        os.remove(str(Path(base) / "甲" / "a.txt"))
        third, _ = case.store.index_folder(str(base))
        assert third["removed"] >= 2, u"失效条目没清掉：%r" % third
        assert not names(case.store.search(u"乙")), u"已删除的文件夹还在结果里"
        assert not names(case.store.search(u"a.txt")), u"已删除的文件还在结果里"
    finally:
        case.close()
        shutil.rmtree(str(base), ignore_errors=True)


def case_skip_dirs(db_path):
    base = Path(tempfile.mkdtemp(dir=_SCRATCH, prefix="skip-"))
    touch(Path(base) / ".git" / "内部说明.txt", "不该被收录")
    touch(Path(base) / "node_modules" / "包说明.txt", "不该被收录")
    touch(Path(base) / "正常" / "要收录.txt", "应该被收录")
    case = Case(db_path)
    try:
        case.store.index_folder(str(base))
        assert not names(case.store.search(u"内部说明")), u".git 被遍历了"
        assert not names(case.store.search(u"包说明")), u"node_modules 被遍历了"
        assert u"要收录.txt" in names(case.store.search(u"要收录")), u"正常目录漏了"
        assert not names(case.store.search(u".git"), only_dirs=True), \
            u".git 目录本身也被收录了"
    finally:
        case.close()
        shutil.rmtree(str(base), ignore_errors=True)


def case_folder_stats(db_path):
    base = Path(tempfile.mkdtemp(dir=_SCRATCH, prefix="stats-"))
    touch(Path(base) / "一" / "x.txt", "x")
    touch(Path(base) / "二" / "三" / "y.txt", "y")
    case = Case(db_path)
    try:
        case.store.index_folder(str(base))
        folders = case.store.list_folders()
        assert len(folders) == 1, u"索引文件夹数量不对：%r" % folders
        info = folders[0]
        assert info["count"] == 2, u"文档计数不对：%r" % info
        assert info["dirs"] == 3, u"子文件夹计数不对：%r" % info
        stats = case.store.stats()
        assert stats["documents"] == 2 and stats["directories"] == 3, stats

        # 移除这个索引文件夹后，文档与子文件夹都应清空
        removed = case.store.remove_folder(info["id"])
        assert removed == 5, u"移除数量不对：%r" % removed
        assert case.store.stats()["documents"] == 0
    finally:
        case.close()
        shutil.rmtree(str(base), ignore_errors=True)


def case_limit(db_path):
    base = Path(tempfile.mkdtemp(dir=_SCRATCH, prefix="limit-"))
    for index in range(12):
        touch(Path(base) / (u"报告%d" % index) / (u"报告%d.txt" % index), u"内容")
    case = Case(db_path)
    try:
        case.store.index_folder(str(base))
        hits = case.store.search(u"报告", limit=5)
        assert len(hits) == 5, u"limit 没生效：%d" % len(hits)
    finally:
        case.close()
        shutil.rmtree(str(base), ignore_errors=True)


def case_like_wildcards(db_path):
    """关键词里的 % 与 _ 应当按字面匹配，不能当通配符。"""
    base = Path(tempfile.mkdtemp(dir=_SCRATCH, prefix="wild-"))
    touch(Path(base) / u"完成度100%.txt", u"报表")
    touch(Path(base) / u"完成度1000.txt", u"报表")
    touch(Path(base) / u"a_b.txt", u"报表")
    touch(Path(base) / u"axb.txt", u"报表")
    case = Case(db_path)
    try:
        case.store.index_folder(str(base))
        got = names(case.store.search(u"100%"))
        assert got == [u"完成度100%.txt"], u"% 被当成通配符了：%r" % got
        got = names(case.store.search(u"a_b"))
        assert got == [u"a_b.txt"], u"_ 被当成通配符了：%r" % got
    finally:
        case.close()
        shutil.rmtree(str(base), ignore_errors=True)


def case_upgrade_old_index(db_path):
    """旧版（schema 2，没有 kind/name 列）的库能就地升级，目录列表不丢。"""
    import sqlite3
    base = Path(tempfile.mkdtemp(dir=_SCRATCH, prefix="upgrade-"))
    touch(Path(base) / u"旧目录" / u"旧文件.txt", u"旧内容")

    conn = sqlite3.connect(str(db_path))
    conn.execute("CREATE TABLE meta (key TEXT PRIMARY KEY, value TEXT)")
    conn.execute("CREATE TABLE folders (id INTEGER PRIMARY KEY, path TEXT UNIQUE"
                 " NOT NULL, added_at REAL, last_scan REAL)")
    conn.execute("CREATE TABLE docs (id INTEGER PRIMARY KEY, path TEXT UNIQUE NOT"
                 " NULL, mtime REAL, size INTEGER, ext TEXT, body TEXT,"
                 " indexed_at REAL)")
    conn.execute("CREATE VIRTUAL TABLE fts USING fts5(tokens)")
    conn.execute("INSERT INTO folders(path, added_at, last_scan) VALUES (?,?,?)",
                 (str(base), 0, 0))
    conn.execute("INSERT INTO docs(path, mtime, size, ext, body, indexed_at)"
                 " VALUES (?,?,?,?,?,?)",
                 (str(base / u"旧目录" / u"旧文件.txt"), 0, 0, ".txt", u"旧内容", 0))
    conn.commit()
    conn.close()

    store = ftsearch.Store(str(db_path))
    try:
        assert store.needs_reindex(), u"升级后没标记需要重建"
        assert len(store.list_folders()) == 1, u"升级时把目录列表丢了"
        assert store.stats()["documents"] == 0, u"旧文档应被清空"
        stats, _ = store.index_folder(str(base))
        assert stats["dirs"] >= 1, u"重建时没有收录子文件夹"
        assert not store.needs_reindex(), u"重建完成后标记没清掉"
        got = names(store.search(u"旧目录"), only_dirs=True)
        assert u"旧目录" in got, u"重建后搜不到文件夹：%r" % got
    finally:
        store.close()
        shutil.rmtree(str(base), ignore_errors=True)


CASES = [
    (u"仅含子文件夹的目录能搜到文件夹名", case_only_subdirs),
    (u"多层嵌套目录的文件与文件夹都收录", case_nested_depth),
    (u"文件与文件夹同名关键词同时命中", case_file_and_dir_same_keyword),
    (u"上层文件夹名参与匹配", case_parent_folder_keyword),
    (u"大小写与多关键词 AND", case_case_and_multi_term),
    (u"重复扫描幂等且清理失效条目", case_idempotent_and_stale),
    (u"版本库与依赖缓存目录被跳过", case_skip_dirs),
    (u"文件夹计数与移除", case_folder_stats),
    (u"结果条数上限", case_limit),
    (u"关键词里的通配符按字面匹配", case_like_wildcards),
    (u"旧版索引就地升级", case_upgrade_old_index),
]


def main():
    print(u"Python %s" % sys.version.split()[0])
    print(u"临时目录 %s" % _SCRATCH)
    failures = 0
    for index, (title, func) in enumerate(CASES, 1):
        db_path = Path(_SCRATCH) / ("case-%02d.db" % index)
        try:
            func(str(db_path))
        except AssertionError as exc:
            failures += 1
            print(u"[失败] %s：%s" % (title, exc))
        except Exception:
            failures += 1
            print(u"[异常] %s" % title)
            traceback.print_exc()
        else:
            print(u"[通过] %s" % title)
        for suffix in ("", "-wal", "-shm"):
            candidate = Path(str(db_path) + suffix)
            if candidate.exists():
                try:
                    candidate.unlink()
                except OSError:
                    pass
    total = len(CASES)
    print(u"-" * 40)
    print(u"%d/%d 通过" % (total - failures, total))
    return 1 if failures else 0


if __name__ == "__main__":
    code = main()
    shutil.rmtree(_SCRATCH, ignore_errors=True)
    sys.exit(code)
