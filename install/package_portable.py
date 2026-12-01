# -*- coding: utf-8 -*-
"""把 PyInstaller 产物打成「解压即可运行」的绿色包，并当场验证一遍。

这个脚本存在的理由很直接：以前是手工右键压缩，压完不验；
少一个 lib 目录、少一层 data、或者 exe 单独被拖出去，用户看到的都是
"双击没反应"。现在把「组件齐不齐」「解压出来还能不能跑」变成脚本里的断言。

用法：
    python install/package_portable.py --dist dist/WindowsTools --variant win10-11
    python install/package_portable.py --dist dist-win7/WindowsTools --variant win7

做的事：
    1. 检查产物里该有的东西（exe、运行库目录、lib 下的 pypdf/olefile/xlrd、data）
    2. 复制到 _dist_stage/，补上 data/、使用说明.txt、诊断.bat
    3. 就地跑 doctor 与 selftest，跑不过直接中止
    4. 清掉试跑产生的索引与报告，压缩
    5. 把 zip 解到临时目录，再跑一次 doctor —— 这一步才是"解压即可运行"的证据
"""

import argparse
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
STAGE_ROOT = ROOT / "_dist_stage"

REQUIRED_LIBS = ("pypdf", "olefile", "xlrd")

README = u"""WindowsTools 便携绿色版 使用说明
========================================

一、怎么运行
  1. 先把压缩包整个解压到一个你有写权限的文件夹，例如 D:\\WindowsTools。
     不要在压缩软件里直接双击 exe。
  2. 双击 WindowsTools.exe 启动。不需要安装，也不需要装 Python。
  3. 整个文件夹可以搬到 U 盘或别的电脑，拷走就能用。

二、文件夹里都是什么
  WindowsTools.exe                       主程序
  _internal\\（或本目录下的 .dll / .pyd）   运行环境：Python、界面库、解析库
  data\\                                  索引库与界面设置，删掉等于清空索引
  诊断.bat                               打不开时双击它，生成「诊断报告.txt」
  使用说明.txt                           本文件

三、打不开怎么办
  1. 先双击 诊断.bat，把它生成的「诊断报告.txt」发给开发者。
  2. 只把 WindowsTools.exe 单独拷出去是打不开的：它旁边的运行库要一起带走。
  3. 首次启动如果弹出「需要重建索引」，点「是」即可，之后不用再管。

四、索引放在哪里
  绿色版优先使用本文件夹下的 data\\；如果这个位置不可写（放在 Program Files、
  只读 U 盘、网络盘里），程序会自动改用当前用户的数据目录，并在诊断报告里写明。
{extra}"""

EXTRA_WIN7 = u"""
五、Windows 7 专用说明
  1. 本包是 32 位版本，Windows 7 SP1 32 位 / 64 位都能用；
     Windows 10 / 11 请改用 win10-11 版，两者不能混用。
  2. 系统需要先装两个微软补丁（Windows Update 会自动推送）：
       KB2533623（安全加载 API）—— 缺它会报「DLL load failed 参数不正确」
       KB2999226（通用 C 运行库）—— 缺它会报缺少 api-ms-win-crt-*.dll
  3. 补丁装完需要重启一次。
"""

DOCTOR_BAT = u"""@echo off
rem 打不开的时候运行这个：跑一遍自检，并把报告用记事本打开
chcp 936 >nul
cd /d "%~dp0"
echo 正在检查运行环境，请稍候……
echo.
"%~dp0WindowsTools.exe" doctor
echo.
if exist "%~dp0诊断报告.txt" (
    start "" notepad "%~dp0诊断报告.txt"
    goto :eof
)
if exist "%LOCALAPPDATA%\\FileSearch\\诊断报告.txt" (
    start "" notepad "%LOCALAPPDATA%\\FileSearch\\诊断报告.txt"
    goto :eof
)
echo 没有生成报告文件，请把上面的文字截图发给开发者。
pause
"""


def fail(message):
    print("  [失败] " + message)
    raise SystemExit(1)


def check_dist(dist):
    """产物必须齐全。PyInstaller 6 用 _internal 装运行库，5.x 直接平铺。"""
    dist = Path(dist)
    if not (dist / "WindowsTools.exe").is_file():
        fail("找不到 WindowsTools.exe：%s" % dist)
    internal = dist / "_internal"
    vendor_dir = internal if internal.is_dir() else dist
    for pattern in ("python3*.dll",):
        if not list(vendor_dir.glob(pattern)):
            fail("缺少 %s（%s）" % (pattern, vendor_dir))
    lib_dir = vendor_dir / "lib"
    if not lib_dir.is_dir():
        fail("缺少 lib 目录（%s）" % lib_dir)
    for name in REQUIRED_LIBS:
        if not (lib_dir / name).is_dir():
            fail("lib 下缺少 %s" % name)
    tcl = vendor_dir / "tcl"
    tk = vendor_dir / "tk"
    if not ((vendor_dir / "_tcl_data").is_dir() or (tcl.is_dir() and tk.is_dir())):
        fail("缺少 Tcl/Tk 运行数据（界面会起不来）")
    print("  [通过] 产物组件检查：exe、运行库、lib/%s、Tcl/Tk"
          % "/".join(REQUIRED_LIBS))
    return vendor_dir


def write_text(path, text, encoding):
    with open(str(path), "w", encoding=encoding, newline="\r\n") as handle:
        handle.write(text)


def stage(dist, variant, name):
    stage_dir = STAGE_ROOT / name / "WindowsTools"
    if stage_dir.parent.exists():
        shutil.rmtree(str(stage_dir.parent))
    shutil.copytree(str(dist), str(stage_dir),
                    ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
    # lib 里留着开发机生成的 __pycache__ 只会把包撑大，版本还可能对不上，顺手清掉
    for cache in stage_dir.rglob("__pycache__"):
        shutil.rmtree(str(cache), ignore_errors=True)
    (stage_dir / "data").mkdir(exist_ok=True)

    extra = EXTRA_WIN7 if variant == "win7" else u""
    readme = README.format(extra=extra)
    # 记事本在 Win7 上不认无 BOM 的 UTF-8，写成带 BOM 的才不会乱码
    write_text(stage_dir / u"使用说明.txt", readme, "utf-8-sig")
    write_text(stage_dir / u"诊断.bat", DOCTOR_BAT, "gbk")

    if variant == "win7":
        shims = ROOT / "build" / "win7-shims"
        if not shims.is_dir():
            fail("缺少 Win7 兼容 DLL 目录 build/win7-shims")
        count = 0
        for item in shims.glob("*.dll"):
            shutil.copy2(str(item), str(stage_dir / item.name))
            count += 1
        print("  [通过] 已放入 Win7 兼容运行库 %d 个 DLL" % count)
    return stage_dir


def run_exe(stage_dir, args, timeout=300):
    exe = stage_dir / "WindowsTools.exe"
    flags = 0x08000000 if os.name == "nt" else 0   # CREATE_NO_WINDOW
    try:
        proc = subprocess.run([str(exe)] + args, cwd=str(stage_dir),
                              stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                              timeout=timeout, creationflags=flags)
    except subprocess.TimeoutExpired:
        return None, "", "超时（%d 秒）" % timeout
    out = proc.stdout.decode("utf-8", "replace")
    err = proc.stderr.decode("utf-8", "replace")
    return proc.returncode, out, err


def verify_runs(stage_dir, label):
    code, out, err = run_exe(stage_dir, ["doctor"])
    report = stage_dir / u"诊断报告.txt"
    if report.exists():
        text = report.read_text(encoding="utf-8-sig", errors="replace")
    else:
        text = out
    if u"结论：各项检查通过" not in text:
        print(text[-1500:])
        if err:
            print(err[-800:])
        fail("%s doctor 未通过（退出码 %s）" % (label, code))
    code, out, err = run_exe(stage_dir, ["selftest"])
    if code != 0 or u"界面自检通过" not in out:
        print(out[-800:])
        print(err[-800:])
        fail("%s 界面自检未通过（退出码 %s）" % (label, code))
    print("  [通过] %s 试跑：doctor 全部检查通过，界面自检通过" % label)


def clean_runtime(stage_dir):
    """试跑会生成索引库和诊断报告，打包前擦干净，别把开发机的状态发出去。"""
    data = stage_dir / "data"
    if data.is_dir():
        for item in data.iterdir():
            if item.is_dir():
                shutil.rmtree(str(item), ignore_errors=True)
            else:
                try:
                    item.unlink()
                except OSError:
                    pass
    for pattern in ("诊断报告.txt", "crash-*.log", "settings.json"):
        for item in stage_dir.glob(pattern):
            try:
                item.unlink()
            except OSError:
                pass


def make_zip(top_dir, zip_path):
    """压成一个以 WindowsTools/ 为顶层目录的 zip（解压后直接看到 exe 和 _internal）。"""
    top_dir = Path(top_dir)
    base = top_dir.parent
    zip_path.parent.mkdir(parents=True, exist_ok=True)
    if zip_path.exists():
        zip_path.unlink()
    with zipfile.ZipFile(str(zip_path), "w", zipfile.ZIP_DEFLATED, 6) as zf:
        entries = sorted(top_dir.rglob("*"))
        # 空目录要显式写一条，否则解压后 data/ 不存在，绿色版就退化成写用户目录
        for item in entries:
            if item.is_dir():
                zf.writestr(zipfile.ZipInfo(str(item.relative_to(base)) + "/"), b"")
        for item in entries:
            if item.is_file():
                zf.write(str(item), str(item.relative_to(base)))


def verify_zip(zip_path, label):
    """解压到临时目录再跑一次：确认压缩包本身没丢文件、路径没套错层。"""
    temp = Path(tempfile.mkdtemp(prefix="wt-zip-verify-"))
    try:
        with zipfile.ZipFile(str(zip_path)) as zf:
            zf.extractall(str(temp))
        root = temp / "WindowsTools"
        if not (root / "WindowsTools.exe").is_file():
            fail("%s 解压后没有 WindowsTools.exe（压缩包层级不对）" % label)
        verify_runs(root, label + " 解压后")
    finally:
        shutil.rmtree(str(temp), ignore_errors=True)


def sha256_of(path):
    digest = hashlib.sha256()
    with open(str(path), "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def main():
    parser = argparse.ArgumentParser(description="打包 WindowsTools 绿色版并验证")
    parser.add_argument("--dist", required=True, help="PyInstaller 产物目录")
    parser.add_argument("--variant", required=True,
                        choices=("win10-11", "win7"), help="目标平台")
    parser.add_argument("--version", default="0.1.1", help="版本号")
    parser.add_argument("--outdir", default=str(ROOT / "release"))
    parser.add_argument("--skip-verify", action="store_true",
                        help="跳过试跑（只建议在无法运行 Windows 程序的机器上用）")
    args = parser.parse_args()

    dist = Path(args.dist).resolve()
    if not dist.is_dir():
        fail("产物目录不存在：%s" % dist)
    name = "WindowsTools-%s-%s-portable" % (args.version, args.variant)
    outdir = Path(args.outdir)

    print("打包 %s" % name)
    check_dist(dist)
    stage_dir = stage(dist, args.variant, name)
    if not args.skip_verify:
        verify_runs(stage_dir, "暂存目录")
    clean_runtime(stage_dir)

    zip_path = outdir / (name + ".zip")
    make_zip(stage_dir, zip_path)
    print("  [完成] %s（%.1f MB）" % (zip_path.name,
                                     zip_path.stat().st_size / 1024.0 / 1024.0))
    if not args.skip_verify:
        verify_zip(zip_path, "压缩包")
    print("  SHA256 %s" % sha256_of(zip_path))
    print("  生成时间 %s" % time.strftime("%Y-%m-%d %H:%M:%S"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
