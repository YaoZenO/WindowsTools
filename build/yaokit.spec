# -*- mode: python ; coding: utf-8 -*-
# 路径全部由 SPECPATH 推出来，不在文件里写死 D:\... —— 否则别人 clone 下来直接构建失败。

import os

ROOT = os.path.dirname(SPECPATH)                  # 仓库根目录
SRC = os.path.join(ROOT, 'file-search')
LIB = os.path.join(SRC, 'lib')

a = Analysis(
    [os.path.join(SRC, 'ftsearch.py')],
    # pathex 里必须有 lib：源文件是用 sys.path 动态插入 lib 再 import 的，
    # PyInstaller 静态看不出这条路径。少了它，pypdf 不会被分析，
    # 它依赖的标准库（secrets）就不会被收进来 —— 打包版里 PDF 会静默失效。
    pathex=[SRC, LIB],
    binaries=[],
    datas=[(LIB, 'lib'), (os.path.join(SRC, 'assets'), 'assets')],
    hiddenimports=['secrets'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=None,
    noarchive=False,
)
pyz = PYZ(a.pure, a.zipped_data, cipher=None)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='YaoKit',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    version=os.path.join(SPECPATH, 'version_info.txt'),
    icon=[os.path.join(SPECPATH, 'app.ico')],
)
coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='YaoKit',
)
