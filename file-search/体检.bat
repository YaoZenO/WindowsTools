@echo off
chcp 936 >nul 2>nul
setlocal enabledelayedexpansion
title 全文检索 - 环境体检
set "HERE=%~dp0"
if "%HERE:~-1%"=="\" set "HERE=%HERE:~0,-1%"

echo ==========================================
echo    全文检索  环境体检
echo ==========================================
echo 程序目录：%HERE%
echo.

set "PY="
call :try "%LOCALAPPDATA%\Programs\Python\Python38\python.exe"
call :try "%LOCALAPPDATA%\Programs\Python\Python38-32\python.exe"
call :try "C:\Python38\python.exe"
call :try "C:\Python38-32\python.exe"
call :try "C:\Program Files\Python38\python.exe"
call :try "C:\Program Files (x86)\Python38-32\python.exe"
call :try "%HERE%\.venv\Scripts\python.exe"
if not defined PY (
  for /f "delims=" %%I in ('where python 2^>nul') do if not defined PY set "PY=%%I"
)

if not defined PY (
  echo [X] 没有找到 Python。
  echo     请先运行「安装包」文件夹里的 python-3.8.10-amd64.exe
  echo     安装时务必勾选 Add Python 3.8 to PATH
  goto :end
)

echo [OK] 找到 Python：%PY%
"%PY%" -c "import sys;print('     版本：' + sys.version.split()[0])"
"%PY%" -c "import sqlite3;print('     SQLite：' + sqlite3.sqlite_version)"
echo.

"%PY%" -c "import tkinter;print('[OK] tkinter ' + str(tkinter.TkVersion) + '（图形界面可用）')"
if errorlevel 1 echo [X] 缺少 tkinter：装的是精简版或绿色版 Python，请改装有界面的完整版

"%PY%" -c "import sys;sys.path.insert(0,r'%HERE%\lib');import pypdf,xlrd,olefile;print('[OK] 解析库就绪：pypdf ' + pypdf.__version__ + ' / xlrd ' + xlrd.__version__ + ' / olefile ' + olefile.__version__)"
if errorlevel 1 echo [X] lib 文件夹缺失或被破坏：请重新解压整个压缩包

echo.
echo ------------------------------------------
echo 正在运行界面自检（不会弹窗口）……
echo ------------------------------------------
"%PY%" "%HERE%\ftsearch.py" selftest
if errorlevel 1 (
  echo [X] 自检未通过，把上面的报错信息发给我
) else (
  echo.
  echo 一切正常，双击「启动检索.vbs」即可开始使用。
)

:end
echo.
pause
goto :eof

:try
if exist "%~1" if not defined PY set "PY=%~1"
goto :eof
