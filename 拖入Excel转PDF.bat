@echo off
chcp 936 >nul 2>nul
setlocal
cd /d "%~dp0"
title Excel 转 PDF（按工作表拆分并合并）

rem ===================================================================
rem  Excel 转 PDF —— 拖放即用
rem  用法一：把 .xlsx / .xlsm / .xls 拖到本文件图标上
rem  用法二：双击本文件，按提示把文件拖进窗口后回车
rem
rem  路径原样交给 python，bat 不做 %~1 去引号、不做 call 中转，
rem  因此 & ( ) 等字符不会把路径切断。
rem ===================================================================

set "LOG=%~dp0转换日志.txt"
> "%LOG%" echo. 2>nul
if not exist "%LOG%" set "LOG=%TEMP%\xlsx2pdf_转换日志.txt"

> "%LOG%" echo [%date% %time%] bat 启动
if "%~1"=="" (>> "%LOG%" echo 未接收到文件参数) else (>> "%LOG%" echo 已接收到文件参数)
>> "%LOG%" echo ----------------------------------------

echo ============================================================
echo   Excel 按工作表拆分导出 PDF 并合并
echo ============================================================
echo.

rem ---- 定位主脚本 ----
set "TOOL=%~dp0xlsx2pdf.py"
if not exist "%TOOL%" set "TOOL=%USERPROFILE%\Desktop\WorkBuddy\xlsx2pdf\xlsx2pdf.py"
if not exist "%TOOL%" (
    echo [错误] 找不到 xlsx2pdf.py
    echo        请把本文件与 xlsx2pdf.py、_lo_export.py 放在同一个文件夹里。
    goto :end
)

rem ---- 定位 Python ----
set "PY="
where python >nul 2>nul && set "PY=python"
if not defined PY (
    where py >nul 2>nul && set "PY=py -3"
)
if not defined PY (
    echo [错误] 没有检测到 Python。
    echo        请先安装 Python 3.8 或更高版本：https://www.python.org/downloads/
    echo        安装时务必勾选 "Add Python to PATH"。
    goto :end
)

set "PYTHONIOENCODING=gbk:replace"

%PY% -c "import pypdf, openpyxl" >nul 2>nul
if errorlevel 1 (
    echo [提示] 首次运行，正在安装依赖 pypdf、openpyxl ...
    if exist "%~dp0requirements.txt" (
        %PY% -m pip install --quiet -r "%~dp0requirements.txt"
    ) else (
        %PY% -m pip install --quiet pypdf openpyxl
    )
    echo.
)

rem ===================================================================
rem  默认导出参数（想改行为就改这一行）
rem    --skip-hidden   跳过隐藏工作表
rem  页面方向、纸张、页边距、缩放默认全部沿用 Excel 里的设置
rem  其他参数见 README.md：--fit none / --fit both / --landscape force / --margin 1.5
rem ===================================================================
set "OPTS=--skip-hidden"

if "%~1"=="" goto :interactive

%PY% "%TOOL%" --log-file "%LOG%" %* %OPTS%
goto :end


:interactive
echo 请把 Excel 文件拖进下面这个窗口，然后按回车。
echo.
echo 说明：也可以把文件拖到本文件图标上，但路径若含 ^& 字符会失败，
echo       统一用"拖进窗口"的方式最稳妥。
echo.
%PY% "%TOOL%" --log-file "%LOG%" --ask-file %OPTS%
goto :end


:end
>> "%LOG%" echo ----------------------------------------
if not defined NO_PAUSE (
    echo.
    echo 按任意键关闭窗口...
    pause >nul
)
endlocal
