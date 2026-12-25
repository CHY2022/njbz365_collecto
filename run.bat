@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
title 南京标准公共服务平台 标准清单采集

REM ================== 采集参数（需要什么就改这里） ==================
REM 标准分类（高级查询·标准分类）：
REM   G 国家标准 / C 行业标准 / D 地方标准 / T 团体标准 / N 国际国外标准
REM   也可写细分类，如 G_GB（GB 国家标准）、C_AQ（安全生产行业标准）、D_DB11（北京市地方标准）
set "LEVEL=G,C,D,T,N"

REM 标准性质（高级查询·标准性质）：Q 强制性标准 / T 推荐性标准 / Z 指导性技术文件 ；留空 = 全部
set "KIND="

REM 状态：现行,未生效,废止 ；留空 = 全部
set "STATUS="

REM 年代号：如 2020 或 2015-2020 ；留空 = 全部
set "YEAR="

REM 关键词（标准名称）；留空 = 不限
set "KEYWORD="

REM 是否逐条抓详情：1 = 是（补全 归口单位/执行单位/主管部门/代替标准，速度较慢）；0 = 否
set "DETAIL=0"
set "THREADS=4"

REM 输出文件名；留空 = 按时间自动命名
set "OUT="

REM 输出格式：xlsx（默认，附件那 17 列 Excel）/ csv / jsonl（原始采集数据）
set "FORMAT=xlsx"
REM =================================================================

set "PYEXE="
where python >nul 2>nul
if errorlevel 1 goto TRYPY
python -c "import sys" >nul 2>nul
if errorlevel 1 goto TRYPY
set "PYEXE=python"
goto PYOK

:TRYPY
where py >nul 2>nul
if errorlevel 1 goto NOPY
py -3 -c "import sys" >nul 2>nul
if errorlevel 1 goto NOPY
set "PYEXE=py -3"

:PYOK
%PYEXE% -c "import openpyxl" >nul 2>nul
if errorlevel 1 (
    echo [提示] 正在安装表格组件 openpyxl ...
    %PYEXE% -m pip install openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple
)

set "ARGS=--level %LEVEL% --threads %THREADS%"
if not "%KIND%"==""    set "ARGS=%ARGS% --kind %KIND%"
if not "%STATUS%"==""  set "ARGS=%ARGS% --status %STATUS%"
if not "%YEAR%"==""    set "ARGS=%ARGS% --year %YEAR%"
if not "%KEYWORD%"=="" set "ARGS=%ARGS% --keyword %KEYWORD%"
if "%DETAIL%"=="1"     set "ARGS=%ARGS% --detail"
if not "%OUT%"==""     set "ARGS=%ARGS% --out %OUT%"
if not "%FORMAT%"==""  set "ARGS=%ARGS% --format %FORMAT%"

echo ============================================================
echo  南京标准公共服务平台 标准清单采集
echo  参数：%ARGS%
echo  提示：采集过程请勿关闭窗口；中断后再次双击本文件即可续采
echo ============================================================
echo.

%PYEXE% njbz365_collector.py %ARGS%
set "RC=%ERRORLEVEL%"

echo.
if not "%RC%"=="0" echo [注意] 程序以代码 %RC% 结束，请把上面的信息发给作者。
echo 采集结束，结果文件在 "输出" 文件夹中。按任意键关闭本窗口。
echo.
pause
exit /b %RC%

:NOPY
echo ============================================================
echo  [错误] 未检测到可用的 Python 3。
echo  请先安装 Python 3.8 及以上版本，安装时务必勾选 "Add Python to PATH"。
echo  下载地址：https://www.python.org/downloads/
echo ============================================================
echo.
pause
exit /b 1
