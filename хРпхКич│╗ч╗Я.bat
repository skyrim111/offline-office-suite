@echo off
rem =============================================================================
rem  离线办公系统 - Windows 启动器
rem
rem  安全声明：每一步都与 360 等安全软件无关，可逐行核对后再删改
rem   1. 不写注册表、不改文件关联、不建计划任务、不需要管理员权限；
rem   2. 只调用本机已安装位置的 Edge / Chrome（或随包的便携浏览器）；
rem   3. 只用命令行开关：独立数据目录 + 免首启引导页，不放开任何降低安全等级
rem      的开关（旧版本里的 --allow-file-access-from-files 已确认不需要）；
rem   4. 不删除任何东西；程序目录里的 .userdata 是程序自己的本地数据（同步目录、
rem      表单草稿、红头号段等），如要彻底清空，关掉窗口后手动删这个文件夹即可。
rem
rem  Win7 提示：Win7 最后可用的 Chrome/Edge 是 109 版；若系统里没有浏览器，
rem  把 Chromium 109 便携版解压到本目录并改名 browser\chrome.exe，本脚本会优先用它。
rem =============================================================================
setlocal
chcp 936 >nul
set "DIR=%~dp0"
set "HTML=%DIR%离线办公系统.html"

if not exist "%HTML%" (
  echo 未找到主程序文件：%HTML%
  echo 请确认本脚本和“离线办公系统.html”在同一个文件夹里。
  pause
  exit /b 1
)

rem ① 优先使用随包的便携浏览器（解压到 browser\chrome.exe 即可，Win7 推荐 Chromium 109）
set "BROWSER="
for %%P in (
  "%DIR%browser\chrome.exe"
  "%DIR%浏览器\chrome.exe"
  "%DIR%Chromium\chrome.exe"
  "%DIR%chrome-win\chrome.exe"
  "%DIR%便携浏览器\chrome.exe"
) do (
  if not defined BROWSER if exist "%%~fP" set "BROWSER=%%~fP"
)

rem ② 其次用系统已装的 Edge / Chrome（Win7 上是 109 版及以下）
if not defined BROWSER if exist "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe" set "BROWSER=C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
if not defined BROWSER if exist "C:\Program Files\Microsoft\Edge\Application\msedge.exe" set "BROWSER=C:\Program Files\Microsoft\Edge\Application\msedge.exe"
if not defined BROWSER if exist "C:\Program Files\Google\Chrome\Application\chrome.exe" set "BROWSER=C:\Program Files\Google\Chrome\Application\chrome.exe"
if not defined BROWSER if exist "C:\Program Files (x86)\Google\Chrome\Application\chrome.exe" set "BROWSER=C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"

if not defined BROWSER (
  echo 未检测到可用的 Edge / Chrome，也没有随包的便携浏览器。
  echo.
  echo Win7 请下载 Chromium 109 便携版（最后一个支持 Win7 的版本），
  echo 解压后把 chrome.exe 放到：%DIR%browser\chrome.exe
  echo 再双击本脚本即可；不要用 IE 直接打开 HTML。
  pause
  exit /b 1
)

rem 独立数据目录：不碰你日常浏览器的配置，也不会留下账号与历史记录
start "" "%BROWSER%" --user-data-dir="%DIR%.userdata" --no-first-run --no-default-browser-check "%HTML%"
exit /b 0