@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion
set "PORT=8080"
set "NODE_EXE=node"
if not exist "C:\Program Files\nodejs\node.exe" goto :check_path
set "PATH=C:\Program Files\nodejs;%PATH%"
:check_path

if /I "%~1"=="start" goto :start_server
if /I "%~1"=="stop" goto :stop_server

:menu
cls
echo ========================================================
echo   航港物流大數據 AI 數位儀表板 - 自動啟動與關閉工具
echo ========================================================
echo   [1] 啟動本機網站伺服器並開啟 index.htm (主示範儀表板)
echo   [2] 開啟 index2.html (冷鏈練習儀表板)
echo   [3] 關閉本機網站伺服器 (釋放 Port %PORT%)
echo   [4] 離開
echo ========================================================
set /p choice=請輸入選項 (1-4): 

if "%choice%"=="1" goto :start_server
if "%choice%"=="2" goto :open_ex
if "%choice%"=="3" goto :stop_server
if "%choice%"=="4" exit /b 0
goto :menu

:start_server
echo.
echo [資訊] 正在檢查 Port %PORT% 是否已被佔用...
for /f "tokens=5" %%a in ('netstat -ano ^| findstr ":%PORT% " ^| findstr "LISTENING"') do (
    echo [資訊] Port %PORT% 已有伺服器運行中 (PID: %%a)。
    goto :open_main
)
echo [資訊] 正在背景啟動 Node.js 靜態網站伺服器 (Port %PORT%)...
start "ShippingDashboardServer" /min %NODE_EXE% -e "const http=require('http'),fs=require('fs'),path=require('path');const mime={'.htm':'text/html;charset=utf-8','.html':'text/html;charset=utf-8','.js':'application/javascript','.css':'text/css','.xlsx':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'};http.createServer((req,res)=>{let p=decodeURIComponent(req.url.split('?')[0]);if(p==='/')p='/index.htm';let f=path.join(process.cwd(),p);if(fs.existsSync(f)&&fs.statSync(f).isFile()){res.writeHead(200,{'Content-Type':mime[path.extname(f)]||'application/octet-stream'});fs.createReadStream(f).pipe(res);}else{res.writeHead(404);res.end('Not Found');}}).listen(%PORT%,()=>console.log('Server running at http://localhost:%PORT%'));"
timeout /t 2 >nul

:open_main
start http://localhost:%PORT%/index.htm
if /I "%~1"=="start" exit /b 0
pause
goto :menu

:open_ex
start http://localhost:%PORT%/index2.html
pause
goto :menu

:stop_server
echo.
echo [資訊] 正在關閉 Port %PORT% 的網站伺服器...
set "FOUND=0"
for /f "tokens=5" %%a in ('netstat -ano ^| findstr ":%PORT% " ^| findstr "LISTENING"') do (
    taskkill /F /PID %%a >nul 2>&1
    echo [成功] 已終止伺服器程序 (PID: %%a)。
    set "FOUND=1"
)
if "%FOUND%"=="0" echo [提示] 目前沒有運行中的網站伺服器。
if /I "%~1"=="stop" exit /b 0
pause
goto :menu
